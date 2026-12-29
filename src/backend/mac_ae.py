"""Apple Event connection lifecycle for PowerPoint on macOS.

The counterpart of ``utils/com_wrapper.py``. PowerPoint for Mac exposes the
same object model as the Windows VBA one, with spaces in the names, over Apple
Events. This module owns the connection to it and absorbs every quirk of that
channel so the tool modules never have to know about them.

Two things are worth knowing before reading further.

**The terminology argument is mandatory.** ``app(id=..., terms='sdef')`` is what
makes any of this work. Without it appscript asks PowerPoint for terminology the
old AETE way, gets nothing, silently falls back to fourteen built-in words, and
every attribute access raises ``AttributeError``. It is undocumented and it is
almost certainly why the received wisdom says Python cannot drive Office on a
Mac.

**Nothing is trusted because it did not raise.** PowerPoint has several
operations that report success and do nothing. Callers verify; see
``MACOS_PORT.md`` section 5 for the list.

Everything runs on one worker thread, as on Windows. Apple Events do not need
an STA apartment, but PowerPoint wedges under concurrent access, and keeping the
same shape means the tool modules see one lifecycle surface on both platforms.
"""

import errno
import logging
import os
import pwd
import shutil
import subprocess
import tempfile
import threading
import time
from concurrent.futures import Future
from concurrent.futures import TimeoutError as FutureTimeout
from queue import Empty, Queue
from typing import Any, Callable, Optional

from appscript import app, its, k, mactypes  # noqa: F401  (re-exported for tools)
from appscript.reference import CommandError, Reference

from backend import vba
from backend.mac_autosave import autosave_of

# Only for the cancellation contract. `utils.com_wrapper` imports nothing from
# this package, so this direction is safe, and the module is importable on any
# platform because of the guard at its top (#185).
from utils.com_wrapper import (
    bind_call_presentation,
    call_presentation,
    composed,
    pending_com_futures,
    pick_presentation,
)

logger = logging.getLogger(__name__)

BUNDLE_ID = "com.microsoft.Powerpoint"

# Apple Event errors worth naming. Everything else is passed through as is.
AE_NO_SUCH_OBJECT = -1728      # the reference does not resolve right now
AE_NOT_HANDLED = -1708         # PowerPoint does not implement this verb
AE_TIMED_OUT = -1712           # PowerPoint did not answer in time
AE_CONNECTION_INVALID = -609   # PowerPoint died mid call
AE_APP_NOT_RUNNING = -600      # PowerPoint is not there at all
AE_NOT_AUTHORISED = -1743      # the user declined the Automation prompt
AE_PARAMETER = -50             # the command was refused for what it was given

# Errors that mean the call never landed, so retrying is safe. This is the
# Apple Event analogue of _BUSY_HRESULTS on the Windows side.
_RETRYABLE = frozenset({AE_TIMED_OUT, AE_CONNECTION_INVALID, AE_APP_NOT_RUNNING})
_RETRY_MAX = 2         # total attempts = _RETRY_MAX + 1
_RETRY_INTERVAL = 2    # seconds between retries

# Per call ceiling. PowerPoint wedges often enough that appscript's own 60
# second default turns a stuck app into a stuck server; twenty seconds is long
# enough for a real save and short enough to surface as an error the model can
# act on.
DEFAULT_TIMEOUT = int(os.getenv("PPT_AE_TIMEOUT", "20"))

# What one call is allowed, once it starts. The worker retries a call that
# never landed, so this has to cover every attempt and the pauses between them.
_CALL_BUDGET = DEFAULT_TIMEOUT * (_RETRY_MAX + 1) + _RETRY_INTERVAL * _RETRY_MAX + 5

# How long a call will queue behind the ones already in front of it before it
# gives up. Only one thing at a time reaches PowerPoint, so a caller that fires
# several tools at once puts the rest in line here.
#
# It has to be more than one whole call, not less. A single call in front that
# times out and is retried spends the full budget, so anything shorter would
# take back every call behind a slow one that was going to recover, which is
# the same wrong answer as before wearing better wording.
_QUEUE_WAIT = _CALL_BUDGET * 2

# The Windows wrapper's ESC-the-dialog escape hatch has no Apple Event
# equivalent, so the flag exists only to keep the two module surfaces identical.
AUTO_DISMISS_DIALOG: bool = False

# PowerPoint is sandboxed and can only write where it has a grant. Exporting to
# a directory it has not written to before blocks for tens of seconds and then
# kills the application. Its own container is always writable, and an
# unsandboxed Python process can read files back out of it freely, so exports
# stage here and get moved afterwards.
EXPORT_STAGING_DIR = os.path.expanduser(
    "~/Library/Containers/com.microsoft.Powerpoint/Data/Documents"
)


#: Files Launch Services would make an untitled deck from, instead of opening.
TEMPLATE_EXTENSIONS = (".potx", ".potm", ".pot")

#: Slide show files: handed over by Launch Services or AppleScript's open,
#: PowerPoint for Mac starts the show full screen, with no window to edit
#: through, and ending the show closes the deck (16.115.3, 2026-12-12).
SHOW_EXTENSIONS = (".ppsx", ".ppsm", ".pps")


def _open_for_editing(path):
    """VBA's Presentations.Open, which opens a slide show file for editing in
    a window of its own, as COM does on Windows. Run through the add-in."""
    from backend import vba

    vba.current().app.Presentations.Open(path, 0, 0, -1)


class AppleEventError(RuntimeError):
    """An Apple Event failure carrying its OSError number."""

    def __init__(self, message: str, errornumber: Optional[int] = None):
        super().__init__(message)
        self.errornumber = errornumber


def error_number(exc: BaseException) -> Optional[int]:
    """Return the Apple Event error number of an exception, if it has one."""
    return getattr(exc, "errornumber", None)


def is_missing(value: Any) -> bool:
    """True when PowerPoint answered with ``missing value``.

    It uses that in place of an empty result far more often than the dictionary
    suggests, including for collection counts and for theme colour schemes.

    Compared by equality, not identity. ``k.missing_value`` builds a fresh
    Keyword on every access, so ``is`` silently never matches.
    """
    return value is None or value == k.missing_value


def elements(ref: Reference) -> list:
    """Return the elements of a collection reference as a list.

    PowerPoint raises -1728 for an empty collection instead of returning an
    empty list, so an empty result and a broken reference look identical from
    the outside. Both are reported as empty here, which is what every caller
    wants.
    """
    try:
        value = ref.get()
    except CommandError as exc:
        if error_number(exc) in (AE_NO_SUCH_OBJECT, AE_NOT_HANDLED):
            return []
        raise
    if isinstance(value, list):
        return value
    if is_missing(value):
        return []
    return [value]


def count(ref: Reference) -> int:
    """Return how many elements a collection has.

    Counts what ``get`` returns, because asking a collection reference to count
    itself answers -1708. Asking its container instead does work, which is what
    ``count_of`` is for, and it is the safer of the two.
    """
    return len(elements(ref))


def positional(collection) -> list:
    """Return one positional reference per element of a collection.

    Asking PowerPoint for a collection hands back references addressed by
    subclass, so a slide holding a text box and an autoshape answers with
    ``text_boxes[1]`` and ``shapes[2]``, and the second does not resolve.
    Counting and then indexing avoids it at the cost of one Apple Event.
    """
    total = count(collection)
    return [collection[i] for i in range(1, total + 1)]


def shapes_of(container) -> list:
    """Return one positional reference per shape, in z order.

    Not ``elements(container.shapes)``. Asking PowerPoint for the shapes of a
    slide hands back references addressed by subclass, so a text box comes back
    as ``text_boxes[1]`` while the autoshape beside it comes back as
    ``shapes[2]``, and the second of those does not resolve. Every use of it
    fails with -1728 the moment a slide holds more than one kind of shape.

    Counting them and addressing each one as ``shapes[i]`` avoids the whole
    problem, and costs one extra Apple Event.
    """
    return positional(container.shapes)


class StagingBlocked(PermissionError):
    """PowerPoint's container cannot be used: macOS keeps this process out,
    its permissions do, or PowerPoint has never made it."""


def staging_dir(folder: Optional[str] = None) -> str:
    """PowerPoint's container, checked to be writable, for a file to pass through.

    Since macOS 14 one app's container is closed to every other app unless the
    user consents, and the consent is asked of the app that started this
    server: Terminal, an editor, Claude. Launched from a terminal, macOS may
    refuse without ever asking, and every picture, icon, template, theme,
    preview and export then fails with a bare "Operation not permitted". A
    probe file proves the way in, so the failure says what to do instead.

    ``folder`` is the caller's own name for the container, EXPORT_STAGING_DIR.
    """
    folder = folder or EXPORT_STAGING_DIR
    try:
        _probe_within(folder, STAGING_PROBE_TIMEOUT)
    except StagingBlocked:
        raise
    except PermissionError as e:
        raise StagingBlocked(f"{_staging_problem(folder, e)} (The error was: {e})") from e
    return folder


# How long the probe may take before the folder is taken to be held by a
# question macOS is asking on screen.
STAGING_PROBE_TIMEOUT = 3.0

# A probe still waiting on that question, by folder. It is left to finish
# rather than started again, so one question is asked, not one per call.
_waiting_probes: dict = {}
_waiting_lock = threading.Lock()


def _probe(folder: str) -> None:
    os.makedirs(folder, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=folder, prefix=".ppt_mcp_probe_"):
        pass


def _probe_within(folder: str, timeout: float) -> None:
    """Probe the folder, but give up after ``timeout`` seconds.

    When the app that started this server has not been allowed into other
    apps' data, macOS does not refuse the first look into PowerPoint's
    container: it asks on screen whether to allow it, and the call that
    looked waits until someone answers. Nobody may be there to answer, so
    every write whose layout check reads a picture, and every export, stalled
    until the call's own time ran out, 69 seconds each. A probe that has not
    finished in time is left to wait for the answer in the background, and
    the folder is refused until it has one.
    """
    with _waiting_lock:
        waiting = _waiting_probes.get(folder)
        if waiting is None or waiting.done():
            waiting = Future()

            def run(future=waiting):
                try:
                    _probe(folder)
                except BaseException as e:  # noqa: BLE001 - handed to the caller
                    future.set_exception(e)
                else:
                    future.set_result(None)

            _waiting_probes[folder] = waiting
            threading.Thread(target=run, name="ppt-mcp-staging-probe", daemon=True).start()
    try:
        waiting.result(timeout=timeout)
    except FutureTimeout:
        raise StagingBlocked(_STAGING_ASKED.format(folder=folder)) from None


_STAGING_ASKED = (
    "macOS is asking on screen whether the app that started this server, such as "
    "Claude, Terminal or VS Code, may access data from other apps, and PowerPoint's "
    "own folder, {folder}, stays closed until that question is answered. Answer Allow, "
    "then try again. If no question is showing, give that app Full Disk Access in "
    "System Settings > Privacy & Security > Full Disk Access."
)


_WHY_THE_FOLDER = (
    "PowerPoint for Mac is sandboxed, so every file it reads or writes for this "
    "server (a picture, an icon, a template or theme, a preview, an export, a saved "
    "copy) passes through that folder. Shapes, text, tables and charts work without it."
)


def _staging_problem(folder: str, error: PermissionError) -> str:
    """What keeps ppt-mcp out of PowerPoint's folder, and what to do about it.

    Three causes give a PermissionError here, and only one is fixed with Full
    Disk Access. PowerPoint never started on this account has no container,
    and creating one in ~/Library/Containers is refused. A folder whose owner
    or permissions shut this user out answers EACCES, "Permission denied".
    macOS's privacy protection answers EPERM, "Operation not permitted".
    """
    parts = folder.split(os.sep)
    if "Containers" in parts and len(parts) > parts.index("Containers") + 1:
        root = os.sep.join(parts[:parts.index("Containers") + 2])
        if not os.path.isdir(root):
            return (f"PowerPoint for Mac's own folder, {root}, does not exist: PowerPoint "
                    "is not installed, or has never been started on this account. Start it "
                    f"once, then try again. {_WHY_THE_FOLDER}")
    if error.errno == errno.EACCES:
        where = folder
        while where and not os.path.exists(where):
            where = os.path.dirname(where)
        try:
            owner = os.stat(where).st_uid
            whose = pwd.getpwuid(owner).pw_name
        except (OSError, KeyError):
            owner, whose = None, "another user"
        if owner is not None and owner != os.getuid():
            cause = f"{where} belongs to {whose}, not to this user"
        else:
            cause = f"the permissions of {where} do not let this user write to it"
        return (f"ppt-mcp may not write to PowerPoint's own folder, {folder}: {cause}. "
                f"Give it back to this user (chown -R \"$(whoami)\" \"{where}\", and "
                f"chmod u+rwx), then try again. {_WHY_THE_FOLDER}")
    return (f"macOS is keeping ppt-mcp out of PowerPoint's own folder, {folder}. "
            f"{_WHY_THE_FOLDER} Since macOS 14 another app may only enter it with the "
            "user's consent. Give the app that started this server, such as Terminal, "
            "iTerm, VS Code or Claude, Full Disk Access in System Settings > Privacy & "
            "Security > Full Disk Access, then try again.")


def stage_into_container(path: str) -> str:
    """Copy a file into PowerPoint's container and return the copy's path.

    Every path this project hands PowerPoint goes through here first. Two
    things make that necessary rather than tidy. PowerPoint is sandboxed, so a
    location it has no grant for either stalls until the call times out or
    makes macOS ask the user to grant access, and a user who inserts ten
    pictures from ten folders is asked ten times. Its own container is the one
    place it never has to ask about.

    The caller is responsible for removing the copy once PowerPoint has read
    it, where the thing being read is embedded rather than linked.
    """
    staged = os.path.join(staging_dir(), os.path.basename(path))
    if os.path.abspath(staged) != os.path.abspath(path):
        shutil.copy2(path, staged)
    return staged


def count_of(container, each) -> int:
    """Ask a container how many of a class it holds, without materialising any.

    The difference between this and asking the collection itself is not
    cosmetic, it decides whether PowerPoint survives.
    ``sequence.effects.count()`` asks the effects collection how many elements
    it has, and kills PowerPoint with -609 exactly as ``.get()`` on it does.
    ``sequence.count(each=k.effect)`` asks the sequence how many effects it
    holds, answers in one round trip, and is safe. Both were run against the
    same slide.

    So where a collection is known to be dangerous, this is the cheap way to
    count it and ``probe_count`` is the fallback for anything that will not
    answer this either.
    """
    return container.count(each=each)


# How far probe_count will walk before deciding a collection is unreasonably
# large. Nothing it is used for has thousands of members, and the point is to
# fail rather than hang if PowerPoint starts answering strangely.
_PROBE_CEILING = 500


def probe_count(collection) -> int:
    """Count a collection by walking it, without ever materialising it.

    For collections where asking for the whole thing is not safe. A slide's
    animation effects are the case that forced this: `main_sequence.effects.get()`
    kills PowerPoint with -609 and takes the open deck with it, while
    `main_sequence.effects[1]` answers perfectly. So this asks for element one,
    then two, and stops when one is not there.

    Slower than `count_of`, one Apple Event per element, so reach for that
    first and keep this for collections that will not answer it.
    """
    total = 0
    while total < _PROBE_CEILING:
        try:
            collection[total + 1].get()
        except CommandError:
            break
        total += 1
    return total


def probe_elements(collection) -> list:
    """Positional references for a collection that cannot be materialised."""
    return [collection[i] for i in range(1, probe_count(collection) + 1)]


def raw(ref: Reference, code: bytes) -> Reference:
    """Reach a property by its raw four character code.

    A handful of property names collide with enumerator names in PowerPoint's
    dictionary, and appscript resolves the collision toward the enumerator, so
    the property becomes unreachable by name. ``rotation`` (``ShRt``) and
    ``dash style`` (``LFds``) are the two that matter.

        raw(shape, b'ShRt').set(33)
        raw(shape.line_format, b'LFds').get()
    """
    return Reference(ref.AS_appdata, ref.AS_aemreference.property(code))


def osascript(script: str, timeout: float = DEFAULT_TIMEOUT) -> str:
    """Run one line of AppleScript and return its output.

    A deliberate fallback, not a general escape hatch. A few Standard Suite
    verbs (``open``, ``duplicate``) are absent from PowerPoint's dictionary and
    misbehave through appscript while working perfectly from AppleScript, so
    those go through here. Everything else stays on the fast in-process path.
    """
    try:
        proc = subprocess.run(
            ["osascript", "-e", script],
            capture_output=True,
            text=True,
            timeout=timeout,
        )
    except subprocess.TimeoutExpired as exc:
        raise AppleEventError(
            f"PowerPoint did not respond within {timeout}s", AE_TIMED_OUT
        ) from exc
    if proc.returncode != 0:
        raise AppleEventError((proc.stderr or "").strip() or "AppleScript failed")
    return (proc.stdout or "").strip()


class _Job:
    """One piece of work waiting for the worker thread.

    It carries an extra handshake the Windows wrapper does not need. Work is
    queued from whichever thread the tool call arrived on, and a caller that
    gives up waiting used to leave its job in the queue, where the worker ran it
    minutes later against a deck that had moved on. That is where a caller got
    back an error with no message at all and then found the picture on the slide
    anyway, and where retrying it put a second copy there. So the caller and the
    worker agree on exactly one of two outcomes before any of it runs.
    """

    __slots__ = (
        "func", "args", "kwargs", "idempotent",
        "future", "started", "settled", "_lock", "_dropped",
        "behind_a_wedge",
    )

    def __init__(self, func: Callable, args: tuple, kwargs: dict,
                 idempotent: bool = False):
        self.func = func
        self.args = args
        self.kwargs = kwargs
        self.idempotent = idempotent
        self.future: Future = Future()
        self.started = threading.Event()
        # Set by whichever of claim and drop gets there first, so the caller
        # waiting in the queue is woken by either outcome. Waiting on `started`
        # alone meant a job taken back was correctly discarded and its caller
        # still sat there for the whole queue budget, holding a thread out of
        # the pool that everything else shares.
        self.settled = threading.Event()
        self._lock = threading.Lock()
        self._dropped = False
        # Set when the worker this job was queued for got stuck and was
        # replaced, so its caller is told that rather than that it cancelled.
        self.behind_a_wedge = False

    def claim(self) -> bool:
        """Worker side. True when the job is still wanted."""
        with self._lock:
            if self._dropped:
                return False
            self.started.set()
            self.settled.set()
            return True

    @property
    def dropped(self) -> bool:
        with self._lock:
            return self._dropped

    def drop(self) -> bool:
        """Caller side. True when the job was taken back before it began."""
        with self._lock:
            if self.started.is_set():
                return False
            self._dropped = True
        self.settled.set()
        return True

    def cancel(self) -> bool:
        """`drop` under the name `utils.com_wrapper.QueuedCalls` calls.

        That class holds whatever a request has queued and calls `.cancel()`
        on each of it when the caller goes away. On Windows those are COM
        futures; here they are jobs, and taking one back before the worker
        claims it is the same promise. A job already running is not recalled,
        which is the honest outcome for an Apple Event in flight.
        """
        return self.drop()


def _powerpoint_pid() -> Optional[int]:
    """The process id of the running PowerPoint, or None when there is none
    or it cannot be told."""
    try:
        found = subprocess.run(
            ["pgrep", "-x", "Microsoft PowerPoint"],
            capture_output=True, text=True, timeout=5,
        ).stdout.split()
        return int(found[0]) if found else None
    except (OSError, ValueError, subprocess.SubprocessError):
        return None


# How long a quit is waited out, in seconds. PowerPoint takes about a second
# with no deck open.
QUIT_WAIT = 15


def quit_and_wait(app_ref, pid: Optional[int], limit: float = QUIT_WAIT,
                  running=None, pause=None, clock=None) -> bool:
    """Quit PowerPoint and wait until process ``pid`` has gone.

    ``quit`` returns while PowerPoint is still shutting down. A call made in
    that moment finds it running and takes it for one the user started. Either
    it loses it part-way through (Apple Event error -600, reported as a
    request that may have been half applied, and every call after it answered
    that PowerPoint is not running), or the deck lands in a new PowerPoint the
    server then leaves running as the user's. Measured 2026-11-08, a create
    straight after the close that quit PowerPoint: 2 in 9 went wrong, one each
    way; with the wait, 0 in 6. Answers whether it went in time; past
    ``limit`` the quit is logged and left to finish.
    """
    running = running or _powerpoint_pid
    pause = pause or time.sleep
    clock = clock or time.monotonic
    app_ref.quit()
    if pid is None:
        return True
    deadline = clock() + limit
    while running() == pid:
        if clock() >= deadline:
            logger.warning("PowerPoint (pid %s) was asked to quit and is still running after %.0f s", pid, limit)
            return False
        pause(0.1)
    return True


class PowerPointAppleEventWrapper:
    """Manages the connection to PowerPoint over Apple Events.

    Mirrors ``PowerPointCOMWrapper`` so the tool modules see one lifecycle
    surface on both platforms. All work is routed through a single worker
    thread, which serialises access; PowerPoint is not reliable when several
    Apple Events are in flight at once.
    """

    def __init__(self):
        self._app = None
        self._thread: Optional[threading.Thread] = None
        self._queue: Queue = Queue()
        self._running = False
        # Session level target, held by full name so a second file with the
        # same basename cannot steal it. This matters more here than on
        # Windows: `active presentation` raises -1728 whenever PowerPoint's
        # start gallery is the frontmost window, which users hit every day.
        self._target_pres_full_name: Optional[str] = None
        # Whether this server started PowerPoint, rather than finding it
        # running. Only then is it quit when its last presentation closes.
        self._launched_by_us = False
        # The process it was, so a PowerPoint that took its place is not
        # mistaken for it. See `_still_ours`.
        self._launched_pid: Optional[int] = None
        # The per-call target of the job the worker is running, if its tool
        # call named one. See `call_presentation` in utils.com_wrapper.
        # Thread-local, because an abandoned worker and its replacement can
        # overlap.
        self._call_local = threading.local()
        # Which worker generation is the live one. A worker abandoned after a
        # wedge keeps its own generation, sees that it is no longer current,
        # and stops touching shared state. The Windows wrapper does the same
        # (#199); this is the macOS half of it (#245).
        self._generation = 0
        self._recover_lock = threading.Lock()

    # -- lifecycle ---------------------------------------------------------

    def start(self) -> None:
        """Start the worker thread. Does not touch PowerPoint."""
        if self._running:
            return
        with self._recover_lock:
            self._running = True
            # A deliberate restart is a fresh start, not a continuation of the
            # last wedge, and a new queue cannot hand the worker a stop
            # sentinel left over from the previous shutdown.
            self._generation = 0
            self._queue = Queue()
            self._start_worker(self._queue, self._generation)
        logger.info("Apple Event worker thread started")

    def _start_worker(self, queue: Queue, generation: int) -> None:
        """Spawn a worker bound to one queue and one generation."""
        self._thread = threading.Thread(
            target=self._worker,
            args=(queue, generation),
            daemon=True,
            name="AppleEvent-Worker-%d" % generation,
        )
        self._thread.start()

    def stop(self) -> None:
        """Stop the worker thread. Leaves PowerPoint running."""
        if not self._running:
            return
        # Under the recovery lock, and read once. A wedge confirmed at this
        # moment would otherwise swap the queue and the thread in between,
        # leaving the sentinel on the abandoned queue and the live worker
        # running while this reported that it had stopped.
        with self._recover_lock:
            self._running = False
            queue = self._queue
            thread = self._thread
        queue.put(None)
        if thread and thread.is_alive():
            thread.join(timeout=5.0)
        self._app = None
        logger.info("Apple Event worker thread stopped")

    def _recover_from_wedge(self, generation: int) -> bool:
        """Abandon a worker stuck inside one job and start a fresh one.

        An Apple Event in flight cannot be recalled from this side, so the
        stuck thread cannot be reclaimed. It is a daemon thread and is left to
        finish or not. What this buys is that the next call meets a worker
        that is free, rather than queueing behind the stuck one and being told
        two minutes later that PowerPoint is still busy.

        There is nothing to reconnect. Unlike a COM proxy, the appscript
        reference is not tied to the thread that made it, so the new worker
        goes on using it. If PowerPoint itself is what stopped answering, the
        next call finds that out for itself.

        Args:
            generation: the worker generation the timed out call belonged to.
                Nothing is done if that generation has already been replaced,
                so several callers timing out together still produce one
                replacement.

        Returns:
            True if this call did the replacing.
        """
        with self._recover_lock:
            if generation != self._generation or not self._running:
                return False
            old_queue = self._queue
            self._generation = generation + 1
            self._queue = Queue()
            logger.error(
                "The Apple Event worker is stuck inside one call. Abandoning "
                "it and starting worker generation %d.", self._generation,
            )
            self._start_worker(self._queue, self._generation)

        # Outside the lock. Everything the stuck worker had not started is
        # taken back rather than run once it comes free, long after its
        # callers were told it had failed. Taking it back also wakes them.
        while True:
            try:
                job = old_queue.get_nowait()
            except Empty:
                break
            if job is not None:
                job.behind_a_wedge = True
                job.drop()
        # If the stuck worker ever does return it goes back to the queue, and
        # this stops it waiting there for good.
        old_queue.put(None)
        return True

    def _worker(self, queue: Queue, generation: int) -> None:
        """Run jobs off one queue until stopped or replaced.

        Each worker owns the queue it was started with rather than reading
        self._queue, so a worker abandoned after a wedge cannot take work off
        the queue its replacement is serving.
        """
        while self._running and generation == self._generation:
            item = queue.get()
            if item is None:
                break
            if generation != self._generation:
                # Replaced while this job sat in the queue, so it arrived
                # after the old queue was emptied. It is not this worker's to
                # run any more.
                item.behind_a_wedge = True
                item.drop()
                break
            if not item.claim():
                # The caller stopped waiting and already said so. Running this
                # now would change the deck long after the tool call that asked
                # for it reported failure.
                logger.warning(
                    "Skipping %s: the call that queued it gave up waiting",
                    getattr(item.func, "__name__", item.func),
                )
                continue
            func, args, kwargs, future = item.func, item.args, item.kwargs, item.future
            for attempt in range(_RETRY_MAX + 1):
                if attempt and generation != self._generation:
                    # Replaced while sleeping before this retry: the new worker
                    # is sending Apple Events now, and this one must not.
                    future.set_exception(AppleEventError(
                        "PowerPoint did not answer, and the request was not sent "
                        "again because a fresh worker has taken over."))
                    break
                try:
                    future.set_result(func(*args, **kwargs))
                    break
                except CommandError as exc:
                    number = error_number(exc)
                    if number in _RETRYABLE and not item.idempotent:
                        # One impl is many Apple Events. PowerPoint may have
                        # applied the first few before it stopped answering, so
                        # running the whole thing again adds a second shape
                        # rather than recovering the first. Windows reached the
                        # same conclusion in #200 and refuses here too; only
                        # callers that say they are safe to repeat are retried.
                        future.set_exception(AppleEventError(
                            "PowerPoint stopped answering part-way through "
                            f"(Apple Event error {number}). Some of the request "
                            "may already have been applied, so it was not sent "
                            "again. Look at the slide before retrying."
                        ))
                        break
                    if number in _RETRYABLE and generation != self._generation:
                        # This worker was replaced while it was stuck. Trying
                        # again would send a second Apple Event alongside the
                        # new worker's, and clearing the reference would take
                        # it away from the worker that is using it.
                        future.set_exception(self._translate(exc))
                        break
                    if number in _RETRYABLE and attempt < _RETRY_MAX:
                        logger.warning(
                            "PowerPoint did not answer (error %s). "
                            "Retrying in %ds... (%d/%d)",
                            number, _RETRY_INTERVAL, attempt + 1, _RETRY_MAX,
                        )
                        # A dead application leaves a stale reference behind.
                        if number in (AE_CONNECTION_INVALID, AE_APP_NOT_RUNNING):
                            self._app = None
                        time.sleep(_RETRY_INTERVAL)
                        continue
                    future.set_exception(self._translate(exc))
                    break
                except Exception as exc:  # noqa: BLE001 - reported to the caller
                    future.set_exception(exc)
                    break

    @staticmethod
    def _translate(exc: CommandError) -> Exception:
        """Turn an Apple Event failure into something worth reading.

        Only the cases where the raw message would send someone in the wrong
        direction are rewritten. Everything else is passed through.
        """
        number = error_number(exc)
        if number == AE_NOT_AUTHORISED:
            # Written for the model to relay, not for a developer to debug.
            # The user has to fix this themselves, so the useful thing is to
            # route them there in one step. Note whose permission it is: macOS
            # attributes automation consent to the responsible parent process,
            # so it is the terminal or editor that launched the server, not
            # Python, that appears in the list.
            return AppleEventError(
                "macOS refused permission to control PowerPoint.\n"
                "Open System Settings > Privacy & Security > Automation and "
                "allow the application that launched this server (the terminal "
                "or editor, not Python itself) to control Microsoft PowerPoint.\n"
                "To open that pane directly, run:\n"
                "  open \"x-apple.systempreferences:com.apple.preference.security"
                "?Privacy_Automation\"\n"
                "The prompt cannot be answered over ssh or with no one at the "
                "screen.",
                number,
            )
        if number == AE_CONNECTION_INVALID:
            return AppleEventError(
                "PowerPoint stopped responding and the connection was lost. It "
                "may have quit. Reopen the presentation and try again.",
                number,
            )
        if number == AE_TIMED_OUT:
            return AppleEventError(
                f"PowerPoint did not answer within {DEFAULT_TIMEOUT}s. It is "
                "usually waiting on a dialog, or being asked to write somewhere "
                "its sandbox does not allow.",
                number,
            )
        return AppleEventError(str(exc), number)

    def execute(self, func: Callable, *args: Any,
                idempotent: bool = False, **kwargs: Any) -> Any:
        """Run ``func`` on the worker thread and return its result.

        The single entry point for every operation, matching the Windows
        wrapper. Blocks until the work finishes or the worker gives up.

        Args:
            func: The work to run.
            *args: Positional arguments for func.
            idempotent: Keyword-only, and not forwarded to func. Pass True
                only when running func twice is the same as running it once,
                which is what allows the worker to retry it whole. Connecting
                is the case that qualifies; anything that edits a deck is not.
            **kwargs: Keyword arguments for func.
        """
        if self._thread is None and not self._running:
            # Only the server's lifespan starts the worker. Queueing onto
            # nothing would wait out _QUEUE_WAIT and then blame earlier work.
            raise RuntimeError(
                "The Apple Event worker thread has not been started, so nothing "
                "would run this operation. The MCP server starts it when it runs; "
                "code that calls the tools without running the server has to "
                "call ppt.start() first."
            )
        wanted = call_presentation.get()
        if wanted is not None:
            func = bind_call_presentation(self._call_local, wanted, func)
        job = _Job(func, args, kwargs, idempotent)
        # Under the recovery lock, so that the generation this call is
        # charged to and the queue it lands on are the same pair. A recovery
        # in between would otherwise leave the job behind the sentinel on a
        # queue no worker serves.
        with self._recover_lock:
            generation = self._generation
            self._queue.put(job)

        # Register with whatever is watching this request, so that a caller who
        # goes away takes its queued work with it. `utils.offload` puts a
        # `QueuedCalls` here for the duration of a tool call and cancels it on
        # the way out. Without this macOS got half of #198 and #199: the event
        # loop stayed free, but a cancelled request's queue still ran, minutes
        # later, against a deck that had moved on. Nobody is watching for
        # internal callers, and then this does nothing.
        watcher = pending_com_futures.get()
        if watcher is not None:
            watcher.add(job)

        # Two waits, not one. The first is for the queue, and it is the caller's
        # to abandon; the second is for PowerPoint, and it starts only once the
        # work does. Timing both together used to charge a call for the time it
        # spent in line, which is how a handful of parallel tool calls made the
        # ones at the back fail while their work went ahead regardless.
        if not job.settled.wait(timeout=_QUEUE_WAIT):
            if job.drop():
                raise AppleEventError(
                    f"PowerPoint was still busy with an earlier request after "
                    f"{_QUEUE_WAIT}s, so this one was taken back rather than "
                    "left to run later on its own. Nothing was changed. Only "
                    "one request at a time reaches PowerPoint on macOS, so "
                    "call these tools one after another rather than several in "
                    "the same turn."
                )
            # It started while that was being decided, so wait for it properly.
        elif job.dropped and job.behind_a_wedge:
            raise AppleEventError(
                "An earlier request got stuck inside PowerPoint, so this one "
                "was not sent. Nothing was changed. The stuck worker has been "
                "replaced, so retry once any dialog open in PowerPoint is "
                "closed."
            )
        elif job.dropped:
            # Cancelled from outside while it sat in the queue. The work is
            # discarded either way; returning now is what frees this thread,
            # which is the whole reason `settled` exists.
            raise AppleEventError(
                "The request that queued this call was cancelled before "
                "PowerPoint reached it, so it was discarded. Nothing was "
                "changed."
            )

        try:
            return job.future.result(timeout=_CALL_BUDGET)
        except FutureTimeout:
            if job.future.done():
                # Not this wait running out. Either func raised TimeoutError
                # itself, which is the same class since Python 3.11, or it
                # finished in the moment the wait ended. Either way there is a
                # real outcome to hand back.
                return job.future.result()
            # The budget started when the worker claimed the job, so this is
            # time spent inside it and not in the queue. That is what makes it
            # a wedge rather than a busy worker, and why everything queued
            # behind it is better off with a fresh one.
            recovered = self._recover_from_wedge(generation)
            # `str()` on this one is the empty string, so letting it out reaches
            # the caller as "Failed to add picture: " with nothing after it.
            raise AppleEventError(
                f"PowerPoint did not finish this within {_CALL_BUDGET}s and the "
                "request was abandoned. It may still be working, so check the "
                "deck before asking for the same thing again."
                + (" The worker was stuck inside it, so a fresh one has taken "
                   "over and later calls will not wait behind it."
                   if recovered else ""),
                AE_TIMED_OUT,
            ) from None

    # -- connection --------------------------------------------------------

    def _still_ours(self) -> bool:
        """Whether the PowerPoint that is running is the one this server started.

        The user can quit that one and start another by hand. appscript
        follows an application by its bundle id and reconnects to the new
        process without raising, so the connection looks the same and the
        flag would still say it is ours.
        """
        return (
            self._launched_by_us
            and self._launched_pid is not None
            and _powerpoint_pid() == self._launched_pid
        )

    def connect(self, visible: Optional[bool] = None, allow_launch: bool = True) -> Any:
        """Connect to PowerPoint, launching it when allowed.

        Idempotent, and says so. Connecting twice is connecting once, and it
        edits nothing, so it is one of the few things the worker may safely run
        again after a retryable failure. `ppt_com/app.py` passes the same flag
        for `ppt_connect`; these two were left without it and the difference
        was an oversight rather than a distinction.
        """
        return self.execute(self._connect_impl, visible, allow_launch,
                            idempotent=True)

    def _connect_impl(
        self, visible: Optional[bool] = None, allow_launch: bool = True
    ) -> Any:
        """Internal: connect on the worker thread.

        ``visible`` has no counterpart here. PowerPoint for Mac has no headless
        mode and no ``Application.Visible``, so the flag is accepted for API
        symmetry and only used to decide whether to bring the app forward.
        """
        if self._app is not None:
            try:
                self._app.version()
                return self._app
            except CommandError:
                logger.warning("Stale Apple Event reference, reconnecting...")
                self._app = None

        candidate = app(id=BUNDLE_ID, terms="sdef")
        if not candidate.isrunning():
            if not allow_launch:
                raise ConnectionError(
                    "PowerPoint is not running. Call ppt_connect, "
                    "ppt_create_presentation, or ppt_open_presentation first."
                )
            # In the background. PowerPoint's windows arrive on screen by
            # themselves; activating it took the front from whatever the
            # user was typing in, every time a tool call started it.
            candidate.launch()
            # Launching is not instant, and the first event against a starting
            # application fails rather than waiting.
            deadline = time.time() + 20
            while time.time() < deadline:
                try:
                    candidate.version()
                    break
                except CommandError:
                    time.sleep(0.3)
            else:
                raise ConnectionError(
                    "PowerPoint did not finish starting. Is it installed?"
                )
            self._launched_by_us = True
            self._launched_pid = _powerpoint_pid()
        else:
            self._launched_by_us = False
            self._launched_pid = None
        if visible:
            candidate.activate()

        self._app = candidate
        logger.info("Connected to PowerPoint over Apple Events")
        return self._app

    def get_app(self, allow_launch: bool = False) -> Any:
        """Get the application reference, reconnecting if needed.

        Idempotent for the same reason as `connect`: it reaches for the
        application and reconnects when the reference is stale, and touches no
        deck on the way.
        """
        return self.execute(self._get_app_impl, allow_launch, idempotent=True)

    def _get_app_impl(self, allow_launch: bool = False) -> Any:
        """Internal: get the application on the worker thread.

        Attach only by default. Most tools operate on an already open
        presentation and should fail fast rather than silently starting
        PowerPoint, which is the same contract as the Windows side.

        While a Windows implementation runs through the VBA bridge, this is
        the bridge's Application instead (see ``backend.vba``).
        """
        call = vba.current()
        if call is not None:
            return call.app
        if self._app is None:
            return self._connect_impl(allow_launch=allow_launch)
        try:
            self._app.version()
            return self._app
        except CommandError:
            logger.warning("Apple Event connection lost, reconnecting...")
            self._app = None
            return self._connect_impl(allow_launch=allow_launch)

    # -- presentations -----------------------------------------------------

    def _presentations(self, app_ref) -> list:
        return elements(app_ref.presentations)

    def _get_pres_impl(self) -> Any:
        """Internal: get the target presentation on the worker thread.

        Returns the session target when one is set and its file is still open,
        without bringing PowerPoint forward. Falls back to the active
        presentation, and then to the first open one, because ``active
        presentation`` raises whenever PowerPoint's start gallery is frontmost.

        A presentation named by the running tool call comes first, and when it
        is not open this raises instead of falling back to another deck.

        While a Windows implementation runs through the VBA bridge, this is
        the bridge's presentation for that same deck.
        """
        call = vba.current()
        if call is not None:
            return call.pres
        app_ref = self._get_app_impl()
        presentations = self._presentations(app_ref)

        wanted = getattr(self._call_local, "presentation", None)
        if wanted is not None:
            candidates = []
            for pres in presentations:
                try:
                    candidates.append((pres.full_name(), pres.name(), pres))
                except CommandError:
                    continue
            return pick_presentation(candidates, wanted)

        if self._target_pres_full_name:
            for pres in presentations:
                try:
                    if pres.full_name() == self._target_pres_full_name:
                        # Deliberately not activated. This runs on the way into
                        # every tool call, and activating a window brings
                        # PowerPoint to the front of whatever the user is
                        # actually doing. Showing the slide being edited is
                        # what was wanted, and `goto_slide` does that by
                        # driving this deck's own window without raising it.
                        return pres
                except CommandError:
                    continue
            logger.warning(
                "Target presentation '%s' is no longer open; "
                "falling back to the active presentation",
                self._target_pres_full_name,
            )
            self._target_pres_full_name = None

        try:
            active = app_ref.active_presentation
            active.name()
            return active
        except CommandError:
            if presentations:
                return presentations[0]
            raise RuntimeError(
                "No presentation is open in PowerPoint. "
                "Use ppt_create_presentation or ppt_open_presentation first."
            ) from None

    # -- windows, for the Windows implementations run through VBA ------------

    def _get_target_window_impl(self) -> Any:
        """The deck's window, as the Windows code reaches it through VBA.

        Only the Windows implementations ask for this, and only while they
        run through the VBA bridge; the Apple Event code uses `target_window`.
        Not activated, so PowerPoint is not brought to the front.
        """
        call = vba.current()
        if call is None:
            raise RuntimeError("The deck's window is reached this way only through the VBA bridge.")
        return call.window()

    _activate_target_window_impl = _get_target_window_impl

    def _activate_target_window_for_command_impl(self) -> None:
        if vba.current() is None:
            raise RuntimeError("The deck's window is reached this way only through the VBA bridge.")

    def _set_target_pres_impl(self, name_or_index) -> dict:
        """Internal: set the session target presentation on the worker thread."""
        app_ref = self._get_app_impl()
        presentations = self._presentations(app_ref)
        if not presentations:
            raise RuntimeError("No presentation is open in PowerPoint.")

        if isinstance(name_or_index, int):
            if name_or_index < 1 or name_or_index > len(presentations):
                raise ValueError(
                    f"Presentation index {name_or_index} out of range "
                    f"(1-{len(presentations)})"
                )
            pres = presentations[name_or_index - 1]
        else:
            wanted = composed(name_or_index).lower()
            matches = [
                p for p in presentations
                if composed(p.name()).lower() == wanted
                or composed(p.full_name()).lower() == wanted
            ]
            if not matches:
                open_names = [p.name() for p in presentations]
                raise ValueError(
                    f"Presentation '{name_or_index}' not found. "
                    f"Open presentations: {open_names}"
                )
            if len(matches) > 1:
                raise ValueError(
                    f"Multiple presentations match '{name_or_index}': "
                    f"{[p.name() for p in matches]}. Use a more specific name."
                )
            pres = matches[0]

        # Reported, not silently targeted. This used to activate
        # `document_windows[1]` and log whatever came back, so a deck that had
        # outlived its window became the session target anyway and every tool
        # after it failed with a bare -1728 instead. `target_window` raises
        # with the explanation, and it raises before the target is set, so a
        # refused call leaves the session pointing where it already was.
        window = target_window(pres)
        try:
            window.activate()
        except CommandError as exc:
            # A window that exists and will not come forward is a nuisance, not
            # a reason to refuse; the deck is still editable either way.
            logger.warning("Could not activate presentation window: %s", exc)

        full_name = pres.full_name()
        self._target_pres_full_name = full_name
        index = None
        for i, p in enumerate(presentations, start=1):
            try:
                if p.full_name() == full_name:
                    index = i
                    break
            except CommandError:
                continue
        return {
            "success": True,
            "name": pres.name(),
            "full_name": full_name,
            "index": index,
            **autosave_of(full_name),
        }

    def ensure_presentation(self) -> Any:
        """Ensure at least one presentation is open, and return the target."""
        return self.execute(self._ensure_presentation_impl)

    def _ensure_presentation_impl(self) -> Any:
        """Internal: ensure a presentation on the worker thread."""
        app_ref = self._get_app_impl()
        if not self._presentations(app_ref):
            raise RuntimeError(
                "No presentation is open in PowerPoint. "
                "Use ppt_create_presentation or ppt_open_presentation first."
            )
        return self._get_pres_impl()

    # -- verbs PowerPoint's dictionary leaves out ---------------------------

    def _open_show_file(self, path: str) -> None:
        """Open a .ppsx, .ppsm or .pps for editing, through the VBA add-in.

        This is not the Launch Services route, so a file outside PowerPoint's
        container that it has not been let into asks the user for access once.
        ppt_open_presentation hands over a copy in the container instead
        (ppt_mac.presentation._opened_from_a_copy), which asks nothing.
        """
        from backend import vba

        if not vba.ENABLED:
            raise show_file_refusal(path)
        try:
            vba.run(_open_for_editing, path)
        except vba.VbaUnavailable as e:
            raise _no_show_route(path, f"it could not be loaded ({e}).") from e

    def open_presentation(self, path: str) -> None:
        """Hand a file to PowerPoint the way Finder does, and return at once.

        PowerPoint for Mac is sandboxed. A file it is told to open over Apple
        Events (AppleScript's ``open``; appscript's ``PP.open(...)`` opens
        nothing, as the dictionary declares no Standard Suite) that it has not
        been let into before stops on a dialog asking the user to grant access,
        for every new file. A file handed over through Launch Services, as
        Finder and ``open`` do, comes with that access and no dialog (measured
        in Word for Mac 16.114, 2026-12-11, ms-word-mcp#60). PowerPoint opens
        it after this returns: the caller waits for the deck to appear.

        A slide show file (.ppsx, .ppsm, .pps) goes first, and through VBA
        alone: handed over either way above, PowerPoint starts its show full
        screen, with no window to edit through, and closes the deck when the
        show ends. With no bridge it is refused, saying so. ppt_open_presentation
        gives it a copy in PowerPoint's container (see ``_open_show_file``).

        A file in PowerPoint's own container (a staged template or helper copy)
        needs no grant, and still goes through AppleScript's ``open``, which
        opens a template as itself: Launch Services makes an untitled deck from
        a ``.potx``, and an untitled deck cannot be saved over Apple Events.
        So a template anywhere goes that way too, and may still ask for access.
        """
        if os.path.splitext(path)[1].lower() in SHOW_EXTENSIONS:
            self._open_show_file(path)
            return
        container = os.path.realpath(os.path.dirname(EXPORT_STAGING_DIR))
        if (os.path.realpath(path).startswith(container + os.sep)
                or os.path.splitext(path)[1].lower() in TEMPLATE_EXTENSIONS):
            escaped = path.replace("\\", "\\\\").replace('"', '\\"')
            osascript(
                'tell application "Microsoft PowerPoint" to open POSIX file "%s"' % escaped
            )
            return
        # -g: behind the app the user is in, as the Apple Event open left it;
        # the access still comes with the file (measured).
        try:
            done = subprocess.run(["open", "-g", "-b", BUNDLE_ID, path],
                                  capture_output=True, text=True, timeout=15)
        except subprocess.TimeoutExpired as e:
            raise RuntimeError(
                f"macOS did not hand {path} to PowerPoint within 15 s. Check that "
                "PowerPoint starts, then call ppt_open_presentation again.") from e
        if done.returncode != 0:
            raise RuntimeError(
                f"macOS could not hand {path} to PowerPoint: "
                f"{(done.stderr or done.stdout).strip() or done.returncode}")


def show_file_refusal(path):
    """Why the slide show file at ``path`` cannot be opened for editing now,
    as the error to raise, or None when the VBA add-in can open it.

    Asked before anything is written, so ppt_open_presentation refuses before
    it makes a copy in PowerPoint's container, and names the caller's file.
    """
    from backend import vba

    if not vba.ENABLED:
        return _no_show_route(path, "PPT_MAC_VBA=off turns it off here: remove "
                                    "the setting from the server's env, or set it "
                                    "to on, and restart the server.")
    reason = vba.unavailable_reason()
    if reason is not None:
        return _no_show_route(path, f"it could not be loaded ({reason}).")
    return None


def _no_show_route(path, why):
    return RuntimeError(
        f"{path} is a slide show file. Handed over the way Finder or "
        "AppleScript does it, PowerPoint for Mac starts its slide show full "
        "screen, with no window to edit through, and closes it when the show "
        f"ends. The VBA add-in opens it for editing, but {why} Or save a copy "
        "as .pptx and open that.")


def handle_com_error(exc: BaseException) -> dict:
    """Parse a failure into the structured dict the error responses expect.

    Named for its Windows counterpart so ``ppt_com.app`` needs no branch. The
    keys match, with the Apple Event error number standing in for the HRESULT.
    """
    number = error_number(exc)
    return {
        "hresult": number,
        "message": str(exc) or "Unknown Apple Event error",
        "source": "Microsoft PowerPoint",
        "description": getattr(exc, "errormessage", None),
    }


# Global singleton, matching the Windows module.
ppt = PowerPointAppleEventWrapper()


# ---------------------------------------------------------------------------
# Walking the object model
#
# The helpers every tool module needs before it can touch anything, the slide,
# the shape on it, the presentation it belongs to, and the number Windows would
# have reported for a macOS enumerator. They live here rather than in one of
# the tool modules because a tool module that imported another one would meet
# the import cycle ``ppt_com`` already sets up, and lose.
# ---------------------------------------------------------------------------


def target_window(pres):
    """The window a deck is edited through, or a refusal naming what is wrong.

    A document can outlive its window. PowerPoint's own logs show it closing a
    window and never freeing the document behind it, and the deck then sits in
    `presentations` answering questions, holding all its slides, and invisible
    to the person at the machine. Every tool here that shows a slide reaches
    for `document_windows[1]`, which in that state raises -1728 and says
    nothing about why.

    The state is recoverable: closing the deck and opening the file again
    brings a window back, and a saved file is untouched by any of it.
    """
    if count_of(pres, k.document_window) == 0:
        raise AppleEventError(
            "This presentation is still open inside PowerPoint but has no "
            "window, so there is no editor to drive and nothing on screen. "
            "That happens when a window is closed and the document behind it "
            "is not, which PowerPoint does on its own. Its slides are intact "
            "and a saved file is untouched. Close it with "
            "ppt_close_presentation(save_changes=false) and open it again "
            "with ppt_open_presentation."
        )
    return pres.document_windows[1]


def slide_total(pres) -> int:
    """How many slides a deck has, asked of the deck in one event.

    ``count(pres.slides)`` reads every slide to count them, about 80 ms on a
    deck of 50 and more as it grows, and ``slide_at`` runs on nearly every
    call. The deck answers its own count at once. A reference that no longer
    reaches a deck raises here (-1728) where the list read answers empty, so
    that case falls back to the list read, whose 0 ``slide_at`` turns into the
    message for a dead reference. Any other failure of the quick count takes
    the same, slower, route to the same number.
    """
    try:
        return count_of(pres, k.slide)
    except Exception:  # noqa: BLE001 - the list read answers it, and says why if it cannot
        return count(pres.slides)


def slide_at(pres, slide_index: int):
    """Return a slide reference, checking the index first.

    An out of range element reference does not fail where it is built, it fails
    somewhere later with -1728 and no mention of the index, so the range is
    checked here where the number is still in hand.
    """
    total = slide_total(pres)
    if total == 0:
        # `elements` turns -1728 into an empty list, so "this deck has no
        # slides" and "this reference no longer reaches a deck" arrive here
        # looking identical. A caller once read "The presentation has 0 slides"
        # while PowerPoint was in the act of dying underneath it, and went
        # looking for the missing slides rather than the missing application
        # (#191). Asking the deck its own name separates the two.
        try:
            pres.name()
        except CommandError as exc:
            raise AppleEventError(
                "The presentation this call was working on can no longer be "
                f"reached (Apple Event error {error_number(exc)}). It is not "
                "an empty deck; the reference itself is dead, which happens "
                "when the file is renamed by a save, closed, or PowerPoint "
                "restarts underneath the session. Call "
                "ppt_list_presentations to see what is open now."
            ) from exc
    if slide_index < 1 or slide_index > total:
        raise ValueError(
            f"Slide index {slide_index} is out of range. "
            f"The presentation has {total} slides (1-based)."
        )
    return pres.slides[slide_index]


def shape_by_name_or_index(slide, name_or_index):
    """Find a shape on a slide by name or 1-based index.

    Built out of ``shapes_of`` rather than ``slide.shapes``, because asking
    PowerPoint for a slide's shapes hands back references addressed by
    subclass and the second of those does not resolve.
    """
    shapes = shapes_of(slide)
    if isinstance(name_or_index, int):
        if name_or_index < 1 or name_or_index > len(shapes):
            raise ValueError(
                f"Shape index {name_or_index} out of range (1-{len(shapes)})"
            )
        return shapes[name_or_index - 1]
    for shape in shapes:
        if shape.name() == name_or_index:
            return shape
    raise ValueError(f"Shape '{name_or_index}' not found on slide")


def windows_constant(table, keyword, default=None):
    """Turn a macOS enumerator back into the Windows constant it stands for.

    ``to_keyword`` goes one way, and reading a property needs the other. The
    generated tables are keyed by the Windows constant, and they are small
    enough that a scan costs less than keeping a second index in step with
    them.
    """
    for value, word in table.items():
        if word == keyword:
            return value
    return default


def full_names(app) -> list:
    """Every open presentation's full name, in one Apple Event."""
    return [str(name) for name in elements(app.presentations.full_name)]


def resolve_presentation(
    app,
    presentation_index: Optional[int] = None,
    presentation_name: Optional[str] = None,
):
    """Return a presentation by index, by name, or the session target.

    The counterpart of the helper of the same name on the Windows side, raising
    the same errors with the same wording.
    """
    if presentation_index is not None and presentation_name is not None:
        raise ValueError(
            "Specify either presentation_index or presentation_name, not both"
        )

    presentations = elements(app.presentations)

    if presentation_index is not None:
        total = len(presentations)
        if presentation_index < 1 or presentation_index > total:
            raise ValueError(
                f"Presentation index {presentation_index} out of range (1-{total})"
            )
        return presentations[presentation_index - 1]

    if presentation_name is not None:
        if not presentations:
            raise RuntimeError(
                "No presentation is open. "
                "Use ppt_create_presentation or ppt_open_presentation first."
            )
        matches = []
        available = []
        for index, pres in enumerate(presentations, start=1):
            name = pres.name()
            available.append(f"  [{index}] {name}")
            if composed(name) == composed(presentation_name):
                matches.append((index, pres))
        if len(matches) == 1:
            return matches[0][1]
        if len(matches) > 1:
            match_list = ", ".join(
                f"[{index}] {presentation_name}" for index, _ in matches
            )
            raise ValueError(
                f"Multiple presentations match name '{presentation_name}': "
                f"{match_list}. Use presentation_index to disambiguate."
            )
        raise ValueError(
            f"No presentation named '{presentation_name}'. "
            f"Available presentations:\n" + "\n".join(available)
        )

    if not presentations:
        raise RuntimeError(
            "No presentation is open. "
            "Use ppt_create_presentation or ppt_open_presentation first."
        )
    return ppt._get_pres_impl()
