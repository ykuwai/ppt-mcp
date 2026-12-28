"""COM connection lifecycle management for PowerPoint automation.

Handles CoInitialize, Dispatch, GetActiveObject, error recovery, and cleanup.
PowerPoint supports only a single running instance, so this provides
singleton-like access to the Application COM object.
"""

import functools
import gc
import logging
import os
import re
import sys
import threading
import time
import unicodedata
from concurrent.futures import (
    CancelledError as FuturesCancelledError,
    Future,
    TimeoutError as FuturesTimeoutError,
)
from contextvars import ContextVar
from queue import Empty, Queue
from typing import Any, Callable, Optional
from urllib.parse import unquote

from utils import autosave, coauthoring, held_refs
from utils.foreground import Foreground, run_keeping_foreground

logger = logging.getLogger(__name__)

# pywin32 only installs on Windows, and this module has to stay importable
# everywhere so the macOS backend and the pure-schema tests can be collected
# (#185). The stand-in com_error is never raised off Windows, because nothing
# here runs there; it exists so the `except` clauses stay well formed.
if sys.platform == "win32":
    import pythoncom
    import pywintypes
    import win32com.client
else:  # pragma: no cover - non-Windows
    pythoncom = None
    win32com = None

    class _NotWindows:
        class com_error(Exception):
            """Placeholder so except clauses remain valid off Windows."""

            hresult = None
            strerror = None
            excepinfo = None

    pywintypes = _NotWindows()


def share_type_information(dynamic, com_error, null_iid, funcdesc_kind, invoke_func) -> dict:
    """Bind each COM name once per interface, not once per object.

    pywin32's late binding gives every object PowerPoint hands back a fresh
    LazyDispatchItem, and every attribute's first use on it is bound again
    through ITypeComp, as if shape 2's .Left were nothing like shape 1's. On a
    deck of 50 slides of 25 shapes that was 80% of a layout check's time: 87 s,
    of which 11 s was PowerPoint (#264). The item a name is bound into is the
    interface's, not the object's, so objects of one interface share it.
    Reading the same five slides both ways gave identical facts, in 2.2 s
    against 8.0 s.

    ``dynamic`` is ``win32com.client.dynamic``; ``com_error`` what its type
    information raises; ``funcdesc_kind`` and ``invoke_func`` pythoncom's
    DESCKIND_FUNCDESC and INVOKE_FUNC. An object without a type library keeps
    pywin32's own path, and so does one whose interface is ``null_iid``: type
    information made up by different servers can all say IID_NULL and mean
    different members.

    Only what the type library says is shared. What pywin32 guesses from one
    object's answer stays with that object; see ``keep_guesses_per_object``.

    Returns the shared olereprs by interface, for ``wrap_known_interfaces``.
    """
    original = dynamic.MakeOleRepr
    shared = {}
    shared_ids = set()

    def make_ole_repr(dispatch, typeinfo, typecomp):
        if typeinfo is None or typecomp is None:
            return original(dispatch, typeinfo, typecomp)
        try:
            interface = typeinfo.GetTypeAttr()[0]
        except com_error:
            return original(dispatch, typeinfo, typecomp)
        if interface == null_iid:
            return original(dispatch, typeinfo, typecomp)
        olerepr = shared.get(interface)
        if olerepr is None:
            olerepr = shared[interface] = original(dispatch, typeinfo, typecomp)
            shared_ids.add(id(olerepr))
        return olerepr

    dynamic.MakeOleRepr = make_ole_repr
    keep_guesses_per_object(dynamic, shared_ids, funcdesc_kind, invoke_func)
    return shared


def is_guess(entry, funcdesc_kind, invoke_func) -> bool:
    """Whether a map entry is pywin32's guess rather than the type library's.

    A real method is a FUNCDESC invoked as a function, and a property that takes
    arguments, moved into the method map so it can be called, is marked
    ``wasProperty``. Anything else in the method map was put there by
    ``CDispatch.__getattr__`` because one object answered a property read with
    an error that a method call would also give.
    """
    if entry.wasProperty:
        return False
    desc = entry.desc
    return (desc is None
            or getattr(desc, "desckind", None) != funcdesc_kind
            or getattr(desc, "invkind", None) != invoke_func)


def keep_guesses_per_object(dynamic, shared_ids, funcdesc_kind, invoke_func) -> None:
    """Keep what pywin32 learns from one object's answer on that object alone.

    When a property read answers with one of ERRORS_BAD_CONTEXT,
    ``CDispatch.__getattr__`` records the name as a method in
    ``_olerepr_.mapFuncs``, which is looked at before the properties, and
    ``__setattr__`` records a dispid it looked up by name. Shared, one shape's
    odd answer made that property a bound method on every shape after it.

    So after each read and each write, an entry that came from such a guess is
    taken back out of a shared olerepr. The object that guessed keeps the
    method in its own ``_builtMethods_``, which ``__getattr__`` looks at first,
    so it behaves as in stock pywin32, and every other object asks for itself.
    ``shared_ids`` holds the ids of the olereprs ``share_type_information``
    shares; an olerepr of its own is left to pywin32.

    ``is_guess`` reads ``desckind`` and ``invkind`` off pywin32's FUNCDESC
    objects. Were a pywin32 to give plain tuples, every method would count as
    a guess and lose only the sharing, not its answer; the Windows test pins
    that real methods stay shared.
    """
    cdispatch = dynamic.CDispatch
    original_get = cdispatch.__getattr__
    original_set = cdispatch.__setattr__

    def __getattr__(self, attr):
        olerepr = self.__dict__.get("_olerepr_")
        if olerepr is None or id(olerepr) not in shared_ids or attr in olerepr.mapFuncs:
            return original_get(self, attr)
        try:
            return original_get(self, attr)
        finally:
            entry = olerepr.mapFuncs.get(attr)
            if entry is not None and is_guess(entry, funcdesc_kind, invoke_func):
                olerepr.mapFuncs.pop(attr, None)

    def __setattr__(self, attr, value):
        olerepr = self.__dict__.get("_olerepr_")
        if olerepr is None or id(olerepr) not in shared_ids or attr in olerepr.propMap:
            return original_set(self, attr, value)
        try:
            return original_set(self, attr, value)
        finally:
            entry = olerepr.propMap.get(attr)
            if entry is not None and entry.desc is None:
                olerepr.propMap.pop(attr, None)

    cdispatch.__getattr__ = __getattr__
    cdispatch.__setattr__ = __setattr__


class _TypeCompWhenAsked:
    """A wrapper's ``_lazydata_``: its type information, and the ITypeComp
    pywin32 binds names through, asked for only when a name has to be bound.

    pywin32 unpacks ``_lazydata_`` as ``typeinfo, typecomp`` in
    ``CDispatch._LazyAddAttr_`` and nowhere else. With the olerepr shared, a
    name is bound once per interface, so most wrappers never need the
    ITypeComp at all, and asking PowerPoint for it was a round trip per object.
    Once asked for, it is kept for this wrapper's life, as pywin32 keeps it.
    """

    __slots__ = ("typeinfo", "com_error", "typecomp", "asked")

    def __init__(self, typeinfo, com_error):
        self.typeinfo, self.com_error = typeinfo, com_error
        self.typecomp, self.asked = None, False

    def __iter__(self):
        if not self.asked:
            self.asked = True
            try:
                self.typecomp = self.typeinfo.GetTypeComp()
            except self.com_error:
                # pywin32 then finds nothing to bind and asks the object by name.
                self.typecomp = None
        yield self.typeinfo
        yield self.typecomp


# "<PyITypeInfo at 0x... with obj at 0x...>": the second is the interface
# pointer itself, which pywin32 gives no other way.
_OBJECT_AT = re.compile(r"with obj at (0x[0-9A-Fa-f]+)>")
# Past this many, PowerPoint has been started again and the type informations
# held belong to one that has gone; they are let go of and read anew.
_TYPE_INFOS_KEPT = 256
_type_infos_here = threading.local()
# The type libraries whose type informations are kept: PowerPoint's and
# Office's. Not Excel's, which a chart's workbook brings in: letting go of a
# reference into an Excel that is ending waits for it, up to a minute, and
# utils/held_refs.py (#299) keeps them away from the worker for that reason.
_KEPT_LIBRARIES = frozenset({
    "{91493440-5A91-11CF-8700-00AA0060263B}",  # PowerPoint
    "{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}",  # Office
})


def _of_powerpoint(typeinfo) -> bool:
    """Whether a type information comes from PowerPoint's or Office's library."""
    try:
        library = typeinfo.GetContainingTypeLib()[0]
        return str(library.GetLibAttr()[0]).upper() in _KEPT_LIBRARIES
    except Exception:  # noqa: BLE001 - then it is not kept, and asked each time
        return False


def _interface_of(typeinfo):
    """The interface a type information describes, read once per type
    information on this thread.

    Each one read is kept, with its interface, by the address of the pointer
    pywin32 holds. While it is kept, COM hands this apartment the same proxy
    for that type information, and no other object can be given its address,
    so the address answers the interface without a call into PowerPoint. A
    type information whose address cannot be read is asked, as before, and so
    is one from any library but PowerPoint's and Office's (``_KEPT_LIBRARIES``).
    """
    found = _OBJECT_AT.search(repr(typeinfo))
    if found is None:
        return typeinfo.GetTypeAttr()[0]
    kept = getattr(_type_infos_here, "kept", None)
    if kept is None:
        kept = _type_infos_here.kept = {}
    entry = kept.get(found.group(1))
    if entry is not None:
        return entry[1]
    interface = typeinfo.GetTypeAttr()[0]
    if not _of_powerpoint(typeinfo):
        return interface
    if len(kept) >= _TYPE_INFOS_KEPT:
        kept.clear()
    kept[found.group(1)] = (typeinfo, interface)
    return interface


def forget_type_infos() -> None:
    """Let go of the type informations this thread keeps, before its
    apartment ends: a COM reference let go of after CoUninitialize can crash
    the process."""
    _type_infos_here.__dict__.pop("kept", None)


def wrap_known_interfaces(client, shared, gencache, com_error, null_iid) -> None:
    """Wrap an object of an interface already seen in two round trips, not four.

    Every COM object PowerPoint returns is wrapped by
    ``win32com.client.CDispatch._wrap_dispatch_``, which asks the object for
    its type information and that for its attributes (to look for a makepy
    class, which there is none of), then for an ITypeComp, and then
    ``share_type_information`` asks for the attributes again. Each is a call
    into PowerPoint's process, and a layout check of a long deck wraps tens of
    thousands of objects (#264).

    For an interface whose olerepr ``shared`` already holds, the wrapper is
    built here: one GetTypeInfo and one GetTypeAttr, the olerepr shared, the
    ITypeComp left until a name needs binding. The first object of an
    interface, an object with no type information, one that says IID_NULL and
    one makepy has a class for all take pywin32's own path, unchanged.

    The GetTypeAttr is asked once per type information, not once per object:
    ``_interface_of`` keeps each type information of PowerPoint's it has read, so PowerPoint
    hands every later object of that interface the same one, and its address
    finds the interface. A layout check of a 50-slide deck went from 8.1-8.8 s
    to 6.9-7.1 s (best of four, two rounds) with the same answer.
    """
    cdispatch = client.CDispatch
    original = cdispatch._wrap_dispatch_

    def _wrap_dispatch_(self, ob, userName=None, returnCLSID=None):
        try:
            typeinfo = ob.GetTypeInfo()
            interface = _interface_of(typeinfo) if typeinfo is not None else None
        except (com_error, AttributeError):
            return original(self, ob, userName, returnCLSID)
        if interface is None or interface == null_iid:
            return original(self, ob, userName, returnCLSID)
        olerepr = shared.get(interface)
        if olerepr is None or gencache.GetClassForCLSID(str(interface)) is not None:
            return original(self, ob, userName, returnCLSID)
        return cdispatch(ob, olerepr, userName, lazydata=_TypeCompWhenAsked(typeinfo, com_error))

    cdispatch._wrap_dispatch_ = _wrap_dispatch_


if sys.platform == "win32":
    import win32com.client.dynamic

    import win32com.client
    import win32com.client.gencache

    wrap_known_interfaces(
        win32com.client,
        share_type_information(win32com.client.dynamic, pythoncom.com_error, pythoncom.IID_NULL,
                               pythoncom.DESCKIND_FUNCDESC, pythoncom.INVOKE_FUNC),
        win32com.client.gencache, pythoncom.com_error, pythoncom.IID_NULL)


class QueuedCalls:
    """The COM futures one tool call has queued, so they can be cancelled.

    utils.offload puts one of these on pending_com_futures for the duration of
    a request and cancels it if the caller goes away.  A tool wrapper is free
    to call execute() several times, and the worker thread keeps running for a
    moment after cancellation, so registration and cancellation can genuinely
    overlap.  The lock makes that deterministic, and anything queued after the
    cancellation is cancelled on arrival rather than quietly running.
    """

    def __init__(self):
        self._lock = threading.Lock()
        self._futures = []
        self._cancelled = False

    def add(self, future) -> None:
        """Register a queued future, or cancel it if we are already too late."""
        with self._lock:
            if not self._cancelled:
                self._futures.append(future)
                return
        future.cancel()

    def cancel_all(self) -> None:
        """Cancel everything queued so far, and everything queued from now on."""
        with self._lock:
            self._cancelled = True
            futures = list(self._futures)
        for future in futures:
            future.cancel()


# The QueuedCalls for the request running on this context, so that
# utils.offload can cancel its COM work if the caller goes away (#198, #199).
# None means nobody is watching, which is the case for internal callers.
pending_com_futures: ContextVar = ContextVar("pending_com_futures", default=None)

# The presentation the running tool call named in its `presentation` argument,
# or None.  server.py sets it for the duration of a tools/call, execute() reads
# it on the calling thread and hands it to the worker with the operation, and
# the target lookup there prefers it over the session target.  The session
# target is one value for the whole process, and one process can serve several
# conversations at once (Claude Desktop starts a server once and routes every
# chat through it), so a deck named per call is the only target another
# conversation cannot move.
call_presentation: ContextVar = ContextVar("call_presentation", default=None)


def bind_call_presentation(local: threading.local, wanted: str,
                           func: Callable) -> Callable:
    """Wrap func so that it runs with `local.presentation` set to wanted.

    The worker reads the per-call target from a thread-local rather than from
    the wrapper instance, because an abandoned worker (issue #199) can still
    be finishing an operation while its replacement runs the next one.
    """
    @functools.wraps(func)
    def bound(*args, **kwargs):
        previous = getattr(local, "presentation", None)
        local.presentation = wanted
        try:
            return func(*args, **kwargs)
        finally:
            local.presentation = previous

    return bound


class UndoEntry:
    """One tool call's undo step: started once, before its first COM call.

    PowerPoint puts every change made through COM since the last
    ``Application.StartNewUndoEntry`` into one undo entry, and nothing started
    one, so a single Undo took back everything the tools had done to the deck,
    slides added included (#298). server.py sets one of these in
    ``call_undo_entry`` for each tool call that changes the deck, and
    ``execute`` starts the entry before the first operation of that call.
    """

    __slots__ = ("started",)

    def __init__(self):
        self.started = False


call_undo_entry: ContextVar = ContextVar("call_undo_entry", default=None)


def bind_undo_entry(wrapper, entry: UndoEntry, func: Callable) -> Callable:
    """Wrap func so that, run first in its tool call, it starts an undo entry.

    Only the first operation of the call starts one, so the call is one undo
    step however many operations it takes. A PowerPoint that is not running
    has nothing to undo, and is not started for this. Starting the entry is
    a courtesy: when it fails, the operation runs all the same.
    """
    @functools.wraps(func)
    def bound(*args, **kwargs):
        if not entry.started:
            entry.started = True
            try:
                if wrapper._app is not None:
                    wrapper._get_app_impl().StartNewUndoEntry()
            except Exception:  # noqa: BLE001 - never fail the tool for it
                logger.debug("Could not start an undo entry", exc_info=True)
        return func(*args, **kwargs)

    return bound


def composed(name) -> str:
    """A file's name or path in the one Unicode form names are compared in.

    PowerPoint for Mac answers the name of a saved deck decomposed ("デ" as
    "テ" and a separate mark), while a caller types it composed. The two are
    one file on a Mac, but not equal as strings.
    """
    return unicodedata.normalize("NFC", str(name))


def full_name_key(full_name: str) -> str:
    """Return the form in which a full name is compared.

    Case-insensitive, in one Unicode form (``composed``), and a URL is
    percent-decoded first: PowerPoint reports the FullName of a deck opened
    from SharePoint or OneDrive decoded
    (".../Shared Documents/Deck.pptx"), while a URL copied from the browser
    keeps its escapes (".../Shared%20Documents/Deck.pptx").
    """
    key = str(full_name).strip()
    if key.lower().startswith(("http://", "https://")):
        key = unquote(key)
    return composed(key).lower()


def pick_presentation(candidates, wanted: str):
    """Return the presentation a per-call `presentation` argument names.

    Args:
        candidates: (full_name, name, presentation) for every open deck.
        wanted: A full path or URL, a file name, or a file name without its
            extension, compared case-insensitively.  A full-name match wins
            over name matches, so two open files called Deck.pptx can still
            be told apart.

    Raises:
        ValueError: if nothing open matches, or if the name is ambiguous.
            Never falls back to another deck: the caller named this one.
    """
    key = composed(wanted).strip().lower()
    full_key = full_name_key(wanted)
    by_full = [c for c in candidates if full_name_key(c[0]) == full_key]
    if len(by_full) == 1:
        return by_full[0][2]
    by_name = [
        c for c in candidates
        if composed(c[1]).lower() == key
        or os.path.splitext(composed(c[1]))[0].lower() == key
    ]
    if len(by_name) == 1:
        return by_name[0][2]
    if len(by_name) > 1:
        raise ValueError(
            f"presentation '{wanted}' matches several open files: "
            f"{', '.join(str(c[0]) for c in by_name)}. "
            "Pass the full path (full_name) instead."
        )
    raise ValueError(
        f"presentation '{wanted}' is not open. Open presentations: "
        f"{', '.join(str(c[0]) for c in candidates) or 'none'}. "
        "Open it with ppt_open_presentation first."
    )


# HRESULTs that indicate PowerPoint is temporarily busy (e.g. modal dialog open).
# RPC_E_CALL_REJECTED (0x80010001): server rejected the call outright.
# RPC_E_SERVERCALL_RETRYLATER (0x8001010A): server explicitly says retry later.
#
# Both mean that *individual COM call* never started, so retrying THAT CALL is
# safe.  It does NOT follow that re-running the whole impl function is safe:
# an impl typically makes many COM calls, and if the rejection lands on the
# fifth one, re-running from the top repeats the first four (issue #200 -- e.g.
# ppt_add_slide(count=5) rejected on slide 3 would create slides 1-2 twice).
#
# So the worker waits for PowerPoint to become responsive BEFORE starting the
# operation, and does not re-run an operation that was rejected part-way
# through.  Only callers that pass idempotent=True are retried wholesale.
_BUSY_HRESULTS = frozenset({-2147418111, -2147417846})
# Total budget for waiting out a busy PowerPoint, in seconds.  Deliberately
# below the 30 s timeout in execute(): with the old fixed 5 x 3 s retries the
# worker could still be working after the caller had already given up, and
# then apply the operation the caller was told had failed.
_BUSY_WAIT_BUDGET = 15.0
# Backoff between busy probes.  The last value repeats until the budget runs out.
_BUSY_BACKOFF = (0.5, 1.0, 2.0, 3.0)
# How long the operation itself may take, once PowerPoint is responsive.
_CALL_TIMEOUT = 30.0
# Shown whenever the wait budget runs out, wherever in the wait it happens.
_BUSY_TIMEOUT_MESSAGE = (
    "PowerPoint did not respond within %.0fs. A dialog or menu is probably "
    "open. Close it and retry." % _BUSY_WAIT_BUDGET
)
# How long execute() gives a replacement worker to prove that PowerPoint
# answers again before it reports the connection as still being rebuilt.
# Short on purpose: a recovery that goes well should be invisible, and one
# that does not should not cost every later call another full timeout.
_HEALTH_WAIT = 2.0
_REBUILDING_MESSAGE = (
    "PowerPoint stopped responding and the connection is being rebuilt. "
    "Close any dialog open in PowerPoint, then retry."
)
# How long a caller waits for the worker to pick its operation up.  Time spent
# in the queue is not the operation's own time, and charging it to the call
# budget would misreport a healthy call that simply queued behind another one
# (issue #192).  It also matters for #199: a call that spends its whole budget
# queued cannot be told apart from a call the worker is stuck inside, and
# treating it as a wedge would abandon a perfectly good worker and let a
# replacement issue overlapping edits.
#
# Deliberately longer than one whole call budget, so a caller behind one slow
# but healthy operation is served rather than taken back.
_QUEUE_WAIT = 60.0
# Only the server's lifespan starts the worker. A caller that reaches the tools
# without running the server, a test or a script driving server.mcp directly,
# would otherwise queue onto nothing and wait out _QUEUE_WAIT for a message that
# blames "earlier operations" when there were none.
_NOT_STARTED_MESSAGE = (
    "The COM worker thread has not been started, so nothing would run this "
    "operation. The MCP server starts it when it runs; code that calls the "
    "tools without running the server has to call ppt.start() first."
)
_QUEUE_TIMEOUT_MESSAGE = (
    "PowerPoint did not start the operation within %.0fs because earlier "
    "operations were still running. It was cancelled rather than left to run "
    "later." % _QUEUE_WAIT
)
# When True, the server sends ESC to PowerPoint on the first busy rejection to
# dismiss any blocking modal dialog automatically.
# Opt-in: set PPT_AUTO_DISMISS_DIALOG=true in mcp.json env to enable:
#   "env": {"PPT_AUTO_DISMISS_DIALOG": "true"}
AUTO_DISMISS_DIALOG: bool = os.getenv("PPT_AUTO_DISMISS_DIALOG", "false").lower() in ("true", "1", "yes")


def _try_dismiss_ppt_dialog() -> None:
    """Send ESC to the PowerPoint window to dismiss any open modal dialog.

    Called once on the first RPC_E_CALL_REJECTED so the next retry can
    succeed without waiting for the user to notice.  ESC is safe: it cancels
    without committing, so no destructive side-effects occur.

    Implementation notes:
    - Uses win32gui (part of pywin32) to find the PowerPoint main window by
      class name "PPTFrameClass", then SetForegroundWindow + win32api.keybd_event
      to deliver the keystroke reliably without side-effects on keyboard state.
    - All errors are swallowed — this is best-effort only.
    """
    try:
        import win32api   # part of pywin32, already a project dependency
        import win32con
        import win32gui
        hwnd = win32gui.FindWindow("PPTFrameClass", None)
        if not hwnd:
            logger.debug("_try_dismiss_ppt_dialog: PPTFrameClass window not found")
            return
        win32gui.SetForegroundWindow(hwnd)
        time.sleep(0.15)  # brief pause for focus to settle
        # Use keybd_event instead of WScript.Shell.SendKeys — SendKeys resets
        # Num Lock / Caps Lock state before sending, causing spurious Windows
        # accessibility notifications ("Num Lock Off").  keybd_event sends
        # only the ESC key with no side-effects on keyboard toggle state.
        win32api.keybd_event(win32con.VK_ESCAPE, 0, 0, 0)
        win32api.keybd_event(win32con.VK_ESCAPE, 0, win32con.KEYEVENTF_KEYUP, 0)
        logger.info("Sent ESC to PowerPoint to dismiss open dialog")
    except Exception as exc:
        logger.debug("_try_dismiss_ppt_dialog failed (ignored): %s", exc)


def _caller_safe(exc: BaseException) -> BaseException:
    """Return an exception the calling thread can safely receive.

    The worker settles a future with whatever the operation raised, and the
    caller gets it back from Future.result().  Every tool wraps that call in
    `except Exception`, which does not catch SystemExit or KeyboardInterrupt:
    those would sail past the tool, past the server's dispatch, and take the
    event loop down with them.  Keeping the worker alive must not cost the
    caller its process, so a non-Exception BaseException is reported as a
    RuntimeError instead.
    """
    if isinstance(exc, Exception):
        return exc
    logger.error("Operation raised %s: %s", type(exc).__name__, exc)
    return RuntimeError(
        "The operation raised %s: %s" % (type(exc).__name__, exc)
    )


class PowerPointCOMWrapper:
    """Manages the lifecycle of a PowerPoint COM Application object.

    All COM operations are routed through a dedicated STA thread to ensure
    thread safety. The MCP server (which runs async) calls methods on this
    wrapper, which internally queues operations to the COM thread.
    """

    def __init__(self):
        self._app = None
        self._com_thread: Optional[threading.Thread] = None
        self._queue: Queue = Queue()
        self._running = False
        self._target_pres_full_name: Optional[str] = None  # session-level target (FullName for uniqueness)
        # Whether this server started PowerPoint, rather than finding it
        # running. Only then is it quit when its last presentation closes.
        self._launched_by_us = False
        # The process it was, when it could be read, so a PowerPoint that took
        # its place is not mistaken for it. See `_still_ours`.
        self._launched_pid: Optional[int] = None
        # What hands the foreground back after a call that took it; made on
        # first use, False where there is none. See utils.foreground.
        self._foreground_api: Any = None
        # The per-call target of the operation a worker is running, if its
        # tool call named one (see call_presentation).  Thread-local, because
        # an abandoned worker and its replacement can overlap.
        self._call_local = threading.local()
        # Which worker generation is the live one.  A worker abandoned after a
        # wedge keeps its own generation, sees that it is no longer current,
        # and stops touching shared state (issue #199).
        self._generation = 0
        # Clear while a replacement worker is still proving that PowerPoint
        # answers.  execute() then fails fast instead of queueing behind a
        # connection that may not be there.
        self._healthy = threading.Event()
        self._healthy.set()
        self._recover_lock = threading.Lock()

    def start(self) -> None:
        """Start the COM worker thread."""
        if self._running:
            return
        with self._recover_lock:
            self._running = True
            # A deliberate restart is a fresh start, not a continuation of the
            # last wedge.  Generation 0 skips the reattach probe, so a restart
            # that happens to catch PowerPoint busy behaves like a normal
            # start rather than inheriting the unbounded wait meant for
            # recovery.  A new queue cannot hand the worker a stop sentinel
            # left over from the previous shutdown either.
            self._generation = 0
            self._queue = Queue()
            self._healthy.set()
            self._start_worker(self._queue, self._generation)
        logger.info("COM worker thread started")

    def _start_worker(self, queue: Queue, generation: int) -> None:
        """Spawn a worker bound to one queue and one generation."""
        self._com_thread = threading.Thread(
            target=self._com_worker,
            args=(queue, generation),
            daemon=True,
            name="COM-Worker-%d" % generation,
        )
        self._com_thread.start()

    def stop(self) -> None:
        """Stop the COM worker thread and clean up."""
        if not self._running:
            return
        # Under the recovery lock, and read once.  A wedge confirmed at this
        # exact moment would otherwise swap the queue and the thread in
        # between, leaving the sentinel on the abandoned queue and the live
        # worker running while stop() reported success.  Clearing _running
        # here also stops any recovery that has not started yet, since
        # _recover_from_wedge checks it under this same lock.
        with self._recover_lock:
            self._running = False
            queue = self._queue
            thread = self._com_thread
        queue.put(None)  # sentinel to unblock the worker
        if thread and thread.is_alive():
            thread.join(timeout=5.0)
        logger.info("COM worker thread stopped")

    def _wait_until_responsive(self, deadline: float) -> None:
        """Block until PowerPoint stops rejecting calls, or the deadline passes.

        A cheap property read is used as the probe.  Doing this *before* the
        operation is what makes the busy handling safe: a dialog or open menu
        is almost always already up when the request arrives, so waiting here
        costs nothing in the common case and avoids having to re-run a
        partially-applied operation afterwards (issue #200).

        Only busy HRESULTs are handled.  Any other com_error is left alone so
        that _get_app_impl keeps its own stale-reference detection, and a
        missing app object simply skips the probe -- connecting is the job of
        _connect_impl.

        Args:
            deadline: time.monotonic() value after which to give up.  Shared
                across every wait for one queued operation, so a retry cannot
                start a second full budget on top of the first.

        Raises:
            pywintypes.com_error: the last busy rejection, if PowerPoint is
                still busy at the deadline.
        """
        if self._app is None:
            return
        attempt = 0
        while True:
            try:
                _ = self._app.Name
                return
            except pywintypes.com_error as e:
                if e.hresult not in _BUSY_HRESULTS:
                    # Stale reference or anything else: not this method's job.
                    return
                if attempt == 0 and AUTO_DISMISS_DIALOG:
                    # Optionally dismiss the blocking dialog via ESC so the
                    # next probe likely succeeds immediately.
                    _try_dismiss_ppt_dialog()
                remaining = deadline - time.monotonic()
                if remaining <= 0:
                    raise
                delay = _BUSY_BACKOFF[min(attempt, len(_BUSY_BACKOFF) - 1)]
                logger.warning(
                    "PowerPoint is busy (modal dialog open?). "
                    "Waiting %.1fs before probing again (%.1fs of budget left)...",
                    delay, remaining,
                )
                time.sleep(min(delay, remaining))
                attempt += 1
            except AttributeError:
                return  # app went away; _get_app_impl will reconnect

    def _foreground(self):
        """The Win32 foreground reader the worker hands the front back with,
        or None where there is none (off Windows, or if it cannot be made)."""
        if self._foreground_api is False:
            return None
        if self._foreground_api is None:
            try:
                self._foreground_api = Foreground() if sys.platform == "win32" else False
            except Exception:  # noqa: BLE001 - a tool must still run without it
                logger.debug("No foreground reader; PowerPoint may take the front", exc_info=True)
                self._foreground_api = False
            if self._foreground_api is False:
                return None
        return self._foreground_api

    def _run_item(self, func, args, kwargs, future, idempotent: bool) -> None:
        """Run one queued operation and settle its future.

        Returns immediately if the caller already gave up on this operation:
        execute() cancels the future on timeout, so anything still queued
        behind a slow operation is dropped instead of being applied minutes
        later, after the caller was told it had failed (issue #199).

        All waiting for one operation shares a single _BUSY_WAIT_BUDGET
        deadline, so however many times we probe or retry, the worker starts
        the operation within the window execute() allows for waiting.

        Split out of _com_worker so the busy-handling policy is unit-testable
        without a COM thread.
        """
        if future.cancelled():
            logger.warning(
                "Dropping %s: the caller stopped waiting for it",
                getattr(func, "__name__", func),
            )
            return

        deadline = time.monotonic() + _BUSY_WAIT_BUDGET
        attempt = 0
        started = False
        while True:
            try:
                self._wait_until_responsive(deadline)
            except pywintypes.com_error as e:
                logger.warning("Gave up waiting for PowerPoint: %s", e)
                if not started and not future.set_running_or_notify_cancel():
                    # The caller gave up while we waited.  Nothing was
                    # applied, so there is nobody to report the failure to.
                    return
                future.set_exception(RuntimeError(_BUSY_TIMEOUT_MESSAGE))
                return

            if not started:
                # Only now, with PowerPoint responsive and the call about to
                # go out, does this stop being cancellable.  Marking it
                # earlier meant a caller timing out during the wait could not
                # cancel, and the edit landed anyway.
                if not future.set_running_or_notify_cancel():
                    logger.warning(
                        "Dropping %s: the caller stopped waiting for it",
                        getattr(func, "__name__", func),
                    )
                    return
                started = True

            try:
                future.set_result(run_keeping_foreground(func, args, kwargs, self._foreground()))
                return
            except pywintypes.com_error as e:
                if e.hresult not in _BUSY_HRESULTS:
                    future.set_exception(e)
                    return
                if not idempotent:
                    # The operation was rejected part-way through.  Re-running
                    # it would repeat whatever it already applied, so surface
                    # the failure instead of duplicating work (issue #200).
                    future.set_exception(RuntimeError(
                        "PowerPoint became busy in the middle of the operation "
                        "(a dialog or menu is open?). The operation may have "
                        "been partially applied -- check the slide and retry."
                    ))
                    return
                busy_error = e
            except BaseException as e:
                # BaseException, not Exception: a SystemExit or
                # KeyboardInterrupt escaping here used to end the worker
                # thread while _running stayed True, leaving every later
                # request to queue up behind a worker that no longer existed
                # (issue #199).
                future.set_exception(_caller_safe(e))
                return

            # Idempotent (connect / attach): safe to re-run from the top.  Back
            # off before doing so -- when nothing is connected yet there is no
            # object to probe, so this sleep is the only thing giving a modal
            # dialog time to clear.
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                logger.warning("Idempotent operation still busy: %s", busy_error)
                future.set_exception(RuntimeError(_BUSY_TIMEOUT_MESSAGE))
                return
            delay = _BUSY_BACKOFF[min(attempt, len(_BUSY_BACKOFF) - 1)]
            logger.warning(
                "Busy during an idempotent operation, retrying in %.1fs: %s",
                min(delay, remaining), busy_error,
            )
            time.sleep(min(delay, remaining))
            attempt += 1

    def _recover_from_wedge(self, generation: int) -> bool:
        """Abandon a worker stuck inside a COM call and start a fresh one.

        An outgoing COM call cannot be cancelled from this side, so the stuck
        thread cannot be reclaimed.  It is a daemon thread and is left to
        finish or not.  What recovery buys is that the next operation meets a
        working worker instead of queueing behind the stuck one forever, which
        previously needed a client restart (issue #199).

        Args:
            generation: the worker generation the timed-out call belonged to.
                Recovery is skipped if that generation has already been
                replaced, so several callers timing out together still
                produce one replacement.

        Returns:
            True if this call performed the recovery.
        """
        with self._recover_lock:
            if generation != self._generation or not self._running:
                return False
            old_queue = self._queue
            self._generation = generation + 1
            self._healthy.clear()
            self._queue = Queue()
            logger.error(
                "The COM worker is stuck inside a PowerPoint call. Abandoning "
                "it and starting worker generation %d.", self._generation,
            )
            self._start_worker(self._queue, self._generation)

        # Outside the lock.  Everything the abandoned worker had not started
        # is dropped rather than applied once it unwedges, long after the
        # callers were told their operations had failed.
        while True:
            try:
                item = old_queue.get_nowait()
            except Empty:
                break
            if item is not None:
                item[3].cancel()
                item[5].set()  # stop the caller waiting out the queue budget
        # If the abandoned worker ever does return from its call it goes back
        # to get().  The sentinel stops it blocking there for good.
        old_queue.put(None)
        return True

    def _reattach_after_wedge(self, generation: int) -> None:
        """Prove PowerPoint answers again before letting traffic resume.

        A replacement worker runs in a fresh apartment, so the proxy the
        wedged worker held is useless here and is dropped.  Connecting proper
        is still _connect_impl's job; all this does is find out whether
        PowerPoint is answering at all.

        Staying unhealthy is the point.  A busy rejection most likely means
        the modal dialog that caused the wedge is still up, and reporting
        health then would turn the next call into a misleading "partially
        applied" error for an operation that never started.  Any other failure
        is reported as healthy so that _connect_impl can relaunch PowerPoint
        the way it always has.
        """
        self._app = None
        attempt = 0
        while self._running and generation == self._generation:
            try:
                app = win32com.client.GetActiveObject("PowerPoint.Application")
                _ = app.Name
                self._app = app
                logger.info("Reattached to PowerPoint after a wedged call")
                break
            except pywintypes.com_error as e:
                if e.hresult not in _BUSY_HRESULTS:
                    logger.warning(
                        "Could not reattach to PowerPoint after the wedge "
                        "(%s). The next operation will connect normally.", e,
                    )
                    break
                delay = _BUSY_BACKOFF[min(attempt, len(_BUSY_BACKOFF) - 1)]
                logger.warning(
                    "PowerPoint is still busy after the wedge, probing again "
                    "in %.1fs", delay,
                )
                time.sleep(delay)
                attempt += 1
            except Exception as e:
                logger.warning(
                    "Could not reattach to PowerPoint after the wedge (%s). "
                    "The next operation will connect normally.", e,
                )
                break

        if generation == self._generation:
            self._healthy.set()

    def _com_worker(self, queue: Queue, generation: int) -> None:
        """Worker thread that processes COM operations in an STA apartment.

        Each worker owns the queue it was started with rather than reading
        self._queue, so a worker abandoned after a wedge cannot drain the
        queue its replacement is serving (issue #199).
        """
        pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
        try:
            if generation > 0:
                self._reattach_after_wedge(generation)
            while self._running and generation == self._generation:
                item = queue.get()
                if item is None:
                    break
                func, args, kwargs, future, idempotent, dequeued = item
                # The caller's own budget for the operation starts here, not
                # when it was queued (issue #192).  Setting this on every path
                # out of the queue, the drop below included, is what stops a
                # caller waiting out the whole queue budget for an answer that
                # already exists.
                dequeued.set()
                if generation != self._generation:
                    # Abandoned while this item sat in the queue, so it
                    # arrived after _recover_from_wedge had drained it.
                    future.cancel()
                    break
                # References to an Excel that has ended since go now, when
                # letting go of them takes no time (#299).
                try:
                    held_refs.held.let_go_of_ended()
                except Exception:  # noqa: BLE001 - never in the way of the item
                    logger.debug("Letting go of held references failed", exc_info=True)
                try:
                    self._run_item(func, args, kwargs, future, idempotent)
                except BaseException:
                    # _run_item settles the future itself; reaching here means
                    # something escaped it entirely.  Log and keep the worker
                    # alive rather than silently abandoning the queue.
                    logger.exception("COM worker item failed unexpectedly")
                    if not future.done():
                        future.set_exception(
                            RuntimeError("The COM worker failed unexpectedly.")
                        )
        finally:
            try:
                held_refs.held.leave_behind()
            except Exception:  # noqa: BLE001 - never in the way of stopping
                logger.debug("Leaving held references behind failed", exc_info=True)
            # An abandoned worker shares self._app with the live one and must
            # not clear it on the way out.
            if generation == self._generation:
                self._cleanup_com()
            forget_type_infos()
            pythoncom.CoUninitialize()

    def execute(self, func: Callable, *args: Any,
                idempotent: bool = False, **kwargs: Any) -> Any:
        """Execute a function on the COM thread and return its result.

        This is the main entry point for all COM operations from async code.
        It queues the operation and blocks until completion.

        Args:
            func: The function to execute on the COM thread
            idempotent: Keyword-only, and not forwarded to func.  Pass True
                only when re-running func from the top has no cumulative
                effect (connecting, attaching).  Such operations are retried
                wholesale if PowerPoint turns busy mid-call; everything else
                fails instead, so a half-applied operation is never silently
                repeated (issue #200).
            *args, **kwargs: Arguments to pass to func

        Returns:
            The return value of func

        The wait is in two parts.  Time spent queued behind other operations
        belongs to the queue, not to this operation, so the call budget only
        starts once the worker picks the item up (issue #192).  Keeping them
        apart is also what makes a wedge identifiable at all: a call that used
        up its budget waiting in line looks exactly like one the worker is
        stuck inside, and abandoning the worker for it would be a bug.

        Raises:
            RuntimeError: if the COM worker thread has died, if a previous
                call wedged it and the replacement has not reconnected yet,
                or if either wait times out.
            Any exception raised by func
        """
        if not self._healthy.wait(_HEALTH_WAIT):
            # A replacement worker is still probing.  Queueing here would
            # cost another full timeout to learn what is already known
            # (issue #199).
            raise RuntimeError(_REBUILDING_MESSAGE)

        if self._com_thread is None and not self._running:
            raise RuntimeError(_NOT_STARTED_MESSAGE)

        if self._com_thread is not None and not self._com_thread.is_alive():
            # Nothing is draining the queue any more, so queueing would just
            # burn the full timeout before failing (issue #199).
            raise RuntimeError(
                "The COM worker thread is no longer running. "
                "Restart the MCP server to reconnect to PowerPoint."
            )

        # Co-authoring first, so that it runs inside the per-call target
        # binding below and finds the same deck as the operation.
        coauthoring_call = coauthoring.call_coauthoring.get()
        if coauthoring_call is not None:
            func = coauthoring.bind_call_coauthoring(self, coauthoring_call, func)
        wanted = call_presentation.get()
        if wanted is not None:
            func = bind_call_presentation(self._call_local, wanted, func)
        # Outermost, so the entry is started before anything the call does,
        # its co-authoring check included.
        undo_entry = call_undo_entry.get()
        if undo_entry is not None and not undo_entry.started:
            func = bind_undo_entry(self, undo_entry, func)

        future: Future = Future()
        dequeued = threading.Event()
        # Under the recovery lock, so that the generation this call is
        # attributed to and the queue it lands on are the same pair.  Without
        # it a recovery could swap the queue in between, and the item would
        # sit behind the sentinel on a queue no worker serves.
        with self._recover_lock:
            if not self._healthy.is_set():
                # A recovery started while the health gate was being read.
                raise RuntimeError(_REBUILDING_MESSAGE)
            generation = self._generation
            self._queue.put((func, args, kwargs, future, idempotent, dequeued))
        watching = pending_com_futures.get()
        if watching is not None:
            watching.add(future)

        if not dequeued.wait(_QUEUE_WAIT):
            # Still in the queue.  Take it back rather than let it run against
            # a deck that has moved on, long after this call reported failure.
            if future.cancel():
                raise RuntimeError(_QUEUE_TIMEOUT_MESSAGE)
            # It started in the moment the wait expired, so it gets its budget
            # after all.
        # The worker may spend up to _BUSY_WAIT_BUDGET waiting for PowerPoint
        # before it even starts, so the caller has to allow for that on top of
        # the time the operation itself gets.  Otherwise the caller could
        # abandon the future while the worker is still applying the edit.
        try:
            return future.result(timeout=_BUSY_WAIT_BUDGET + _CALL_TIMEOUT)
        except FuturesCancelledError:
            # The caller went away and utils.offload cancelled this before the
            # worker started it.  Report it as an ordinary error so the tool
            # wrapper can render it; nobody is waiting for the answer anyway.
            raise RuntimeError(
                "The operation was cancelled before PowerPoint started it."
            ) from None
        except FuturesTimeoutError:
            if future.done():
                # Not our timeout: either func itself raised TimeoutError
                # (concurrent.futures.TimeoutError *is* the builtin since
                # 3.11, so the two are indistinguishable by type), or the
                # operation finished in the moment the wait expired. Either
                # way there is a real outcome to hand back.
                return future.result()
            # Cancel so the worker skips this item if it has not started it.
            # An operation already in flight cannot be cancelled -- COM
            # outgoing calls are not interruptible -- but everything queued
            # behind it is dropped rather than applied after the fact.
            cancelled = future.cancel()
            if cancelled:
                raise RuntimeError(
                    "PowerPoint did not finish the operation within %.0fs "
                    "and it was cancelled."
                    % (_BUSY_WAIT_BUDGET + _CALL_TIMEOUT)
                ) from None
            if future.done():
                # It finished in the moment between the timeout and the
                # cancel; the caller may as well have the outcome.
                return future.result()

            # The future could be neither cancelled nor read, so the worker
            # is inside the call and has been for the whole budget.  The
            # budget started when the worker picked the item up, so this is
            # time spent in the call and not in the queue, which is what makes
            # it evidence of a wedge rather than of a busy worker.  Callers
            # queued behind it cancel cleanly and must not each trigger
            # another replacement.
            recovered = self._recover_from_wedge(generation)
            raise RuntimeError(
                "PowerPoint did not finish the operation within %.0fs and it "
                "was left running, so it may still be applied.%s"
                % (
                    _BUSY_WAIT_BUDGET + _CALL_TIMEOUT,
                    " A fresh connection is being established."
                    if recovered else "",
                )
            ) from None

    def _app_pid(self) -> Optional[int]:
        """The process id of the PowerPoint this wrapper holds, or None when
        it cannot be read."""
        try:
            import win32process
        except ImportError:
            return None
        # Application has no usable HWND (late binding answers with a bound
        # method), so ask a document window first. A just-started PowerPoint
        # has none, so fall back on its main frame, which exists from the
        # moment Dispatch returns, hidden or not.
        for handle in (
            lambda: self._app.ActiveWindow.HWND,
            lambda: self._app.Windows(1).HWND,
        ):
            try:
                hwnd = handle()
                if hwnd:
                    return win32process.GetWindowThreadProcessId(hwnd)[1]
            except Exception:  # noqa: BLE001 - try the next way of asking
                logger.debug("Could not read a window handle", exc_info=True)
        try:
            import win32gui
            pids = set()

            def _frame(hwnd, _):
                if win32gui.GetClassName(hwnd) == "PPTFrameClass":
                    pids.add(win32process.GetWindowThreadProcessId(hwnd)[1])

            win32gui.EnumWindows(_frame, None)
        except Exception:  # noqa: BLE001 - no id is better than a wrong one
            logger.debug("Could not enumerate PowerPoint frames", exc_info=True)
            return None
        # Two PowerPoints running makes the frame ambiguous.
        return next(iter(pids)) if len(pids) == 1 else None

    def _still_ours(self) -> bool:
        """Whether the PowerPoint held now is the one this server started.

        When the process id could not be read at launch, the flag alone
        decides, as it did before the id was kept.
        """
        if not self._launched_by_us:
            return False
        if self._launched_pid is None:
            return True
        return self._app_pid() == self._launched_pid

    def _connect_impl(self, visible: Optional[bool] = None, allow_launch: bool = True) -> Any:
        """Internal: connect to PowerPoint on the COM thread.

        When allow_launch is False, this only attaches to an already-running
        PowerPoint instance; if none is running, ConnectionError is raised.
        """
        if self._app is not None:
            try:
                _ = self._app.Name
                if visible is not None:
                    self._app.Visible = visible
                return self._app
            except pywintypes.com_error as e:
                if e.hresult in _BUSY_HRESULTS:
                    raise  # PowerPoint busy — _run_item decides whether to retry
                logger.warning("Stale COM reference, reconnecting...")
                self._app = None
            except AttributeError:
                logger.warning("Stale COM reference, reconnecting...")
                self._app = None

        # Try existing instance first
        launched_new = False
        try:
            self._app = win32com.client.GetActiveObject("PowerPoint.Application")
            logger.info("Attached to existing PowerPoint instance")
            self._launched_by_us = False
            self._launched_pid = None
        except pywintypes.com_error as e:
            if e.hresult in _BUSY_HRESULTS:
                # PowerPoint is running but busy (modal dialog). Re-raise as
                # pywintypes.com_error so _com_worker's retry loop handles it.
                raise
            if not allow_launch:
                raise ConnectionError(
                    "PowerPoint is not running. Call ppt_connect, "
                    "ppt_create_presentation, or ppt_open_presentation first."
                ) from e
            try:
                self._app = win32com.client.Dispatch("PowerPoint.Application")
                logger.info("Launched new PowerPoint instance via Dispatch")
                launched_new = True
                self._launched_by_us = True
                self._launched_pid = self._app_pid()
            except pywintypes.com_error as e2:
                if e2.hresult in _BUSY_HRESULTS:
                    raise  # PowerPoint busy — _run_item decides whether to retry
                raise ConnectionError(
                    f"Failed to connect to PowerPoint. Is it installed? Error: {e2.strerror}"
                ) from e2

        if visible is not None:
            self._app.Visible = visible
        elif launched_new and not self._app.Visible:
            # Only force visibility when we ourselves started PowerPoint.
            # Don't yank a user-hidden running instance to the foreground.
            self._app.Visible = True

        if self._launched_by_us and self._launched_pid is None:
            # PowerPoint has no window to ask about until it is visible.
            self._launched_pid = self._app_pid()

        return self._app

    def _get_app_impl(self, allow_launch: bool = False) -> Any:
        """Internal: get app on COM thread.

        By default refuses to launch PowerPoint — the vast majority of tools
        operate on an already-open presentation and should fail fast if
        PowerPoint is not running, instead of silently spawning it.
        """
        if self._app is None:
            return self._connect_impl(allow_launch=allow_launch)
        try:
            _ = self._app.Name
            return self._app
        except pywintypes.com_error as e:
            if e.hresult in _BUSY_HRESULTS:
                raise  # PowerPoint busy — _run_item decides whether to retry
            logger.warning("COM connection lost, reconnecting...")
            self._app = None
            return self._connect_impl(allow_launch=allow_launch)
        except AttributeError:
            logger.warning("COM connection lost, reconnecting...")
            self._app = None
            return self._connect_impl(allow_launch=allow_launch)

    def _find_target_pres_impl(self, app) -> Optional[Any]:
        """Internal: locate the session target presentation, or None.

        Matches on FullName.  When the target is no longer open, the stored
        target is cleared so callers fall back to ActivePresentation.

        A presentation named by the running tool call (call_presentation)
        takes precedence and is never None: it raises ValueError when that
        deck is not open, rather than falling back to one the caller did not
        name.  The session target is left as it is.
        """
        wanted = getattr(self._call_local, "presentation", None)
        if wanted is not None:
            candidates = []
            for i in range(1, app.Presentations.Count + 1):
                p = app.Presentations(i)
                candidates.append((p.FullName, p.Name, p))
            return pick_presentation(candidates, wanted)
        if not self._target_pres_full_name:
            return None
        for i in range(1, app.Presentations.Count + 1):
            try:
                p = app.Presentations(i)
                if p.FullName == self._target_pres_full_name:
                    return p
            except Exception:
                pass
        # Target was closed since last activation — clear and fall back
        logger.warning(
            "Target presentation '%s' is no longer open; "
            "falling back to ActivePresentation",
            self._target_pres_full_name,
        )
        self._target_pres_full_name = None
        return None

    def _get_pres_impl(self) -> Any:
        """Internal: get target presentation on COM thread.

        Returns the session-level target presentation if one has been set via
        _set_target_pres_impl and the file is still open.  Falls back to
        ActivePresentation when no target is set or when the target was closed.

        This deliberately does NOT activate the presentation's window: doing so
        on every tool call yanked PowerPoint to the foreground and stole focus
        from whatever the user was doing (issue #183).  Operations that need to
        follow the edit use _get_target_window_impl(), which drives the target
        deck's own window without activating it.
        """
        app = self._get_app_impl()
        pres = self._find_target_pres_impl(app)
        if pres is not None:
            return pres
        return app.ActivePresentation

    def _get_target_window_impl(self) -> Optional[Any]:
        """Internal: get the DocumentWindow to drive, without activating it.

        Returns the target presentation's first window when a session target is
        set, otherwise app.ActiveWindow.  Returns None when the target deck has
        no window (opened with with_window=False) — callers must not silently
        fall back to ActiveWindow there, since that belongs to another deck.
        """
        app = self._get_app_impl()
        pres = self._find_target_pres_impl(app)
        if pres is not None:
            try:
                if pres.Windows.Count == 0:
                    return None
                return pres.Windows(1)
            except Exception:
                return None
        try:
            if app.Windows.Count == 0:
                return None
            return app.ActiveWindow
        except Exception:
            return None

    def _activate_target_window_impl(self) -> Any:
        """Internal: bring the target presentation's window to the front.

        Reserved for the handful of operations COM will only perform on an
        active view — Shape.Select() and TextRange.Select() + ExecuteMso().
        Everything else must use _get_target_window_impl(), which drives the
        window without stealing focus (issue #183).

        Raises RuntimeError when the target deck has no window, rather than
        letting the caller fail later with an opaque COM error.
        """
        window = self._get_target_window_impl()
        if window is None:
            raise RuntimeError(
                "This operation needs an active PowerPoint window, but the "
                "target presentation has none (opened with with_window=False?)."
            )
        try:
            window.Activate()
        except Exception as e:
            logger.warning("Could not activate presentation window: %s", e)
        return window

    def _activate_target_window_for_command_impl(self) -> Optional[Any]:
        """Internal: make sure a CommandBars command reaches the target deck.

        CommandBars.ExecuteMso (Undo, Redo, any ribbon command) acts on the
        active window, whichever presentation that belongs to.  With a target
        set, per call or for the session, this brings the target's window to
        the front first, and raises RuntimeError if it does not get there:
        undoing the last edit of some other deck is worse than not undoing.
        With no target set, the active window is what the caller means and
        nothing is done.

        Returns the window that was active before, when another deck's window
        had to give way, so that a caller whose command leaves nothing to look
        at (Undo, Redo) can hand the front back; None when nothing moved.
        """
        app = self._get_app_impl()
        pres = self._find_target_pres_impl(app)
        if pres is None:
            return None
        try:
            previous = app.ActiveWindow
            if previous.Presentation.FullName == pres.FullName:
                previous = None
        except Exception:
            previous = None
        self._activate_target_window_impl()
        try:
            active = app.ActiveWindow.Presentation.FullName
        except Exception:
            active = None
        if active != pres.FullName:
            raise RuntimeError(
                f"The window of '{pres.Name}' could not be brought to the "
                "front, and this command acts on the active window, which "
                "belongs to another presentation. Nothing was run."
            )
        return previous

    def _set_target_pres_impl(self, name_or_index) -> dict:
        """Internal: set session-level target presentation on COM thread."""
        app = self._get_app_impl()
        if app.Presentations.Count == 0:
            raise RuntimeError("No presentation is open in PowerPoint.")

        pres = None
        if isinstance(name_or_index, int):
            if name_or_index < 1 or name_or_index > app.Presentations.Count:
                raise ValueError(
                    f"Presentation index {name_or_index} out of range "
                    f"(1-{app.Presentations.Count})"
                )
            pres = app.Presentations(name_or_index)
        else:
            name_lower = name_or_index.lower()
            full_key = full_name_key(name_or_index)
            matches = []
            for i in range(1, app.Presentations.Count + 1):
                p = app.Presentations(i)
                if p.Name.lower() == name_lower or full_name_key(p.FullName) == full_key:
                    matches.append(p)
            if len(matches) == 0:
                open_names = [
                    app.Presentations(i).Name
                    for i in range(1, app.Presentations.Count + 1)
                ]
                raise ValueError(
                    f"Presentation '{name_or_index}' not found. "
                    f"Open presentations: {open_names}"
                )
            if len(matches) > 1:
                raise ValueError(
                    f"Multiple presentations match '{name_or_index}': "
                    f"{[p.Name for p in matches]}. Use a more specific name."
                )
            pres = matches[0]

        # Bring the presentation's window to the front
        try:
            pres.Windows(1).Activate()
        except Exception as e:
            logger.warning("Could not activate presentation window: %s", e)

        # Store FullName (includes path) to uniquely identify the presentation
        # even if another file with the same basename is later opened.
        self._target_pres_full_name = pres.FullName
        index = None
        for i in range(1, app.Presentations.Count + 1):
            if app.Presentations(i).FullName == pres.FullName:
                index = i
                break
        result = {
            "success": True,
            "name": pres.Name,
            "full_name": pres.FullName,
            "index": index,
            **autosave.autosave_field(pres),
        }
        state = coauthoring.status(pres, with_count=True)
        if state is not None:
            result[coauthoring.FIELD] = state
        return result

    def _ensure_presentation_impl(self) -> Any:
        """Internal: ensure presentation on COM thread."""
        app = self._get_app_impl()
        if app.Presentations.Count == 0:
            raise RuntimeError(
                "No presentation is open in PowerPoint. "
                "Use ppt_create_presentation or ppt_open_presentation first."
            )
        return app.ActivePresentation

    def _cleanup_com(self) -> None:
        """Release COM references."""
        if self._app is not None:
            try:
                # Don't quit PowerPoint - the user may be using it
                self._app = None
            except Exception:
                pass
        gc.collect()


def handle_com_error(e: pywintypes.com_error) -> dict:
    """Parse a COM error into a structured dict for error responses."""
    result = {
        "hresult": e.hresult,
        "message": str(e.strerror) if e.strerror else "Unknown COM error",
        "source": None,
        "description": None,
    }
    if e.excepinfo:
        result["source"] = e.excepinfo[1] if len(e.excepinfo) > 1 else None
        result["description"] = e.excepinfo[2] if len(e.excepinfo) > 2 else None
    return result


# Global singleton instance
ppt = PowerPointCOMWrapper()
