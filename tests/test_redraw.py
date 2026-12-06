"""Tests for src/utils/redraw.py.

Pure Python tests — no COM or PowerPoint dependency required. win32gui is
patched so the tests exercise the context-manager logic deterministically on
any platform, including CI without pywin32.
"""

import sys

sys.path.insert(0, "src")

import pytest

import utils.redraw as redraw
from utils.redraw import FrozenRedraw


class _FakeWin32:
    """Records LockWindowUpdate calls; mimics the Win32 return convention."""

    def __init__(self, hwnd=12345, lock_succeeds=True, raise_on_unlock=False):
        self._hwnd = hwnd
        self._lock_succeeds = lock_succeeds
        self._raise_on_unlock = raise_on_unlock
        self.lock_calls = []

    def FindWindow(self, cls, title):
        return self._hwnd

    def LockWindowUpdate(self, hwnd):
        self.lock_calls.append(hwnd)
        # Win32: locking returns nonzero on success; unlocking (hwnd=0) is the
        # release call.
        if hwnd == 0:
            if self._raise_on_unlock:
                raise OSError("unlock failed")
            return 1
        return 1 if self._lock_succeeds else 0


def _install(monkeypatch, fake):
    """win32gui finds the window; user32 (through ctypes) locks it.

    pywin32 has no win32gui.LockWindowUpdate, so the window finder handed to
    the module carries none either.
    """
    finder = type("Win32Gui", (), {"FindWindow": staticmethod(fake.FindWindow)})()
    monkeypatch.setattr(redraw, "_WIN32_AVAILABLE", True)
    monkeypatch.setattr(redraw, "win32gui", finder, raising=False)
    monkeypatch.setattr(redraw, "_LOCK_WINDOW_UPDATE", fake.LockWindowUpdate)
    return fake


@pytest.fixture
def fake_win32(monkeypatch):
    return _install(monkeypatch, _FakeWin32())


def test_locks_and_unlocks_around_block(fake_win32):
    with FrozenRedraw():
        pass
    # First call locks the found window, last call (0) releases it.
    assert fake_win32.lock_calls == [12345, 0]


def test_the_lock_does_not_look_for_it_in_pywin32(fake_win32):
    assert not hasattr(redraw.win32gui, "LockWindowUpdate")
    with FrozenRedraw() as fr:
        assert fr._locked
    assert fake_win32.lock_calls == [12345, 0]


def test_unlocks_even_when_block_raises(fake_win32):
    with pytest.raises(ValueError):
        with FrozenRedraw():
            raise ValueError("boom")
    # The lock must always be released so the editor never stays frozen.
    assert fake_win32.lock_calls == [12345, 0]


def test_does_not_suppress_exceptions(fake_win32):
    with pytest.raises(KeyError):
        with FrozenRedraw():
            raise KeyError("propagate me")


def test_no_unlock_when_lock_fails(monkeypatch):
    fake = _FakeWin32(lock_succeeds=False)
    _install(monkeypatch, fake)
    with FrozenRedraw():
        pass
    # Lock attempt was made, but since it failed we must NOT call unlock(0)
    # (that would release some other window's lock).
    assert fake.lock_calls == [12345]


def test_unlock_failure_is_swallowed(monkeypatch):
    fake = _FakeWin32(raise_on_unlock=True)
    _install(monkeypatch, fake)
    # A failure releasing the lock must not propagate out of the context
    # manager (the user's operation already succeeded), and the unlock must
    # have been attempted.
    with FrozenRedraw() as fr:
        pass
    assert fake.lock_calls == [12345, 0]
    assert fr._locked is False


def test_noop_when_window_not_found(monkeypatch):
    fake = _FakeWin32(hwnd=0)
    _install(monkeypatch, fake)
    with FrozenRedraw():
        pass
    # hwnd 0 means "not found" -> never attempt to lock.
    assert fake.lock_calls == []


def test_noop_when_win32_unavailable(monkeypatch):
    monkeypatch.setattr(redraw, "_WIN32_AVAILABLE", False)
    # Must not raise even though win32gui may be absent.
    with FrozenRedraw() as fr:
        assert fr.hwnd == 0
