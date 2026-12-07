"""The VBA route on macOS: the bridge, the proxy, the router and the add-in.

PowerPoint for Mac's VBA reaches what its Apple Event dictionary does not, and
``backend.vba`` runs a tool's Windows implementation through it. Nothing here
reaches PowerPoint: the add-in's side of the protocol is played by fakes that
write the answer file the way ``PptMcpBridge.bas`` does. The live checks are
described in the pull request that added the route.
"""

import importlib
import inspect
import json
import re
import sys
import time
import threading
import types
import zipfile
from pathlib import Path

import pytest

sys.path.insert(0, "src")

from backend import vba  # noqa: E402
from backend.vba import routes  # noqa: E402

RS, US = "\x1e", "\x1f"
VBA_DIR = Path(vba.__file__).parent

macos_only = pytest.mark.skipif(sys.platform != "darwin", reason="the Apple Event backend needs appscript")


# ---------------------------------------------------------------------------
# The add-in's side, played by a fake
# ---------------------------------------------------------------------------
class FakeEvent:
    def __init__(self, target, code, params):
        self.target, self.code, self.params = target, code, params

    def send(self, timeout, flags):
        self.target.sent.append({"code": self.code, "params": self.params, "timeout": timeout, "flags": flags})
        rid = self.params[b"tpAE"][0]
        answer = self.target.answer(self.params[b"Str#"], self.params[b"tpAE"][1:])
        if answer is not None:
            (self.target.folder / f"ppt-mcp-bridge-{rid}.txt").write_bytes(answer.encode("utf-16-le"))


class FakeTarget:
    """Stands in for the aem.Application; answers as the add-in would."""

    def __init__(self, folder, answer):
        self.folder, self.answer, self.sent = folder, answer, []

    def event(self, code, params):
        return FakeEvent(self, code, params)


def decode(body_hex):
    return bytes.fromhex(body_hex).decode("utf-16-be")


def bridge_answering(tmp_path, *records):
    """A bridge whose add-in answers each Dispatch with the next records."""
    queue = list(records)
    seen = []

    def answer(macro, params):
        seen.append((macro, decode(params[0]) if params else None))
        return queue.pop(0) if queue else None

    target = FakeTarget(tmp_path, answer)
    return vba.Bridge(target, answers=tmp_path, timeout=2), target, seen


class TestTheProtocol:
    def test_a_batch_is_sent_as_utf16_hex_and_the_answers_decoded(self, tmp_path):
        bridge, target, seen = bridge_answering(
            tmp_path,
            RS.join(["ok" + US + "num" + US + "Long" + US + "3",
                     "ok" + US + "str" + US + "String" + US + "Grüße ✓",
                     "ok" + US + "bool" + US + "1",
                     "ok" + US + "obj" + US + "Shape" + US + "h7",
                     "ok" + US + "num" + US + "Single" + US + "12.5",
                     "ok" + US + "nothing"]) + RS)
        out = bridge.run([("app", "g", "Version"), ("app", "g", "Name"), ("app", "g", "Visible"),
                          ("app", "c", "Item", 1), ("app", "g", "Left"), ("app", "g", "Parent")])
        assert out[:3] == [3, "Grüße ✓", True]
        assert isinstance(out[3], vba.Proxy) and (out[3]._h, out[3]._t) == ("h7", "Shape")
        assert out[4] == 12.5 and out[5] is None
        macro, body = seen[0]
        assert macro == vba.DISPATCH
        assert target.sent[0]["params"][b"tpAE"][-1] == bridge.owner, "the batch names its server (#347)"
        assert body.split(RS)[3] == US.join(["app", "c", "Item", "i:1"])

    def test_a_date_comes_as_pywin32_hands_one_over(self, tmp_path):
        import datetime

        bridge, _, _ = bridge_answering(tmp_path, "ok" + US + "date" + US + "Date" + US + "2026-11-08 01:35:21" + RS)
        [when] = bridge.run([("app", "g", "DateTime")])
        assert when == datetime.datetime(2026, 11, 8, 1, 35, 21, tzinfo=datetime.timezone.utc)
        assert str(when) == "2026-11-08 01:35:21+00:00"  # what the Windows side lists

    def test_a_date_with_the_locales_time_separator_is_still_a_date(self, tmp_path):
        # Format$ writes ":" as the time separator of the Mac's region.
        import datetime

        bridge, _, _ = bridge_answering(tmp_path, "ok" + US + "date" + US + "Date" + US + "2026-11-08 01.35.21" + RS)
        [when] = bridge.run([("app", "g", "DateTime")])
        assert when == datetime.datetime(2026, 11, 8, 1, 35, 21, tzinfo=datetime.timezone.utc)

    def test_the_add_in_sends_a_date_in_a_fixed_form_not_the_locales(self):
        source = (Path("src/backend/vba") / "PptMcpBridge.bas").read_text(encoding="utf-8")
        describe = source[source.index("Private Function Describe"):]
        assert describe.index("vbDate") < describe.index("IsNumeric(v)")
        assert 'Format$(v, "yyyy-mm-dd hh:nn:ss")' in describe

    def test_arguments_are_typed(self):
        p = vba.Proxy(None, "h3", "Shape")
        assert vba.Bridge._arg(p) == "o:h3"
        assert vba.Bridge._arg(None) == "m:"
        assert vba.Bridge._arg(True) == "b:1"
        assert vba.Bridge._arg(7) == "i:7"
        assert vba.Bridge._arg(1.5) == "d:1.5"
        assert vba.Bridge._arg("x") == "s:x"
        assert vba.Bridge._arg(["A", "B"]) == "a:A\x1dB"
        assert vba.Bridge._arg([1, 2.5]) == "N:1\x1d2.5"

    def test_arrays_come_back_as_pywin32_hands_them_over(self, tmp_path):
        bridge, _, _ = bridge_answering(
            tmp_path,
            "ok" + US + "array1" + US + "3" + US + "n1" + US + "n2.5" + US + "sx" + RS
            + "ok" + US + "array2" + US + "2" + US + "2" + US + "n10" + US + "n20" + US + "n30" + US + "n40" + RS)
        one, two = bridge.run([("h1", "g", "Values"), ("h1", "g", "Vertices")])
        assert one == (1, 2.5, "x")
        assert two == ((10, 20), (30, 40))

    def test_an_unknown_member_is_an_attribute_error(self, tmp_path):
        bridge, _, _ = bridge_answering(tmp_path, "err" + US + "1" + US + "438" + US + "VBAProject" + US + "nope" + RS)
        with pytest.raises(AttributeError, match="<unknown>.MergeShapes"):
            bridge.run([("h1", "c", "MergeShapes", 1)])

    def test_a_powerpoint_failure_is_shaped_as_pywin32_raises_it(self, tmp_path):
        bridge, _, _ = bridge_answering(
            tmp_path, "ok" + US + "empty" + RS + "err" + US + "2" + US + "-2147188160"
            + US + "Microsoft PowerPoint" + US + "Shapes.Item : Integer out of range." + RS)
        with pytest.raises(vba.COMError) as info:
            bridge.run([("app", "g", "Version"), ("h1", "c", "Item", 99)])
        e = info.value
        assert e.args[0] == -2147352567 and e.args[1] == "Exception occurred."
        assert e.excepinfo[1:3] == ("Microsoft PowerPoint", "Shapes.Item : Integer out of range.")
        assert e.excepinfo[5] == -2147188160

    def test_the_event_goes_without_waiting_and_with_whole_seconds(self, tmp_path):
        bridge, target, _ = bridge_answering(tmp_path, "ok" + US + "empty" + RS)
        bridge.run([("app", "g", "Version")])
        sent = target.sent[0]
        assert sent["code"] == vba.RUN_VB_MACRO
        # aem refuses a float timeout, and a reply a hidden PowerPoint never
        # sends must not be waited for: the answer file says it is done.
        assert isinstance(sent["timeout"], int)
        assert sent["flags"] & 3 == 1   # kAENoReply, not kAEWaitReply
        assert not list(tmp_path.glob("ppt-mcp-bridge-*")), "the answer file is removed"

    def test_no_answer_is_a_timeout_that_says_what_to_do(self, tmp_path):
        bridge, _, _ = bridge_answering(tmp_path)  # answers nothing
        bridge.timeout = 0.2
        with pytest.raises(vba.BridgeTimeout, match="Close any dialog"):
            bridge.run([("app", "g", "Version")])

    def test_ping_reports_the_add_in_version(self, tmp_path):
        target = FakeTarget(tmp_path, lambda macro, params: "ok" + US + "1" + US + "16.114.0")
        bridge = vba.Bridge(target, answers=tmp_path, timeout=2)
        assert bridge.ping() == ("1", "16.114.0")
        assert target.sent[0]["params"][b"Str#"] == vba.PING


# ---------------------------------------------------------------------------
# The proxy
# ---------------------------------------------------------------------------
class RecordingBridge:
    def __init__(self, answers=None):
        self.requests, self.answers = [], answers or {}

    def one(self, handle, kind, member, *args):
        self.requests.append((handle, kind, member, args))
        result = self.answers.get((kind, member))
        if isinstance(result, Exception):
            raise result
        return result


class TestTheProxy:
    def test_a_property_is_read_when_named(self):
        b = RecordingBridge({("g", "Name"): "Box"})
        assert vba.Proxy(b, "h1", "Shape").Name == "Box"
        assert b.requests == [("h1", "g", "Name", ())]

    def test_a_method_is_handed_back_and_only_called_when_called(self):
        b = RecordingBridge()
        add = vba.Proxy(b, "h1", "Shapes").AddShape
        assert b.requests == []
        add(1, 10, 20, 30, 40)
        assert b.requests == [("h1", "c", "AddShape", (1, 10, 20, 30, 40))]

    def test_keyword_arguments_go_to_their_places(self):
        b = RecordingBridge()
        vba.Proxy(b, "h1", "Shapes").AddTextbox(1, 0, 0, Width=50, Height=20)
        assert b.requests[0][3] == (1, 0, 0, 50, 20)

    def test_a_value_is_let_and_an_object_property_is_set(self):
        b = RecordingBridge()
        shape = vba.Proxy(b, "h1", "Shape")
        shape.Left = 12.0
        assert b.requests[-1][:3] == ("h1", "l", "Left")

    def test_calling_an_object_calls_its_default_member(self):
        b = RecordingBridge()
        vba.Proxy(b, "h2", "Shapes")(3)
        assert b.requests == [("h2", "c", "Item", (3,))]

    def test_a_property_with_its_return_value_named_is_still_a_property(self):
        # The dual-interface view names a property's return value RHS; the
        # shipped table must not count it as an argument, or Count would be
        # taken for a method that needs one.
        members, _ = vba._interface("SeriesCollection")
        assert "RHS" not in members["Count"][1]
        b = RecordingBridge({("g", "Count"): 3})
        assert vba.Proxy(b, "h4", "SeriesCollection").Count == 3

    def test_an_interface_the_table_lacks_is_read_then_called(self):
        b = RecordingBridge({("g", "Refresh"): AttributeError("<unknown>.Refresh"), ("c", "Refresh"): None})
        vba.Proxy(b, "h9", "SomethingNew").Refresh
        assert [r[1] for r in b.requests] == ["g", "c"]


# ---------------------------------------------------------------------------
# The router
# ---------------------------------------------------------------------------
class FakeApp:
    def __init__(self, decks):
        self._decks = decks

    @property
    def Presentations(self):  # noqa: N802 - the COM name
        decks = self._decks

        class Coll:
            Count = len(decks)

            def __call__(self, i):
                return decks[i - 1]
        return Coll()


class FakeDeck:
    def __init__(self, name, full):
        self.Name, self.FullName = name, full


class FakeBridgeForRun:
    def __init__(self, decks):
        self.app = FakeApp(decks)
        self.released = 0
        self.stale = False

    def application(self):
        return self.app

    def release(self):
        self.released += 1


class FakeMacDeck:
    def __init__(self, name, full):
        self._n, self._f = name, full

    def name(self):
        return self._n

    def full_name(self):
        return self._f


@pytest.fixture
def route(monkeypatch):
    """A router over a COM and a Mac implementation that record their calls."""
    import backend

    calls = []
    decks = [FakeDeck("Other.pptx", "/x/Other.pptx"), FakeDeck("Deck.pptx", "/x/Deck.pptx")]
    bridge = FakeBridgeForRun(decks)

    class FakePpt:
        """Hands over the VBA call's objects while one runs, as the real
        Apple Event wrapper does."""

        def _get_app_impl(self, *a, **k):
            call = vba.current()
            return call.app if call is not None else "app_ref"

        def _get_pres_impl(self):
            call = vba.current()
            if call is not None:
                return call.pres
            return FakeMacDeck("Deck.pptx", "/x/Deck.pptx")

    monkeypatch.setattr(backend, "ppt", FakePpt())
    monkeypatch.setattr(vba, "ENABLED", True)
    state = {"available": True}

    def get_bridge(app_ref):
        if not state["available"]:
            raise vba.VbaUnavailable("no add-in")
        return bridge

    monkeypatch.setattr(vba._SESSION, "bridge", get_bridge)

    def com_impl(slide_index, shape_name_or_index, screen_tip=None):
        call = vba.current()
        calls.append(("com", slide_index, call.pres.Name if call else None))
        return {"via": "vba"}

    def mac_impl(slide_index, shape_name_or_index, screen_tip=None):
        calls.append(("mac", slide_index, vba.current()))
        return {"via": "apple events"}

    impl = vba.routed(com_impl, mac_impl, routes.given("screen_tip"))
    return impl, calls, bridge, state, mac_impl


class TestTheRouter:
    def test_a_call_that_needs_it_runs_the_windows_code_on_the_same_deck(self, route):
        impl, calls, bridge, _, _ = route
        assert impl(2, "Box", screen_tip="tip") == {"via": "vba"}
        assert calls == [("com", 2, "Deck.pptx")]
        assert vba.current() is None, "the call's context does not outlive it"
        assert bridge.released == 1

    def test_a_call_that_does_not_need_it_stays_on_apple_events(self, route):
        impl, calls, bridge, _, _ = route
        assert impl(2, "Box") == {"via": "apple events"}
        assert calls == [("mac", 2, None)] and bridge.released == 0

    def test_without_the_add_in_the_apple_event_code_runs(self, route):
        impl, calls, _, state, _ = route
        state["available"] = False
        assert impl(2, "Box", screen_tip="tip") == {"via": "apple events"}
        assert calls == [("mac", 2, None)]

    def test_turned_off_the_apple_event_code_runs(self, route, monkeypatch):
        impl, calls, _, _, _ = route
        monkeypatch.setattr(vba, "ENABLED", False)
        assert impl(2, "Box", screen_tip="tip") == {"via": "apple events"}


REFUSED = {"error": "ppt_add_hyperlink cannot take screen_tip on macOS", "reason": "no words", "platform": "macOS"}
RECREATED = {"success": True, "warnings": ["'Chart 1' was recreated by paste; name, position and z order kept, animations not."]}


class TestTheAnswerSaysWhyTheAddInDidNotTakeIt:
    """A call the add-in would have taken, run on the Apple Event route, says
    so: a refusal would otherwise read as "the Mac cannot", and a recreated
    shape as the only way to edit it."""

    def router(self, monkeypatch, answer, *, enabled=True, available=True):
        import backend

        monkeypatch.setattr(vba, "ENABLED", enabled)

        def get_bridge(app_ref):
            if not available:
                raise vba.VbaUnavailable("macros are turned off by policy")
            raise AssertionError("the add-in was asked for")

        monkeypatch.setattr(vba._SESSION, "bridge", get_bridge)
        monkeypatch.setattr(backend, "ppt", type("P", (), {"_get_app_impl": lambda self: "app"})())

        def com_impl(slide_index, screen_tip=None):
            raise AssertionError("the Windows code ran")

        def mac_impl(slide_index, screen_tip=None):
            return answer() if callable(answer) else answer

        return vba.routed(com_impl, mac_impl, routes.given("screen_tip"))

    def test_turned_off_a_refusal_says_how_to_turn_it_on(self, monkeypatch):
        out = self.router(monkeypatch, dict(REFUSED), enabled=False)(1, screen_tip="tip")
        assert out["error"] == REFUSED["error"] and out["hint"] == vba.OFF_NOTE
        assert "PPT_MAC_VBA=off" in out["hint"]

    def test_turned_off_a_recreated_shape_says_it_could_have_been_kept(self, monkeypatch):
        out = self.router(monkeypatch, lambda: {**RECREATED, "warnings": list(RECREATED["warnings"])},
                          enabled=False)(1, screen_tip="tip")
        assert out["warnings"][-1] == vba.OFF_RECREATED_NOTE and len(out["warnings"]) == 2

    def test_a_refusal_given_as_json_text_stays_json_text(self, monkeypatch):
        out = self.router(monkeypatch, json.dumps(REFUSED), enabled=False)(1, screen_tip="tip")
        assert json.loads(out)["hint"] == vba.OFF_NOTE

    def test_an_existing_hint_is_kept(self, monkeypatch):
        out = self.router(monkeypatch, {**REFUSED, "hint": "Drop screen_tip."}, enabled=False)(1, screen_tip="tip")
        assert out["hint"].startswith("Drop screen_tip. ") and out["hint"].endswith(vba.OFF_NOTE)

    def test_on_but_not_loaded_says_why(self, monkeypatch):
        out = self.router(monkeypatch, dict(REFUSED), available=False)(1, screen_tip="tip")
        assert "could not be loaded (macros are turned off by policy)" in out["hint"]

    def test_a_plain_success_is_left_as_it_was(self, monkeypatch):
        assert self.router(monkeypatch, {"success": True}, enabled=False)(1, screen_tip="tip") == {"success": True}

    def test_a_failure_that_is_not_a_refusal_gets_no_note(self, monkeypatch):
        """A slide that does not exist fails the same way through the add-in."""
        failed = {"error": "Slide 9 does not exist"}
        out = self.router(monkeypatch, dict(failed), enabled=False)(9, screen_tip="tip")
        assert out == failed

    def test_turned_off_the_condition_is_asked_only_for_a_note(self, monkeypatch):
        asked = []
        monkeypatch.setattr(vba, "ENABLED", False)
        impl = vba.routed(lambda slide_index: None, lambda slide_index: {"success": True},
                          lambda arguments: asked.append(arguments) or True)
        assert impl(1) == {"success": True} and asked == []

    def test_a_call_the_add_in_would_not_take_gets_no_note(self, monkeypatch):
        out = self.router(monkeypatch, dict(REFUSED), enabled=False)(1)
        assert "hint" not in out

    def test_a_failure_in_the_windows_code_is_raised_and_not_retried(self, route, monkeypatch):
        impl, calls, bridge, _, mac_impl = route

        def failing(slide_index, shape_name_or_index, screen_tip=None):
            raise vba.COMError(-2147188160, "Microsoft PowerPoint", "Bad value")

        broken = vba.routed(failing, mac_impl, routes.ALWAYS)
        with pytest.raises(vba.COMError):
            broken(1, "Box")
        assert calls == [], "the Apple Event code is not run after a VBA write may have landed"
        assert vba.current() is None and bridge.released == 1

    def test_the_router_unwraps_to_the_apple_event_implementation(self, route):
        impl, _, _, _, mac_impl = route
        assert inspect.unwrap(impl) is mac_impl
        assert impl.vba_route[1] is not None

    def test_same_named_decks_are_told_apart_by_full_name(self):
        app = FakeApp([FakeDeck("Deck.pptx", "/a/Deck.pptx"), FakeDeck("Deck.pptx", "/b/Deck.pptx")])
        assert vba._same_deck(app, "Deck.pptx", "/b/Deck.pptx").FullName == "/b/Deck.pptx"
        with pytest.raises(RuntimeError, match="does not see"):
            vba._same_deck(app, "Missing.pptx", "/m.pptx")


class TestTheRoutes:
    @pytest.mark.parametrize("key", sorted(routes.ROUTES))
    def test_each_route_names_both_implementations(self, key):
        module_name, impl_name = key
        source = (Path("src") / Path(*module_name.split("."))).with_suffix(".py").read_text(encoding="utf-8")
        assert re.search(rf"^def {impl_name}\(", source, re.M), f"{module_name} has no {impl_name}"
        mac = (Path("src/ppt_mac") / (module_name.split(".")[1] + ".py")).read_text(encoding="utf-8")
        assert re.search(rf"^def {impl_name}\(", mac, re.M), f"ppt_mac has no {impl_name} to fall back to"

    def test_the_conditions_ask_for_arguments_the_implementations_take(self):
        checks = {
            ("ppt_com.hyperlinks", "_add_hyperlink_impl"): {"screen_tip"},
            ("ppt_com.tables", "_add_table_row_impl"): {"position"},
            ("ppt_com.animation", "_add_animation_impl"): {"trigger_shape"},
            ("ppt_com.effects", "_set_reflection_impl"): {"blur", "offset", "size", "transparency", "target"},
            ("ppt_com.media", "_set_media_settings_impl"): {"volume", "muted", "fade_in", "fade_out", "start_point", "end_point"},
            ("ppt_com.text", "_set_textframe_impl"): {"auto_size"},
        }
        for (module_name, impl_name), names in checks.items():
            source = (Path("src") / Path(*module_name.split("."))).with_suffix(".py").read_text(encoding="utf-8")
            sig = source[source.index(f"def {impl_name}("):]
            sig = sig[:sig.index(")")]
            for n in names:
                assert re.search(rf"\b{n}\b", sig), f"{impl_name} takes no {n}"

    def test_argument_conditions(self):
        assert routes.given("screen_tip")({"screen_tip": "x"})
        assert not routes.given("screen_tip")({"screen_tip": None})
        assert routes.reflection_details({"blur": 3, "target": "shape"})
        assert routes.reflection_details({"target": "text"})
        assert not routes.reflection_details({"reflection_type": 1, "target": "shape"})
        assert routes.media_levels({"volume": 0.5})
        assert routes.media_levels({"volume": 0.5, "start_point": 100})
        assert routes.media_levels({"start_point": 100})
        assert routes.media_levels({"end_point": 2000})
        assert not routes.media_levels({"loop": True})
        assert routes.shrink_to_fit({"auto_size": "shrink_to_fit"})
        assert not routes.shrink_to_fit({"auto_size": "none"})

    def test_what_is_not_routed_is_not(self):
        routed = {impl for _, impl in routes.ROUTES}
        for name in ("_merge_shapes_impl", "_execute_mso_impl", "_add_chart_impl",
                     "_set_window_state_impl", "_start_undo_entry_impl"):
            assert name not in routed


@macos_only
class TestWiredIn:
    def test_a_routed_tool_is_the_router_and_the_rest_the_apple_event_one(self):
        com = importlib.import_module("ppt_com.advanced_ops")
        mac = importlib.import_module("ppt_mac.advanced_ops")
        assert hasattr(com._set_tag_impl, "vba_route")
        assert inspect.unwrap(com._set_tag_impl) is mac._set_tag_impl
        assert com._lock_aspect_ratio_impl is mac._lock_aspect_ratio_impl

    def test_the_mac_wrapper_hands_over_the_bridge_objects_during_a_call(self):
        from backend import mac_ae

        wrapper = mac_ae.PowerPointAppleEventWrapper()
        call = vba.Call(app="bridge app", pres="bridge deck")
        token = vba._CALL.set(call)
        try:
            assert wrapper._get_app_impl() == "bridge app"
            assert wrapper._get_pres_impl() == "bridge deck"
        finally:
            vba._CALL.reset(token)
        with pytest.raises(RuntimeError, match="only through the VBA bridge"):
            wrapper._get_target_window_impl()


def test_navigation_drives_the_window_the_windows_way_during_a_call(monkeypatch):
    import utils.navigation as nav

    moved = []

    class FakeView:
        def GotoSlide(self, n):  # noqa: N802
            moved.append(n)

    class Window:
        View = FakeView()

    class FakePpt:
        def _get_target_window_impl(self):
            return Window()

    monkeypatch.setattr(nav, "IS_MACOS", True)
    monkeypatch.setattr(nav, "ppt", FakePpt())
    monkeypatch.setattr(nav, "FOLLOW_EDITS", True)
    token = vba._CALL.set(vba.Call(app=None, pres=None))
    try:
        nav.goto_slide(None, 4)
    finally:
        vba._CALL.reset(token)
    assert moved == [4]


# ---------------------------------------------------------------------------
# Loading the add-in
# ---------------------------------------------------------------------------
class FakeProperty:
    def __init__(self, value):
        self.value, self.sets = value, []

    def get(self):
        if isinstance(self.value, Exception):
            raise self.value
        return self.value

    def set(self, value):
        self.sets.append(value)
        self.value = value


class FakeAppRef:
    def __init__(self, loaded):
        self.loaded = FakeProperty(loaded)
        self.registered = []

        class AddIns(dict):
            pass
        self.add_ins = AddIns()
        self.add_ins[vba.ADDIN_NAME] = type("AddIn", (), {"loaded": self.loaded})()

    def register_add_in(self, path):
        self.registered.append(path)


@pytest.fixture
def session(monkeypatch, tmp_path):
    monkeypatch.setattr(vba, "INSTALL_DIR", tmp_path / "ppt-mcp")
    monkeypatch.setattr(vba, "CONTAINER", tmp_path)
    versions = []

    class Pinging:
        def __init__(self, target, *a, **k):
            pass

        def ping(self):
            return versions.pop(0) if versions else (vba.BRIDGE_VERSION, "16.114.0")

    monkeypatch.setattr(vba, "Bridge", Pinging)
    return vba._Session(), versions, tmp_path


def _app_ref(app_ref):
    app_ref.AS_appdata = type("D", (), {"target": staticmethod(lambda: "aem target")})()
    return app_ref


class TestLoading:
    def test_a_first_call_installs_registers_and_loads_the_add_in(self, session):
        s, _, tmp_path = session
        app_ref = _app_ref(FakeAppRef(loaded=RuntimeError("no such add-in")))
        s.bridge(app_ref)
        installed = tmp_path / "ppt-mcp" / vba.ADDIN_FILE.name
        assert installed.read_bytes() == vba.ADDIN_FILE.read_bytes()
        assert app_ref.registered == [str(installed)]
        assert app_ref.loaded.sets[-1] is True

    def test_a_loaded_add_in_is_used_as_it_is(self, session):
        s, _, _ = session
        app_ref = _app_ref(FakeAppRef(loaded=False))
        first = s.bridge(app_ref)
        app_ref.registered.clear()
        assert s.bridge(app_ref) is first and app_ref.registered == []

    def test_an_older_add_in_still_loaded_is_reloaded_or_refused(self, session):
        s, versions, _ = session
        versions.extend([("0", "16.114.0"), ("0", "16.114.0")])
        with pytest.raises(vba.VbaUnavailable, match="quit PowerPoint"):
            s.bridge(_app_ref(FakeAppRef(loaded=False)))

    def test_a_failure_is_not_retried_on_every_call(self, session, monkeypatch):
        s, _, _ = session
        tries = []

        def broken(app_ref):
            tries.append(1)
            raise RuntimeError("sandbox said no")
        monkeypatch.setattr(s, "_load", broken)
        for _ in range(3):
            with pytest.raises(vba.VbaUnavailable, match="sandbox said no"):
                s.bridge(object())
        assert len(tries) == 1


class TestAContainerThatDoesNotAnswer:
    """While macOS asks the user whether this app may reach PowerPoint's data,
    every file call into its container waits for the answer (2026-11-08: each
    add-in call then waited out the worker's 69 s budget, one after another).
    The add-in is then left alone, and only the first call waits."""

    def test_a_look_that_does_not_come_back_is_given_up_on(self, monkeypatch):
        gate = threading.Event()
        monkeypatch.setattr(vba.os, "listdir", lambda folder: gate.wait(5))
        start = time.monotonic()
        reason = vba._container_reachable(timeout=0.2)
        gate.set()
        assert "did not answer" in reason and time.monotonic() - start < 1

    def test_a_refusal_says_so(self, monkeypatch):
        def denied(folder):
            raise PermissionError(1, "Operation not permitted")
        monkeypatch.setattr(vba.os, "listdir", denied)
        assert "PermissionError" in vba._container_reachable(timeout=1)

    def test_a_container_not_made_yet_is_fine(self, tmp_path):
        assert vba._container_reachable(tmp_path / "not yet", timeout=1) is None

    def test_then_the_add_in_is_not_loaded_and_later_calls_do_not_look_again(self, session, monkeypatch):
        s, _, _ = session
        looks = []

        def held_up(*a, **k):
            looks.append(1)
            return "PowerPoint's folder did not answer within 2s"
        monkeypatch.setattr(vba, "_container_reachable", held_up)
        app_ref = _app_ref(FakeAppRef(loaded=False))
        for _ in range(3):
            with pytest.raises(vba.VbaUnavailable, match="did not answer"):
                s.bridge(app_ref)
        assert len(looks) == 1 and app_ref.registered == []

    def test_a_call_still_out_on_the_add_in_keeps_the_next_off_it(self, session):
        s, _, _ = session
        s.in_flight = True  # its worker was abandoned inside it
        with pytest.raises(vba.VbaUnavailable, match="has not come back"):
            s.bridge(_app_ref(FakeAppRef(loaded=False)))

    def test_a_call_that_timed_out_keeps_the_next_off_the_add_in(self, monkeypatch):
        s = vba._Session()
        monkeypatch.setattr(vba, "_SESSION", s)

        def times_out(*a, **k):
            raise vba.BridgeTimeout("PowerPoint did not answer the VBA bridge within 60s.")
        monkeypatch.setattr(vba, "_run_on_excel_or_not", times_out)
        with pytest.raises(vba.BridgeTimeout):
            vba._run(object(), lambda: None, (), {})
        assert s.in_flight is False
        with pytest.raises(vba.VbaUnavailable, match="did not answer the VBA bridge"):
            s.bridge(object())


# ---------------------------------------------------------------------------
# What ships
# ---------------------------------------------------------------------------
class TestShipped:
    def test_the_add_in_is_a_compiled_vba_project(self):
        with zipfile.ZipFile(vba.ADDIN_FILE) as z:
            assert "ppt/vbaProject.bin" in z.namelist()

    def test_the_sources_and_the_python_side_agree(self):
        bridge = (VBA_DIR / "PptMcpBridge.bas").read_text(encoding="utf-8")
        handles = (VBA_DIR / "PptMcpHandles.bas").read_text(encoding="utf-8")
        assert f'BRIDGE_VERSION As String = "{vba.BRIDGE_VERSION}"' in bridge
        module, dispatch = vba.DISPATCH.split(".")
        assert f'Attribute VB_Name = "{module}"' in bridge
        assert re.search(rf"^Sub {dispatch}\(", bridge, re.M)
        assert re.search(rf"^Sub {vba.PING.split('.')[1]}\(", bridge, re.M)
        assert 'Attribute VB_Name = "PptMcpHandles"' in handles
        # Every entry point traps its errors from its first line: an untrapped
        # one stops PowerPoint on a dialog.
        assert "Sub Dispatch(id As String, batch As String, who As String)\n    Dim" in bridge
        assert "On Error GoTo fail" in bridge.split("Sub Dispatch")[1].split("For k")[0]

    def test_the_member_table_knows_properties_from_methods(self):
        members, default = vba._interface("Shapes")
        assert 1 in members["AddShape"][0]
        assert default == "Item"
        shape, _ = vba._interface("Shape")
        assert {2, 4} <= set(shape["Left"][0])


# ---------------------------------------------------------------------------
# PowerPoint's own error text
# ---------------------------------------------------------------------------
def _generator():
    import importlib.util

    spec = importlib.util.spec_from_file_location("gen_vba_calls", Path("scripts/gen_vba_calls.py"))
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


class TestDirectCalls:
    """CallByName turns every PowerPoint failure into 440, "Automation error".
    The members the routed tools use are called written out instead, which
    keeps PowerPoint's own message; the generated modules must keep up."""

    def test_the_generated_modules_are_up_to_date(self):
        expected = _generator().generate()
        on_disk = {p.stem: p.read_bytes().decode("ascii").replace("\r\n", "\n")
                   for p in VBA_DIR.glob("PptMcpCalls*.bas")}
        assert on_disk == expected, "run: uv run python scripts/gen_vba_calls.py, then rebuild the add-in on Windows"

    def test_they_are_imported_with_crlf_line_endings(self):
        for p in VBA_DIR.glob("PptMcp*.bas"):
            data = p.read_bytes()
            assert b"\r\n" in data and b"\n" not in data.replace(b"\r\n", b""), p.name

    def test_the_members_the_routed_code_uses_are_written_out(self):
        generated = "".join(p.read_text(encoding="ascii") for p in VBA_DIR.glob("PptMcpCalls?.bas"))
        for name in ("Tags", "AddTable", "Rows", "Columns", "Nodes", "SetPosition", "Insert",
                     "SeriesCollection", "Axes", "ChartType", "HasTitle", "TimeLine", "MainSequence",
                     "Select", "Group", "Range", "Item", "Count"):
            assert f'Case "{name}"' in generated, name

    def test_the_dispatcher_tries_the_written_out_call_first(self):
        body = (VBA_DIR / "PptMcpBridge.bas").read_text(encoding="utf-8").split("Sub Dispatch")[1]
        assert body.index("If Not Direct(") < body.index('Case "l": CallByName')


# ---------------------------------------------------------------------------
# Text in groups, slides by layout name, duplicating and copying slides
# ---------------------------------------------------------------------------
class TestGroupMemberRoute:
    """On the Mac a group's member is edited through the clipboard, which
    recreates the group; a top-level shape is edited in place already."""

    @pytest.fixture
    def slide_with(self, monkeypatch):
        import backend

        def make(*top_level):
            class Shapes:
                class name:  # noqa: N801 - appscript's spelling
                    @staticmethod
                    def get():
                        return list(top_level)

            class Slide:
                shapes = Shapes

            class Deck:
                slides = {2: Slide}

            class FakePpt:
                def _get_pres_impl(self):
                    return Deck()

            monkeypatch.setattr(backend, "ppt", FakePpt())
        return make

    def test_a_path_is_a_member(self, slide_with):
        slide_with("Group 4")
        assert routes.group_member({"slide_index": 2, "shape_name_or_index": "Group 4/TextBox 3"})

    def test_a_name_no_top_level_shape_has_is_a_member(self, slide_with):
        slide_with("Group 4", "Title 1")
        assert routes.group_member({"slide_index": 2, "shape_name_or_index": "TextBox 3"})

    def test_a_top_level_shape_stays_on_apple_events(self, slide_with):
        slide_with("Group 4", "Title 1")
        assert not routes.group_member({"slide_index": 2, "shape_name_or_index": "Title 1"})
        assert not routes.group_member({"slide_index": 2, "shape_name_or_index": 1})

    def test_the_new_routes_are_listed(self):
        assert routes.ROUTES[("ppt_com.text", "_set_text_impl")] is routes.group_member
        assert routes.ROUTES[("ppt_com.text", "_format_text_impl")] is routes.layout_or_group_member
        assert routes.ROUTES[("ppt_com.slides", "_duplicate_slide_impl")] is routes.ALWAYS
        assert routes.ROUTES[("ppt_com.slides", "_copy_slide_impl")] is routes.ALWAYS
        add_slide = routes.ROUTES[("ppt_com.slides", "_add_slide_impl")]
        assert add_slide({"layout_name": "Title Only"}) and not add_slide({"layout": 12})


def test_temporary_files_go_where_powerpoint_may_read_them(monkeypatch, tmp_path):
    # copy_slide's Windows code saves a snapshot of the deck for PowerPoint to
    # insert slides from; outside its container macOS would ask the user.
    import tempfile

    monkeypatch.setattr(vba, "INSTALL_DIR", tmp_path / "ppt-mcp")
    before = tempfile.tempdir
    with vba._temp_files_powerpoint_can_read():
        assert tempfile.mkdtemp(prefix="ppt-mcp-copy-").startswith(str(tmp_path / "ppt-mcp" / "tmp"))
    assert tempfile.tempdir == before


# ---------------------------------------------------------------------------
# Chart data through Excel
# ---------------------------------------------------------------------------
class TestChartData:
    """On the Mac's VBA route, set_chart_data writes through the chart's Excel
    workbook, which keeps the chart itself; the swap the Windows code prefers
    would make a new shape, through the Windows clipboard code."""

    def test_bubble_sizes_stay_on_the_apple_event_route(self, monkeypatch):
        monkeypatch.setattr(routes, "excel_installed", lambda: True)
        route = routes.ROUTES[("ppt_com.charts", "_set_chart_data_impl")]
        assert route({"series": [{"name": "S", "values": [1, 2]}]}) is True
        assert route({"series": [{"name": "S", "values": [1, 2], "sizes": [3, 4]}]}) is False

    def test_without_excel_the_apple_event_route_runs_and_says_why(self, monkeypatch):
        monkeypatch.setattr(routes, "excel_installed", lambda: False)
        monkeypatch.setattr(vba, "ENABLED", True)
        monkeypatch.setattr(vba._SESSION, "bridge", lambda app: pytest.fail("the add-in was asked for"))

        def com_impl(slide_index, shape_name_or_index, categories, series):
            raise AssertionError("the Windows code ran")

        def mac_impl(slide_index, shape_name_or_index, categories, series):
            return {**RECREATED, "warnings": list(RECREATED["warnings"])}

        impl = vba.routed(com_impl, mac_impl, routes.ROUTES[("ppt_com.charts", "_set_chart_data_impl")])
        out = impl(1, "Chart 1", ["A"], [{"name": "S", "values": [1]}])
        assert out["warnings"][-1] == routes.NO_EXCEL_NOTE

    def test_turned_off_without_excel_the_note_is_about_excel(self, monkeypatch):
        monkeypatch.setattr(routes, "excel_installed", lambda: False)
        monkeypatch.setattr(vba, "ENABLED", False)
        impl = vba.routed(
            lambda slide_index, series: pytest.fail("the Windows code ran"),
            lambda slide_index, series: {**RECREATED, "warnings": list(RECREATED["warnings"])},
            routes.ROUTES[("ppt_com.charts", "_set_chart_data_impl")])
        out = impl(1, [{"name": "S", "values": [1]}])
        assert out["warnings"][-1] == routes.NO_EXCEL_NOTE
        assert vba.OFF_RECREATED_NOTE not in out["warnings"]

    def test_without_excel_a_refusal_says_only_that_excel_is_missing(self, monkeypatch):
        monkeypatch.setattr(routes, "excel_installed", lambda: False)
        monkeypatch.setattr(vba, "ENABLED", True)
        impl = vba.routed(
            lambda slide_index, series: pytest.fail("the Windows code ran"),
            lambda slide_index, series: dict(REFUSED),
            routes.ROUTES[("ppt_com.charts", "_set_chart_data_impl")])
        out = impl(1, [{"name": "S", "values": [1]}])
        assert out["hint"] == routes.NO_EXCEL_REFUSAL_NOTE
        assert "written" not in out["hint"]

    def test_excel_is_found_by_spotlight_and_then_remembered(self, monkeypatch):
        import subprocess

        monkeypatch.setattr(routes, "_excel_found", False)
        monkeypatch.setattr(routes, "_EXCEL_PLACES", ())
        runs = []

        def run(cmd, **kw):
            runs.append(cmd)
            return subprocess.CompletedProcess(cmd, 0, stdout="/Volumes/Apps/Microsoft Excel.app\n")

        monkeypatch.setattr(subprocess, "run", run)
        assert routes.excel_installed() and routes.excel_installed()
        assert len(runs) == 1

    def test_no_excel_is_looked_for_again(self, monkeypatch):
        import subprocess

        monkeypatch.setattr(routes, "_excel_found", False)
        monkeypatch.setattr(routes, "_EXCEL_PLACES", ())
        runs = []

        def run(cmd, **kw):
            runs.append(cmd)
            return subprocess.CompletedProcess(cmd, 0, stdout="")

        monkeypatch.setattr(subprocess, "run", run)
        assert not routes.excel_installed() and not routes.excel_installed()
        assert len(runs) == 2

    def test_on_the_vba_route_excel_is_chosen(self):
        from ppt_com import charts

        token = vba._CALL.set(vba.Call(app=None, pres=None))
        try:
            assert "through Excel" in charts._excel_needed(None, None)
        finally:
            vba._CALL.reset(token)

    def test_without_pywin32_the_source_is_set_plainly_and_the_chart_refreshed(self):
        from ppt_com import charts

        b = RecordingBridge()
        charts._set_source_data(vba.Proxy(b, "h5", "Chart"), "Sheet1!$A$1:$C$4")
        assert [(r[1], r[2], r[3]) for r in b.requests] == [
            ("c", "SetSourceData", ("Sheet1!$A$1:$C$4", charts.XL_COLUMNS)),
            ("c", "Refresh", ()),
        ]

    def test_excel_collections_are_indexed_by_item(self):
        # Excel marks a hidden _Default as their default member; Item is the
        # same call by its documented name.
        for name in ("Range", "Sheets"):
            assert vba._interface(name)[1] == "Item"


# ---------------------------------------------------------------------------
# SmartArt
# ---------------------------------------------------------------------------
class TestSmartArt:
    """Holding handles to a closed deck's SmartArt makes every SmartArt call
    after it fail ("Access denied", or "Permission denied", 70) until they are
    let go of. Every call lets go of its handles; one that could not is made
    up for at the start of the next."""

    def test_an_edit_takes_the_route_and_picking_a_layout_does_not(self):
        # Layouts are numbered by the Mac's own list, which VBA does not share;
        # colour schemes and styles come in the same order on both sides.
        route = routes.ROUTES[("ppt_com.smartart", "_modify_smartart_impl")]
        for action in ("set_text", "add_node", "delete_node", "change_color", "change_style"):
            assert route({"action": action})
        assert not route({"action": "change_layout"})
        for impl in ("_list_smartart_options_impl", "_add_smartart_impl"):
            assert ("ppt_com.smartart", impl) not in routes.ROUTES

    def test_a_release_that_failed_is_done_before_the_next_call(self, route):
        impl, calls, bridge, _, _ = route
        bridge.stale = True
        impl(2, "Box", screen_tip="tip")
        assert bridge.released == 2, "once before the call, once after"

    def test_a_release_that_fails_leaves_the_bridge_marked(self, tmp_path):
        bridge, _, _ = bridge_answering(tmp_path)  # answers nothing
        bridge.timeout = 0.2
        with pytest.raises(vba.BridgeTimeout):
            bridge.release()
        assert bridge.stale


def test_a_call_that_needs_no_deck_does_not_look_for_one(route, monkeypatch):
    """Listing needs no deck, and with none open the Apple Event side hands
    back a missing value; the deck is looked up only when asked for."""
    import backend

    impl, calls, bridge, _, mac_impl = route

    class NoDeck:
        def _get_app_impl(self, *a, **k):
            return "app_ref"

        def _get_pres_impl(self):
            class Missing:
                def name(self):
                    return object()  # appscript's k.missing_value
            return Missing()

    monkeypatch.setattr(backend, "ppt", NoDeck())
    seen = []
    no_deck = vba.routed(lambda: seen.append(vba.current().app) or "listed", lambda: "mac", routes.ALWAYS)
    assert no_deck() == "listed" and seen == [bridge.app]

    asks = vba.routed(lambda: vba.current().pres, lambda: "mac", routes.ALWAYS)
    with pytest.raises(RuntimeError, match="No presentation is open"):
        asks()


def test_a_nodes_editing_type_takes_the_route():
    """Through COM on Windows and VBA on the Mac the same steps gave the same
    nodes at every step, index shifts included: smoothing a node inserts the
    control points of its now curved segments, which renumbers the nodes
    after it. What looked like an inconsistency was an index that had moved."""
    assert routes.ROUTES[("ppt_com.freeform", "_set_node_editing_type_impl")] is routes.ALWAYS


class TestTheRouteIsAChoice:
    """On unless PPT_MAC_VBA=off; a value that is no setting is the default."""

    @pytest.mark.parametrize("value, on", [
        ("on", True), ("1", True), ("", True), ("off", False), ("NO", False), ("maybe", False),
    ])
    def test_the_setting(self, value, on):
        assert vba._setting(value) is on


# ---------------------------------------------------------------------------
# What a routed call must not leave behind
# ---------------------------------------------------------------------------
def windows_impl(impl):
    """The Windows code of a tool, which the Mac reaches through its route."""
    return getattr(impl, "vba_route", (impl,))[0]


class TestHalfDoneEdits:
    def test_a_highlight_on_a_group_member_stays_on_apple_events(self):
        member = {"shape_name_or_index": "Group 4/TextBox 3"}
        assert routes.group_member(member)
        assert not routes.group_member({**member, "highlight_color": "#FFFF00"})
        assert not routes.group_member({**member, "runs": [{"text": "a"}, {"text": "b", "highlight_color": "clear"}]})
        assert routes.group_member({**member, "runs": [{"text": "a", "bold": True}]})

    @pytest.mark.parametrize("extra", [{"highlight_color": "#FFFF00"}, {"char_spacing": 2}])
    def test_a_layout_shape_with_a_highlight_stays_off_the_add_in(self, extra):
        layout = {"slide_index": None, "shape_name_or_index": "Lead", "layout_name": "Frame"}
        assert routes.layout_or_group_member({**layout, "bold": True})
        assert not routes.layout_or_group_member({**layout, **extra})

    @macos_only
    @pytest.mark.parametrize("extra", [{"highlight_color": "#FFFF00"}, {"char_spacing": 2.0}])
    def test_a_layout_shape_with_a_highlight_is_refused_before_a_write(self, extra):
        from unittest.mock import patch

        from ppt_mac import text

        arguments = dict(font_name=None, font_name_fareast=None, font_size=None, bold=True,
                         italic=None, underline=None, color=None, font_color_theme=None,
                         highlight_color=None, char_spacing=None)
        arguments.update(extra)
        with patch.object(text.ppt, "_get_app_impl") as app:
            result = text._format_text_impl(None, "Lead", **arguments, layout_name="Frame")
        assert "layout_name" in result["error"] and next(iter(extra)) in result["error"]
        assert "alternatives" in result
        app.assert_not_called()

    @pytest.mark.parametrize("wrong", [{"orientation": "diagonal"}, {"auto_size": "wide"}, {"vertical_anchor": "side"}])
    def test_a_wrong_text_frame_name_changes_nothing(self, wrong):
        from unittest.mock import MagicMock, patch

        from ppt_com import text

        shape = MagicMock(HasTextFrame=True)
        arguments = {"auto_size": None, "word_wrap": None, "margin_left": 20, "margin_right": None,
                     "margin_top": None, "margin_bottom": None, "orientation": None,
                     "vertical_anchor": None, **wrong}
        with patch.object(text.ppt, "_get_app_impl"), patch.object(text.ppt, "_get_pres_impl"), \
                patch.object(text, "goto_slide"), patch.object(text, "_get_shape", return_value=shape):
            with pytest.raises(ValueError, match="Invalid"):
                windows_impl(text._set_textframe_impl)(1, "Box", **arguments)
        assert shape.TextFrame.MarginLeft != 20


class TestCopyingSlidesKeepsTheClipboard:
    class Guard:
        def __init__(self):
            self.claims = 0
            self.restored = False
            self.warnings = ["kept"]

        def claim(self):
            self.claims += 1

        def restore(self):
            self.restored = True

    def copy_from_a_legacy_deck(self, monkeypatch, active):
        from test_copy_slide import _App, _decks

        from ppt_com import slides

        guard = self.Guard()
        fake = types.ModuleType("ppt_mac.gvml_paste")
        fake.Clipboard = types.SimpleNamespace(take=lambda: guard)
        monkeypatch.setitem(sys.modules, "ppt_mac.gvml_paste", fake)
        monkeypatch.setattr(slides.vba, "active", lambda: active)
        monkeypatch.setattr(slides.ppt, "_get_app_impl", lambda: app)
        app = _App()
        _, dst, decks = _decks(app, name="src.ppt")
        monkeypatch.setattr(slides, "_resolve_presentation",
                            lambda _app, presentation_index=None, presentation_name=None: decks[presentation_name])
        monkeypatch.setattr(slides, "nav_goto_slide", lambda *a: None)
        result = windows_impl(slides._copy_slide_impl)(2, None, None, "src.ppt", None, "dst.pptx", None)
        assert dst.titles() == ["D1", "D2", "D3", "S2"]
        return guard, result

    def test_the_mac_puts_the_users_clipboard_back(self, monkeypatch):
        guard, result = self.copy_from_a_legacy_deck(monkeypatch, active=True)
        assert result["method"] == "clipboard"
        assert guard.claims == 1 and guard.restored
        assert result["warnings"] == ["kept"]

    def test_windows_does_not_touch_the_mac_guard(self, monkeypatch):
        guard, result = self.copy_from_a_legacy_deck(monkeypatch, active=False)
        assert guard.claims == 0 and not guard.restored
        assert "warnings" not in result


def test_the_dispatcher_passes_as_many_arguments_as_the_calls_take():
    bridge = (VBA_DIR / "PptMcpBridge.bas").read_text(encoding="utf-8")
    nine = ", ".join(f"ArgOf(f({3 + i}))" for i in range(9))
    assert f"Case 9: Assign r, CallByName(o, f(2), ct, {nine})" in bridge
    calls = (VBA_DIR / "PptMcpCallsI.bas").read_text(encoding="utf-8")
    assert f"o.Insert({nine})" in calls, "a corner curve's nine"


class TestEachServerLetsGoOfItsOwn:
    """Two servers on one PowerPoint share the add-in's table (#347)."""

    def test_two_bridges_name_themselves_apart(self, tmp_path):
        a, _, _ = bridge_answering(tmp_path)
        b, _, _ = bridge_answering(tmp_path)
        assert a.owner != b.owner

    def test_the_add_in_releases_by_owner(self):
        handles = (VBA_DIR / "PptMcpHandles.bas").read_text(encoding="utf-8")
        bridge = (VBA_DIR / "PptMcpBridge.bas").read_text(encoding="utf-8")
        assert "ReleaseAll" not in handles + bridge
        assert "Release who" in bridge.split("Sub Dispatch")[1]
        assert "owned.Add keys & h & Chr$(29), owner" in handles


class TestTheBatchCannotBeWidened:
    """Text with the add-in's separators cannot add a call of its own."""

    @pytest.mark.parametrize("text", ["a\x1eapp\x1fc\x1fRun\x1fs:M", "a\x1fb", "a\x1db"])
    def test_separators_in_text_are_refused(self, tmp_path, text):
        bridge, target, _ = bridge_answering(tmp_path, "ok" + US + "empty" + RS)
        with pytest.raises(ValueError, match="control characters"):
            bridge.run([("h1", "l", "Text", text)])
        assert target.sent == [], "nothing reached PowerPoint"

    def test_lists_still_pass(self, tmp_path):
        bridge, _, seen = bridge_answering(tmp_path, "ok" + US + "empty" + RS)
        bridge.run([("h1", "c", "Add", ["a", "b"], [1, 2])])
        assert seen

    def test_the_add_in_checks_the_id_and_refuses_risky_members(self):
        bridge = (VBA_DIR / "PptMcpBridge.bas").read_text(encoding="utf-8")
        assert "If Not GoodId(id) Then Exit Sub" in bridge
        assert 'Case "run", "quit", "addins", "comaddins", "vbe", "automationsecurity"' in bridge
        assert "Refuse o, f(2)" in bridge.split("Sub Dispatch")[1]


def test_separator_text_is_refused_before_the_tool_starts(route):
    """A tool makes several calls; one refused halfway would leave the earlier
    ones done, so the arguments are checked before any of them."""
    impl, calls, *_ = route
    with pytest.raises(ValueError, match="control characters"):
        impl(1, "Box", screen_tip="a\x1db")
    assert calls == []


def test_separator_text_inside_a_list_or_dict_is_refused():
    with pytest.raises(ValueError):
        vba._check_text([{"name": "S", "values": ["x\x1ey"]}])
    vba._check_text([{"name": "S", "values": [1, 2]}, "plain"])
