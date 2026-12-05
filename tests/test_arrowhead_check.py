"""An arrowhead drawn on, or against, the shape it points at.

A schedule's line ended just past its last dot, and its head sat 1 pt under
the dot: the two read as one blob (2026-12-05). Lines are skipped by the
overlap check, since they join things; their heads are now checked.
"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from ppt_com.constants import msoLine  # noqa: E402

LAYOUT = {"slide_width": 960.0, "slide_height": 540.0, "boxes": {}}


def _line(height, end=(3, 3), z=6, vflip=False):
    return {"name": "SchedLine", "type": msoLine, "connector": True, "z": z,
            "left": 228.0, "top": 216.0, "width": 0.0, "height": height,
            "rotation": 0.0, "visible": True, "fill": None, "text": None,
            "arrows": {"begin": None, "end": end, "weight": 2.25,
                       "hflip": False, "vflip": vflip}}


def _dot(z=24):
    return {"name": "SDot5", "type": 1, "connector": False, "z": z,
            "left": 222.0, "top": 434.0, "width": 12.0, "height": 12.0,
            "rotation": 0.0, "visible": True, "line_visible": False,
            "fill": {"visible": True, "type": 1, "color_hex": "#1A8FE8", "transparency": 0.0},
            "text": None}


def _check(shapes):
    from ppt_com.layout_check import _arrowheads

    return _arrowheads(3, shapes, LAYOUT)


def test_a_head_against_the_last_dot_is_reported_with_both_fixes():
    findings = _check([_line(240), _dot()])

    assert [f["shapes"] for f in findings] == [["SchedLine", "SDot5"]]
    assert findings[0]["type"] == "overlap" and findings[0]["arrowhead"] == "end"
    assert "height=249.2" in findings[0]["fix"] and "height=210" in findings[0]["fix"]


def test_a_head_clear_of_the_dot_is_fine():
    assert _check([_line(252), _dot()]) == []


def test_a_line_without_a_head_may_end_on_a_dot():
    assert _check([_line(240, end=None), _dot()]) == []


def test_a_flipped_line_has_its_head_at_the_top():
    # Flipped vertically, the end is the top: 216, far above the dot.
    assert _check([_line(240, vflip=True), _dot()]) == []


def test_an_arrow_drawn_on_a_card_behind_it_is_fine():
    card = {**_dot(z=1), "name": "Card", "left": 100.0, "top": 100.0,
            "width": 400.0, "height": 400.0}
    assert _check([_line(240), card]) == []
