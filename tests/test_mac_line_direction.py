"""A line drawn left or up lands where its two ends say on the Mac.

PowerPoint for Mac flips such a line but leaves its box's corner at the begin
point, so (500, 100) to (100, 300) came out 400 pt to the right of where it
was asked for (16.114, 2026-12-05).
"""

import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

pytestmark = pytest.mark.skipif(
    sys.platform != "darwin", reason="the Apple Event backend needs appscript"
)


class _Value:
    def __init__(self, value, takes=True):
        self.value, self.takes = value, takes

    def __call__(self):
        return self.value

    def set(self, value):
        if self.takes:
            self.value = value


class _Line:
    """A line as PowerPoint for Mac leaves it: its box's corner at the begin point."""

    def __init__(self, begin_x, begin_y, takes=True):
        self.left_position = _Value(float(begin_x), takes)
        self.top = _Value(float(begin_y), takes)


@pytest.mark.parametrize("begin, end, corner", [
    ((500, 100), (100, 300), (100, 100)),
    ((100, 300), (500, 100), (100, 100)),
    ((500, 300), (100, 100), (100, 100)),
    ((100, 300), (100, 100), (100, 100)),
])
def test_the_box_goes_to_the_smaller_ends(begin, end, corner):
    from ppt_mac.shapes import _place_line_box

    line = _Line(*begin)
    assert _place_line_box(line, *begin, *end) is None
    assert (line.left_position(), line.top()) == corner


def test_a_box_that_will_not_move_is_reported():
    from ppt_mac.shapes import _place_line_box

    warning = _place_line_box(_Line(500, 100, takes=False), 500, 100, 100, 300)
    assert "ppt_update_shape" in warning and "(100, 100)" in warning
