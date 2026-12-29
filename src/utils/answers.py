"""How a tool's answer is written as JSON."""

import json
import re

_LONE_SURROGATE = re.compile("[\ud800-\udfff]")


def to_json(value) -> str:
    """`value` as the JSON text a tool answers.

    Text is written as it is: json.dumps escapes every character outside ASCII
    by default, so a Japanese file name reached the model as a row of \\uXXXX,
    unreadable and several times the tokens.

    Half of a surrogate pair, which PowerPoint hands over when a text range
    ends inside an emoji, stays escaped: it cannot be encoded as UTF-8, and
    the whole answer would fail to send.
    """
    text = json.dumps(value, ensure_ascii=False)
    return _LONE_SURROGATE.sub(lambda found: f"\\u{ord(found.group()):04x}", text)
