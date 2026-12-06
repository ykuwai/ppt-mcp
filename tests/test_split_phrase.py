"""A wrapped line that starts with a particle splits a phrase.

Round 5 (2026-12-05): 「店長は月に平均4回、スタッフ」 then 「に1人ずつ聞き直しています。」
passed the typography check, and the user noticed it.
"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from ppt_com.text import split_phrases  # noqa: E402


def test_a_particle_torn_from_its_word_is_reported():
    [found] = split_phrases(["店長は月に平均4回、スタッフ", "に1人ずつ聞き直しています。"])
    assert found["type"] == "split_phrase"
    assert (found["particle"], found["word"]) == ("に", "スタッフ")
    assert "「スタッフ」" in found["fix"] and "\\u000b" in found["fix"]


def test_the_word_is_the_run_of_its_own_kind():
    [found] = split_phrases(["シフトの希望を集める作業時間", "の4割を占めます。"])
    assert found["word"] == "作業時間"


def test_a_soft_return_in_the_wrong_place_is_reported_too():
    [found] = split_phrases(["スタッフが締切\n", "までに、スマホから"])
    assert (found["particle"], found["word"]) == ("まで", "締切")


def test_a_new_paragraph_is_left_alone():
    assert split_phrases(["スタッフ\r", "に1人ずつ"]) == []


def test_a_word_that_only_starts_like_a_particle_is_not_one():
    assert split_phrases(["スマホから1分で提出", "できるので、休憩中に済みます。"]) == []


def test_a_break_after_hiragana_or_punctuation_is_fine():
    assert split_phrases(["締め切りの前日に、", "未提出の人へ通知が届きます。"]) == []
    assert split_phrases(["紙の希望表は締め切りまでに", "そろいません。"]) == []


def test_a_soft_return_written_in_front_of_a_word_is_kept():
    # The fix above is a \v in front of the word; the input model stripped it
    # as whitespace, and the call answered success with the text unchanged.
    from ppt_com.text import FindReplaceTextInput, SetTextInput

    params = SetTextInput(slide_index=5, shape_name_or_index="SideText",
                          search_text="スタッフに", text="\vスタッフに")
    assert params.text == "\vスタッフに"
    assert FindReplaceTextInput(find_text="スタッフに", replace_text="\vスタッフに").replace_text \
        == "\vスタッフに"
