"""A font Word answers under its name in Word's own language (mismatches)."""
from ms_word_mcp.tools import _props as P
from ms_word_mcp.tools.equations import number_read

ASKED = {"east_asian_font": "BIZ UDPゴシック"}


def test_a_font_put_in_under_words_own_name_is_not_a_mismatch():
    got = {"east_asian_font": "BIZ UDPGothic"}  # English Word
    assert P.mismatches(ASKED, got, {}, {"east_asian_font": "+East Asian Body"}) == []


def test_a_font_left_as_it_was_is_still_said():
    # Word leaves an East Asian font without East Asian glyphs out without a word.
    asked = {"east_asian_font": "Segoe UI"}
    got = {"east_asian_font": "BIZ UDPGothic"}
    out = P.mismatches(asked, got, {}, {"east_asian_font": "BIZ UDPGothic"})
    assert out == ["east_asian_font reads back as 'BIZ UDPGothic', not 'Segoe UI'."]


def test_without_what_it_was_a_different_name_is_said_as_before():
    out = P.mismatches(ASKED, {"east_asian_font": "BIZ UDPGothic"}, {})
    assert out == ["east_asian_font reads back as 'BIZ UDPGothic', not 'BIZ UDPゴシック'."]


def test_only_font_names_are_read_before():
    spec = {"latin_font": "Segoe UI", "size": 11, "east_asian_font": "BIZ UDPゴシック"}
    assert {p.name for p in P.font_names_in(spec)} == {"latin_font", "east_asian_font"}
    assert P.font_names_in({"size": 11}) == ()


def test_other_properties_are_compared_as_before():
    before = {"east_asian_font": "MS Mincho"}
    assert P.mismatches({"size": 11}, {"size": 12}, {}, before) == [
        "size reads back as 12, not 11."]


def test_an_equation_number_reads_without_the_chapters_direction_mark():
    # STYLEREF answers "‎2" for the chapter (measured on both platforms).
    assert number_read(["‎2", "1"], ["."]) == "2.1"
    assert number_read(["‏3"], []) == "3"
