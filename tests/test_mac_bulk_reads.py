"""Properties read in one Apple Event (`properties`) and used without asking again."""
from types import SimpleNamespace

import pytest

from ms_word_mcp.tools import _props as P

appscript = pytest.importorskip("appscript")  # _mac_read compares with its keywords


class _Prop:
    """An Apple Event property: counts its gets."""

    def __init__(self, value, asked):
        self.value, self.asked = value, asked

    def get(self):
        self.asked.append(1)
        if isinstance(self.value, Exception):
            raise self.value
        return self.value


class _Key:
    def __init__(self, name):
        self.name = name


def _object(values, bulk=None):
    asked = []
    props = {name: _Prop(value, asked) for name, value in values.items()}
    if bulk is None:
        bulk = {_Key(n): v for n, v in values.items()}
    every = _Prop(bulk, asked)
    return SimpleNamespace(properties=every, **props), asked


FONT = {"bold": True, "italic": False, "font_size": 14.0, "ascii_name": "Arial"}
WANTED = [p for p in P.FONT_PROPS if p.mac in FONT]


def test_properties_come_by_name_in_one_event():
    obj, asked = _object(FONT)
    assert P.mac_properties(obj) == FONT
    assert len(asked) == 1


def test_properties_not_answered_give_nothing_to_go_on():
    obj, _ = _object(FONT, bulk=RuntimeError("-1708"))
    assert P.mac_properties(obj) == {}


def test_known_values_are_not_asked_again():
    obj, asked = _object(FONT)
    known = P.mac_properties(obj)
    asked.clear()
    assert P.mac_read(obj, WANTED, known) == P.mac_read(obj, WANTED)
    # The second read asked each property; the first asked none.
    assert len(asked) == len(WANTED)


def test_a_property_missing_from_the_known_ones_is_asked():
    obj, asked = _object(FONT)
    known = {"bold": True}
    asked.clear()
    got = P.mac_read(obj, WANTED, known)
    assert got["bold"] is True and got["size"] == 14.0
    assert len(asked) == len(WANTED) - 1


def test_line_spacing_comes_from_the_known_values():
    rule = SimpleNamespace(name="line_space_exactly")
    obj, asked = _object({"line_spacing_rule": rule, "line_spacing": 15.0})
    known = P.mac_properties(obj)
    asked.clear()
    assert P.mac_read_line_spacing(obj, known) == P.mac_read_line_spacing(obj)
    assert len(asked) == 2   # the second read only
