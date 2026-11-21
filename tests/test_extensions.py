"""Extensions for third-party add-ins: off unless WORD_EXTENSIONS names them."""

from types import SimpleNamespace

import pytest

from ms_word_mcp import extensions


def fake(name):
    registered = []
    module = SimpleNamespace(NAME=name, ADD_IN=f"{name} add-in", DESCRIPTION=f"{name} tools",
                             AREA=f"{name.title()} (add-in)", __name__=f"ms_word_mcp.extensions.{name}",
                             register=lambda mcp: registered.append(mcp))
    return module, registered


@pytest.mark.parametrize("value, chosen, unknown", [
    (None, [], []), ("", [], []), ("off", [], []), ("none", [], []),
    ("alpha", ["alpha"], []), ("Alpha, beta", ["alpha", "beta"], []),
    ("all", ["alpha", "beta"], []), ("alpha,gamma", ["alpha"], ["gamma"]),
])
def test_the_setting_names_the_extensions_to_load(value, chosen, unknown):
    assert extensions.wanted(value, ["beta", "alpha"]) == (chosen, unknown)


def test_none_is_loaded_unless_named(monkeypatch):
    alpha, calls = fake("alpha")
    monkeypatch.setattr(extensions, "available", lambda: {"alpha": alpha})
    monkeypatch.delenv(extensions.SETTING, raising=False)
    areas = {}
    state = extensions.load("MCP", areas)
    assert state["enabled"] == [] and calls == [] and areas == {}
    assert state["available"] == [{"name": "alpha", "add_in": "alpha add-in", "description": "alpha tools"}]


def test_a_named_one_registers_its_tools_and_area_and_an_unknown_name_is_reported(monkeypatch):
    alpha, calls = fake("alpha")
    monkeypatch.setattr(extensions, "available", lambda: {"alpha": alpha})
    monkeypatch.setenv(extensions.SETTING, "alpha, nosuch")
    areas = {}
    state = extensions.load("MCP", areas)
    assert state["enabled"] == ["alpha"] and calls == ["MCP"]
    assert areas == {"alpha": "Alpha (add-in)"} and state["unknown"] == ["nosuch"]
    assert extensions.state()["unknown"] == ["nosuch"]


def test_one_that_fails_to_register_leaves_the_rest(monkeypatch):
    alpha, _ = fake("alpha")
    beta, beta_calls = fake("beta")
    alpha.register = lambda mcp: (_ for _ in ()).throw(RuntimeError("boom"))
    monkeypatch.setattr(extensions, "available", lambda: {"alpha": alpha, "beta": beta})
    monkeypatch.setattr(extensions, "STATE", {"enabled": [], "available": [], "unknown": [], "broken": []})
    monkeypatch.setenv(extensions.SETTING, "all")
    state = extensions.load("MCP", {})
    assert state["enabled"] == ["beta"] and "alpha" in state["broken"] and beta_calls == ["MCP"]
