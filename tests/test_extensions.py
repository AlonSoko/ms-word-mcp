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
    assert state["enabled"] == ["beta"] and beta_calls == ["MCP"]
    assert [b["name"] for b in state["broken"]] == ["alpha"] and "boom" in state["broken"][0]["why"]


def test_one_without_what_it_requires_is_not_loaded_and_says_what_to_install(monkeypatch):
    alpha, calls = fake("alpha")
    alpha.REQUIRES = {"json": "always there", "no_such_module_xyz": "pip install ms-word-mcp[alpha]"}
    monkeypatch.setattr(extensions, "available", lambda: {"alpha": alpha})
    monkeypatch.setattr(extensions, "STATE", {"enabled": [], "available": [], "unknown": [], "broken": []})
    monkeypatch.setenv(extensions.SETTING, "alpha")
    state = extensions.load("MCP", {})
    assert state["enabled"] == [] and calls == []
    assert state["broken"] == [{"name": "alpha", "why": "it needs what is not installed: pip install ms-word-mcp[alpha]"}]


def test_a_dotted_requirement_whose_parent_is_missing_is_unmet_not_a_crash(monkeypatch):
    """Codex, on #49: find_spec("absent.child") raises instead of answering None."""
    alpha, calls = fake("alpha")
    alpha.REQUIRES = {"no_such_package_xyz.client": "pip install ms-word-mcp[alpha]"}
    monkeypatch.setattr(extensions, "available", lambda: {"alpha": alpha})
    monkeypatch.setattr(extensions, "STATE", {"enabled": [], "available": [], "unknown": [], "broken": []})
    monkeypatch.setenv(extensions.SETTING, "alpha")
    state = extensions.load("MCP", {})
    assert state["enabled"] == [] and calls == []
    assert state["broken"][0]["why"].endswith("pip install ms-word-mcp[alpha]")


def test_the_tools_of_one_that_fails_half_way_are_taken_out(monkeypatch):
    """Codex, on #49: a tool registered before the failure must not stay callable."""
    tools = {"word_core": "core tool"}
    mcp = SimpleNamespace(_tool_manager=SimpleNamespace(_tools=tools))

    def register(server):
        server._tool_manager._tools["word_alpha_one"] = "added"
        raise RuntimeError("the second tool failed")

    alpha, _ = fake("alpha")
    alpha.register = register
    monkeypatch.setattr(extensions, "available", lambda: {"alpha": alpha})
    monkeypatch.setattr(extensions, "STATE", {"enabled": [], "available": [], "unknown": [], "broken": []})
    monkeypatch.setenv(extensions.SETTING, "alpha")
    state = extensions.load(mcp, {})
    assert state["enabled"] == [] and tools == {"word_core": "core tool"}
