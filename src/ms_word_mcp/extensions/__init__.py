"""Extensions: support for third-party Word add-ins, each off unless named.

Word's own object model is the core of ms-word-mcp. What an add-in keeps in a
document in its own format, such as a reference manager's citations, is an
extension's: a folder of this package (``extensions/<name>/``), loaded only
when the ``WORD_EXTENSIONS`` setting names it. The folder holds everything of
the extension, its tests (``tests/``, which pytest runs with the core's) and
its live steps (``tests/live.py``, which scripts/live_check.py runs) too, so
two extensions never share a file (docs/EXTENSIONS.md).

An extension's ``__init__.py`` declares:

- ``NAME``: the name ``WORD_EXTENSIONS`` takes, lower case;
- ``ADD_IN``: the Word add-in it works with;
- ``DESCRIPTION``: what it adds, in a line;
- ``AREA``: the heading its tools come under in word_describe's catalog;
- ``register(mcp)``: adds its tools, as a tool module of ``tools`` does;

and may declare ``REQUIRES``: the modules it needs that ms-word-mcp does not,
each with how to install it (``{"py_mini_racer": "pip install ms-word-mcp[mendeley]"}``).
One that is turned on without them is not loaded, and says what to install.

``WORD_EXTENSIONS`` is a comma-separated list of names, or ``all``; left out,
empty, ``off`` or ``none``, no extension is loaded. A name that is no
extension is logged and reported by word_get_app_info, and the rest load.
"""

from __future__ import annotations

import importlib
import importlib.util
import logging
import os
import pkgutil

logger = logging.getLogger(__name__)

SETTING = "WORD_EXTENSIONS"
REQUIRED = ("NAME", "ADD_IN", "DESCRIPTION", "AREA", "register")

#: What load() found and did: for word_get_app_info.
STATE: dict = {"enabled": [], "available": [], "unknown": [], "broken": []}


def available() -> dict:
    """The extension modules of this package, by NAME. A module that does not
    declare all of REQUIRED, or fails to import, is left out and logged."""
    found = {}
    for info in pkgutil.iter_modules(__path__):
        if info.name.startswith("_"):
            continue
        try:
            module = importlib.import_module(f"{__name__}.{info.name}")
        except Exception as exc:  # noqa: BLE001 - one broken extension leaves the rest
            logger.warning("Extension %s could not be imported: %s", info.name, exc)
            _broken(info.name, f"it could not be imported: {exc}")
            continue
        missing = [n for n in REQUIRED if not hasattr(module, n)]
        if missing:
            logger.warning("Extension %s lacks %s; not loaded.", info.name, ", ".join(missing))
            _broken(info.name, f"it does not declare {', '.join(missing)}")
            continue
        found[module.NAME] = module
    return found


def _broken(name: str, why: str) -> None:
    STATE["broken"] = [b for b in STATE["broken"] if b["name"] != name] + [{"name": name, "why": why}]


def unmet(module) -> list[str]:
    """What an extension needs that is not installed: each as its fix."""
    return [how for mod, how in getattr(module, "REQUIRES", {}).items() if not _installed(mod)]


def _installed(mod: str) -> bool:
    """Whether `mod` can be imported. A dotted name whose parent package is
    missing makes find_spec raise rather than answer None (Codex, on #49)."""
    try:
        return importlib.util.find_spec(mod) is not None
    except (ImportError, ValueError):
        return False


def _registry(mcp) -> dict | None:
    """The server's tools by name (the SDK's ToolManager._tools, in mcp 1.x and
    2.x alike), or None for a stand-in without one."""
    return getattr(getattr(mcp, "_tool_manager", None), "_tools", None)


def wanted(value: str | None, names: list[str]) -> tuple[list[str], list[str]]:
    """(the extensions to load, the names given that are none)."""
    value = (value or "").strip().lower()
    if value in ("", "off", "none", "false", "0"):
        return [], []
    given = [v.strip() for v in value.split(",") if v.strip()]
    if "all" in given:
        return sorted(names), [g for g in given if g != "all" and g not in names]
    return [g for g in given if g in names], [g for g in given if g not in names]


def load(mcp, areas: dict) -> dict:
    """Register the extensions WORD_EXTENSIONS names; their areas go into
    `areas`, keyed by module name as word_describe's catalog keys them."""
    modules = available()
    chosen, unknown = wanted(os.getenv(SETTING), list(modules))
    for name in unknown:
        logger.warning("%s names '%s', which is no extension. There are: %s.", SETTING, name,
                       ", ".join(sorted(modules)) or "none")
    enabled = []
    for name in chosen:
        module = modules[name]
        needs = unmet(module)
        if needs:
            why = "it needs what is not installed: " + "; ".join(needs)
            logger.warning("Extension %s is not loaded: %s.", name, why)
            _broken(name, why)
            continue
        tools = _registry(mcp)
        before = dict(tools) if tools is not None else None
        try:
            module.register(mcp)
        except Exception as exc:  # noqa: BLE001 - the server starts without it
            if before is not None:
                # The tools it added before failing go too: a broken extension is
                # neither in the catalog nor callable (Codex, on #49).
                tools.clear()
                tools.update(before)
            logger.warning("Extension %s could not register its tools: %s", name, exc)
            _broken(name, f"it could not register its tools: {exc}")
            continue
        areas[module.__name__.rsplit(".", 1)[-1]] = module.AREA
        enabled.append(name)
    STATE.update(enabled=enabled, unknown=unknown,
                 available=[{"name": m.NAME, "add_in": m.ADD_IN, "description": m.DESCRIPTION}
                            for m in sorted(modules.values(), key=lambda m: m.NAME)])
    return STATE


def state() -> dict:
    """For word_get_app_info: what is on, what could be, what was not understood."""
    out = {"enabled": list(STATE["enabled"]), "available": list(STATE["available"]),
           "setting": f"{SETTING}={os.getenv(SETTING, '') or '(not set: none loaded)'}"}
    if STATE["unknown"]:
        out["unknown"] = list(STATE["unknown"])
    if STATE["broken"]:
        out["broken"] = list(STATE["broken"])
    return out
