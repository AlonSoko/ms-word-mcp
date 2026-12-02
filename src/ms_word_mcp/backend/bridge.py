"""The VBA bridge: a few macros that run inside Word, for what is slow or
missing over COM and Apple Events.

Reading a paragraph over COM or Apple Events asks Word once a property, a few
milliseconds each: 200 paragraphs took 8 to 55 s (docs/PROBES.md). A macro
reads them inside Word in a fraction of a second. Word for Mac's AppleScript
also has no comment replies or done state, which VBA has.

The macros are in ``vba/ms-word-mcp-bridge.dotm``, built by Word for Windows
from ``vba/WordMcpBridge.bas`` (scripts/build_vba_bridge.py). The template is
made a global template of the Word the server talks to the first time a call
needs it, and taken out again when the server stops, so the user's Word is
left as it was; Word does not load it again by itself at its next start
(measured on both platforms).

- **Windows:** ``AddIns.Add`` loads the template from the package, and
  ``Application.Run("WordMcpRun", what, request)`` answers as its value.
- **Mac:** Word for Mac's scripting cannot add an add-in, and reads its
  Startup folder only as it starts. A template it opens makes a new document
  attached to it, whose macros can run; ``WordMcpInstall`` then makes the
  template global, and the new document is closed. The template is copied to
  Word's own folder in its container, which Word reaches without asking for
  access. ``run VB macro`` passes nothing and answers nothing, so the request
  and the answer go through files beside it.

Strings travel as their UTF-16 code units in decimal ("72,105" is "Hi"):
VBA's file I/O on the Mac does not keep Unicode. When the bridge cannot be
used (macros turned off by policy, ``WORD_VBA_BRIDGE=off``, a template that
will not load), `call` raises Unavailable once and the tools read as before.
"""

from __future__ import annotations

import logging
import os
import shutil
import threading
from contextlib import contextmanager

logger = logging.getLogger(__name__)

HERE = os.path.dirname(os.path.abspath(__file__))
NAME = "ms-word-mcp-bridge.dotm"
TEMPLATE = os.path.join(HERE, "vba", NAME)
VERSION = "10"  # BRIDGE_VERSION in WordMcpBridge.bas; a test keeps them together
SETTING = "WORD_VBA_BRIDGE"

#: Word for Mac's own folder, which it reaches without asking for access.
MAC_FOLDER = os.path.expanduser("~/Library/Containers/com.microsoft.Word/Data/Documents")
MAC_TEMPLATE = os.path.join(MAC_FOLDER, NAME)
MAC_REQUEST = os.path.join(MAC_FOLDER, "ms-word-mcp-bridge.request")
MAC_ANSWER = os.path.join(MAC_FOLDER, "ms-word-mcp-bridge.answer")
MAC_LOCK = os.path.join(MAC_FOLDER, "ms-word-mcp-bridge.lock")


def enabled() -> bool:
    value = os.getenv(SETTING, "").strip().lower()
    if value in ("", "default", "1", "true", "on", "yes"):
        return True
    if value in ("0", "false", "off", "no"):
        return False
    logger.warning("%s=%r is not a setting; use on or off. Using on.", SETTING, value)
    return True


def encode(text: str) -> str:
    units = (text or "").encode("utf-16-le")
    return ",".join(str(int.from_bytes(units[i:i + 2], "little")) for i in range(0, len(units), 2))


def decode(field: str) -> str:
    if not field:
        return ""
    return b"".join(int(x).to_bytes(2, "little") for x in field.split(",")).decode(
        "utf-16-le", "replace")


#: FindDocument's answer (WordMcpBridge.bas) when no open document has the name.
NOT_FOUND = "No open document is called "


class BridgeError(RuntimeError):
    """The macro ran and Word refused what it asked: Word's own message."""


class Unavailable(RuntimeError):
    """The bridge cannot be used with this Word; read the way it was read before."""


def host_app() -> str | None:
    """The app this server runs under, as macOS's privacy settings name it: the
    topmost .app among its parent processes ("Claude" for the Claude desktop app,
    whose Claude Code is a claude.app of its own inside it; "Terminal", "iTerm"...)."""
    import subprocess

    pid, found = os.getpid(), None
    for _ in range(16):
        try:
            out = subprocess.run(["ps", "-o", "ppid=,comm=", "-p", str(pid)], capture_output=True,
                                 text=True, timeout=5).stdout.strip()
        except (OSError, subprocess.SubprocessError):
            break
        if not out:
            break
        ppid, _, comm = out.partition(" ")
        if ".app/" in comm:
            found = os.path.basename(comm.split(".app/")[0])
        if not ppid.strip().isdigit() or int(ppid) <= 1:
            break
        pid = int(ppid)
    return found


def privacy_block(exc: BaseException) -> str | None:
    """A message that says what to do, when macOS's privacy protection kept this
    server out of Word's folder (EPERM, "Operation not permitted": since macOS 14
    an app needs the user's leave to write in another app's container, which Full
    Disk Access gives); None for any other error."""
    import errno

    while exc is not None:
        if isinstance(exc, PermissionError) and exc.errno == errno.EPERM and \
                str(getattr(exc, "filename", "") or "").startswith(MAC_FOLDER):
            app = host_app() or "the app this server runs under"
            return (f"macOS's privacy protection keeps {app} out of Word's folder ({MAC_FOLDER}), "
                    "where the bridge's template and its requests go (Operation not permitted). "
                    f"Give {app} Full Disk Access (System Settings > Privacy & Security > Full Disk "
                    f"Access), then quit {app} and open it again. Until then, what goes through the "
                    "bridge is done the way it is without it, or refused where Word for Mac's "
                    "scripting cannot do it.")
        exc = exc.__cause__ or exc.__context__
    return None


def parse(answer: str) -> list[str]:
    """The lines of an answer after its "ok"."""
    lines = (answer or "").replace("\r\n", "\n").rstrip("\n").split("\n")
    if lines[0] == "error":
        raise BridgeError(decode(lines[2]) if len(lines) > 2 else "Word refused the request.")
    if lines[0] != "ok":
        raise RuntimeError(f"The bridge's answer was not understood: {lines[:2]!r}")
    return lines[1:]


class Bridge:
    """The bridge in one Word. Worker thread only, as every call to Word."""

    def __init__(self, platform: str) -> None:
        self.platform = platform  # "windows" or "mac"
        self.app_id = None  # the Word it was tried in: a new Word is tried again
        self.ready = False
        self.why_not: str | None = None
        self.installed_in = None  # the Word we made it a global template of

    def state(self) -> str:
        """For word_get_app_info."""
        if not enabled():
            return f"off ({SETTING}=off)"
        if self.why_not:
            return f"off: {self.why_not}"
        return "on" if self.ready else "not loaded yet"

    def call(self, app, what: str, *fields: str) -> list[str]:
        """Ask the bridge; the answer's lines after "ok". Raises Unavailable
        when it cannot be used, BridgeError when Word refused the request."""
        if not enabled():
            raise Unavailable(f"{SETTING}=off")
        if self.app_id != id(app):
            self.app_id, self.ready, self.why_not = id(app), False, None
        if self.why_not:
            raise Unavailable(self.why_not)
        if not self.ready:
            self._ready(app)
            answer = self._run(app, what, list(fields))
        else:
            answer = self._run_or_reload(app, what, fields)
        try:
            return parse(answer)
        except BridgeError as exc:
            if str(exc).startswith(NOT_FOUND):
                # Looked for first, before anything is done: this one request
                # is done the way it was before the bridge. Since version 10
                # FindDocument also knows a document never saved and exported
                # to PDF by its window's caption, as backend/com.py names_of
                # does (its Name and FullName are empty on Windows); this stays
                # for any document the macros still cannot find.
                raise Unavailable(f"Word's macros cannot find this document by its name "
                                  f"({exc})") from None
            raise

    def _run_or_reload(self, app, what: str, fields) -> str:
        try:
            return self._run(app, what, list(fields))
        except Exception:  # noqa: BLE001 - not Word refusing the request: see below
            # Another server on the same Word may have taken the template out
            # as it stopped (the one that stops takes it out, to leave Word as
            # it was): then load it again, once, and ask again. Only then: a
            # request that failed with the template there may have done part
            # of its work, and is not sent twice.
            if self._present(app):
                raise
            logger.info("The VBA bridge was taken out; loading it again")
            self.ready = False
            self._ready(app)
            return self._run(app, what, list(fields))

    def _present(self, app) -> bool:
        try:
            return parse(self._run(app, "Ping", [])) == [VERSION]
        except Exception:  # noqa: BLE001 - not there
            return False

    def _ready(self, app) -> None:
        try:
            self._load(app)
            self.ready = True
        except Exception as exc:  # noqa: BLE001 - any failure: read as before
            self.why_not = privacy_block(exc) or str(exc) or type(exc).__name__
            logger.warning("The VBA bridge cannot be used; reading as before: %s", self.why_not)
            raise Unavailable(self.why_not) from exc

    # -- loading -------------------------------------------------------------------

    def _load(self, app) -> None:
        try:
            found = parse(self._run(app, "Ping", []))
        except Exception:  # noqa: BLE001 - not there yet
            found = None
        # Loaded already, by a server that stopped without taking it out: this
        # one takes it out when it stops. Another version is replaced.
        self.installed_in = app if found is not None else None
        if found == [VERSION]:
            return
        if found is not None:
            self._take_out(app)
        if self.platform == "mac":
            self._mac_install(app)
        else:
            app.AddIns.Add(FileName=TEMPLATE, Install=True)
        self.installed_in = app
        version = parse(self._run(app, "Ping", []))
        if version != [VERSION]:
            raise RuntimeError(f"Word answered version {version!r} of the bridge, not {VERSION}.")

    def _mac_install(self, app) -> None:
        if not os.path.isdir(MAC_FOLDER):
            raise RuntimeError(f"Word's folder {MAC_FOLDER} is not there.")
        # The whole install under the lock other servers take: two installing
        # at once could each save and put back Word's automation security, and
        # leave it lower than it was.
        with _mac_locked():
            try:
                if parse(_mac_send(app, "WordMcpCall", ["Ping"])) == [VERSION]:
                    return  # another server installed it meanwhile
            except Exception:  # noqa: BLE001 - not there: install it
                pass
            self._mac_install_locked(app)

    def _mac_install_locked(self, app) -> None:
        from appscript import k

        shutil.copyfile(TEMPLATE, MAC_TEMPLATE)
        before = _mac_documents(app)
        active = before[0] if before else None
        was = app.automation_security.get()
        # Ours, and opened to run its macro: macros on for this one file only.
        app.automation_security.set(k.msoAutomationSecurityLow)
        try:
            app.open(MAC_TEMPLATE)
        finally:
            app.automation_security.set(was)
        made = [d for d in _mac_documents(app) if d not in before]
        try:
            if not made:
                raise RuntimeError("Word opened the bridge's template but made no document from it.")
            parse(_mac_send(app, "WordMcpInstall", []))
        finally:
            for name in made:
                _mac_close(app, name)
            if active is not None:
                try:
                    app.documents[active].activate_object()
                except Exception:  # noqa: BLE001 - the user's document is there either way
                    pass

    def remove(self) -> None:
        """Take the template out of the Word it was added to. On the way out of
        the server: never raises."""
        app, self.installed_in, self.ready, self.app_id = self.installed_in, None, False, None
        if app is None:
            return
        try:
            self._take_out(app)
        except Exception:  # noqa: BLE001 - Word may have quit already
            logger.debug("Could not take the VBA bridge out of Word", exc_info=True)
        if self.platform == "mac":
            for path in (MAC_REQUEST, MAC_ANSWER):
                try:
                    os.remove(path)
                except OSError:
                    pass

    def _take_out(self, app) -> None:
        """Delete the template from Word's add-ins, which unloads it."""
        if self.platform == "mac":
            from appscript import k

            for i in range(int(app.count(each=k.add_in)), 0, -1):
                if app.add_ins[i].name.get() == NAME:
                    app.delete(app.add_ins[i])
        else:
            addins = app.AddIns
            for i in range(addins.Count, 0, -1):
                if addins.Item(i).Name.lower() == NAME:
                    addins.Item(i).Delete()

    # -- one request -----------------------------------------------------------------

    def _run(self, app, what: str, fields: list[str]) -> str:
        if self.platform == "mac":
            with _mac_locked():
                return _mac_send(app, "WordMcpCall", [what, *fields])
        return str(app.Run("WordMcpRun", what, "\n".join(fields)))


def _mac_documents(app) -> list[str]:
    from appscript import k

    return [app.documents[i].name.get() for i in range(1, int(app.count(each=k.document)) + 1)]


def _mac_close(app, name: str) -> None:
    from appscript import k

    try:
        app.documents[name].close(saving=k.no)
    except Exception:  # noqa: BLE001 - reported by the install that follows
        logger.warning("Could not close %s, made from the bridge's template", name)


_thread_lock = threading.Lock()


@contextmanager
def _mac_locked():
    """One request at a time, among threads and among servers (two conversations)."""
    import fcntl  # here: the module is imported on Windows too

    with _thread_lock, open(MAC_LOCK, "a") as handle:
        fcntl.flock(handle, fcntl.LOCK_EX)
        try:
            yield
        finally:
            fcntl.flock(handle, fcntl.LOCK_UN)


def _mac_send(app, macro: str, lines: list[str]) -> str:
    with open(MAC_REQUEST, "w", encoding="ascii") as f:
        f.write("\n".join(lines) + "\n")
    try:
        os.remove(MAC_ANSWER)
    except FileNotFoundError:
        pass
    try:
        app.run_VB_macro(macro_name=macro)
        try:
            with open(MAC_ANSWER, encoding="ascii", errors="replace") as f:
                return f.read()
        except FileNotFoundError:
            raise RuntimeError(f"Word ran {macro} but it wrote no answer.") from None
    finally:
        for path in (MAC_REQUEST, MAC_ANSWER):
            try:
                os.remove(path)
            except FileNotFoundError:
                pass
