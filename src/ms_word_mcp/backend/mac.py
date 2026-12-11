"""Word on macOS, over Apple Events.

Not yet verified against a live Word for Mac. What is here follows what
ppt-mcp measured for PowerPoint for Mac, which shares Office's scripting
layer: the dictionary must be loaded from the sdef, references Word hands
back are not trusted (count, then address by index), and one call at a time.
Tools whose Mac half is not written yet refuse on macOS and say so; see
tools/_platform.py.
"""

from __future__ import annotations

import contextlib
import logging
import os
import subprocess

from .documents import OpenDocument, pick_document
from .worker import BALLOON_REVISIONS, MIXED_REVISIONS, Worker

logger = logging.getLogger(__name__)

#: View.MarkupMode, as in backend/com.py (Worker.deletions_inline).

BUNDLE_ID = "com.microsoft.Word"

# Apple Event errors worth one more try for a call that may run twice: a
# timeout (-1712), a connection that went away (-609), an app not running (-600).
RETRYABLE = frozenset({-1712, -609, -600})

# A walk over Word's documents never goes further than this, whatever Word answers.
MAX_DOCUMENTS = 200


def _decode_wide_integers() -> None:
    """Let appscript read the 8-byte integers Word for Mac sends as 32-bit ones.

    Measured on Word 16.114: the answers to `count each paragraph` and
    `compute statistics` are typed as 32-bit integers but carry 8 bytes, and
    appscript fails on them with "unpack requires a buffer of 4 bytes".

    Each codecs object copies its decoders into a table when it is made, and
    appscript makes some at import, so the table of every one that exists is
    patched as well as the class (measured: patching the class alone left
    `get list gallery` failing).
    """
    import gc
    import struct

    from aem import aemcodecs, kae

    original = aemcodecs.Codecs.unpacksint32
    if not getattr(original, "_word_wide", False):
        def unpacksint32(self, desc):
            if len(desc.data) == 8:
                return struct.unpack("q", desc.data)[0]
            return original(self, desc)

        unpacksint32._word_wide = True
        aemcodecs.Codecs.unpacksint32 = unpacksint32
    for obj in gc.get_objects():
        if isinstance(obj, aemcodecs.Codecs):
            decoders = getattr(obj, "decoders", None)
            if isinstance(decoders, dict) and kae.typeSInt32 in decoders:
                decoders[kae.typeSInt32] = obj.unpacksint32


def _ae_number(exc: BaseException) -> int | None:
    number = getattr(exc, "errornumber", None)
    if number is None:
        number = getattr(exc, "number", None)
    return number if isinstance(number, int) else None


class MacWord(Worker):
    """The worker, connected to Word for Mac over Apple Events."""

    call_budget = 69.0

    def __init__(self) -> None:
        super().__init__()
        from .bridge import Bridge

        self.vba = Bridge("mac")
        self._pids: tuple[int, ...] = ()

    def thread_teardown(self) -> None:
        self.vba.remove()

    def is_busy_error(self, exc: BaseException) -> bool:
        return _ae_number(exc) in RETRYABLE

    def _word_running(self) -> bool:
        try:
            found = subprocess.run(["pgrep", "-x", "Microsoft Word"], capture_output=True,
                                   text=True, timeout=5)
        except (OSError, subprocess.SubprocessError):
            self._pids = ()
            return False
        self._pids = tuple(int(p) for p in found.stdout.split() if p.isdigit())
        return found.returncode == 0

    def _still_running(self) -> bool:
        """Whether the Word this server connected to is still running.

        Asks the kernel whether its process is there (kill with signal 0
        sends nothing), which takes microseconds; pgrep, a new process each
        time, took about 19 ms, and a tool's bridge requests each asked it
        again: 20 times, 0.38 s of a 0.63 s word_set_style (measured
        2026-12-11). A Word quit since, or quit and started again, has
        another process or none, so the server connects again, as it does
        when pgrep finds none.
        """
        if not self._pids:
            # Not known yet (Word launched by this server a moment ago):
            # pgrep, as before.
            return self._word_running()
        for pid in self._pids:
            try:
                os.kill(pid, 0)
                return True
            except PermissionError:
                return True
            except OSError:
                continue
        return False

    def connect(self, allow_launch: bool = False):
        import appscript

        _decode_wide_integers()
        running = self._word_running()
        if not running and not allow_launch:
            raise ConnectionError(
                "Word is not running. Start it, or call word_create_document or "
                "word_open_document, which start it.")
        # terms="sdef": Office's applications answer the terminology request
        # with a few terms only; the full dictionary comes from the sdef.
        app = appscript.app(id=BUNDLE_ID, terms="sdef")
        if not running:
            app.launch()
            self.launched_by_us = True
            self._word_running()  # its process, for _still_running
        else:
            self.launched_by_us = False
        self.app = app
        return app

    def get_app(self, allow_launch: bool = False):
        if self.app is not None and self._still_running():
            return self.app
        self.app = None
        return self.connect(allow_launch)

    def open_documents(self) -> list[OpenDocument]:
        """The open documents, found by asking for each index in turn.

        Measured on Word 16.114: with no document open, asking for one answers
        missing value for its name; with some open, asking past the last one
        is error -1728. The walk stops at either (and at MAX_DOCUMENTS
        whatever happens). `full_name` is an HFS path ("Macintosh HD:Users:…"),
        so the POSIX one is used.
        """
        from appscript import k

        app = self.get_app()
        out = []
        for i in range(1, MAX_DOCUMENTS + 1):
            doc = app.documents[i]
            try:
                name = doc.name.get()
            except Exception:  # noqa: BLE001 - -1728 past the last document
                break
            if name == k.missing_value or not isinstance(name, str):
                break
            full = doc.posix_full_name.get()
            if not isinstance(full, str) or not full:
                full = name  # never saved
            out.append(OpenDocument(i, name, full))
        return out

    @contextlib.contextmanager
    def deletions_inline(self):
        """Worker.deletions_inline, through the VBA bridge: Word for Mac's
        scripting has no View.MarkupMode. Without the bridge, nothing is switched."""
        from . import bridge as _bridge

        view = None
        try:
            name = self._call_document_name() if _bridge.enabled() else None
            if name is not None:
                from ..tools import _vba

                remote = _vba.Remote(name, "Windows/Item(n1)/View")
                try:
                    mode = remote.MarkupMode
                except _bridge.Unavailable as exc:
                    if _bridge.NOT_FOUND not in str(exc):
                        raise
                    # a name the tools resolve (no extension, say), not the macros
                    name = pick_document(self.open_documents(), name).full_name
                    remote = _vba.Remote(name, "Windows/Item(n1)/View")
                    mode = remote.MarkupMode
                if mode == BALLOON_REVISIONS:
                    remote.MarkupMode = MIXED_REVISIONS
                    view = remote
        except Exception:  # noqa: BLE001 - no document, or no bridge: nothing to switch
            logger.debug("Could not check the view's markup", exc_info=True)
        self._local.switched = [view] if view is not None else []
        try:
            yield
        finally:
            self._local.switched = []
            if view is not None:
                self._balloons_back(view, name)

    def _balloons_back(self, view, name) -> None:
        """Balloons back on the view deletions_inline switched. The bridge knows
        a document by its name, so after a call that saved it under another
        (word_save_document_as), the view is found again by the name the call
        left as the target. Never raises: a document closed by the call has no
        view to put back."""
        from . import bridge as _bridge
        from ..tools import _vba

        try:
            view.MarkupMode = BALLOON_REVISIONS
            return
        except _bridge.Unavailable as exc:
            # The bridge says "cannot find this document by its name (No open
            # document is called ...)" as Unavailable (bridge.call).
            renamed = self.target_full_name
            if not (_bridge.NOT_FOUND in str(exc) and renamed and renamed != name):
                logger.debug("Could not put the balloons back", exc_info=True)
                return
        except Exception:  # noqa: BLE001 - Word quit during the call
            logger.debug("Could not put the balloons back", exc_info=True)
            return
        try:
            _vba.Remote(renamed, "Windows/Item(n1)/View").MarkupMode = BALLOON_REVISIONS
        except Exception:  # noqa: BLE001 - the document closed during the call
            logger.debug("Could not put the balloons back on %s", renamed, exc_info=True)

    def _call_document_name(self) -> str | None:
        """The name of the document the call works on, or None if none is open.

        The one the call names, or the target, is passed on as it is: the
        bridge's FindDocument knows a document by its name or full name, so
        Word's list of documents is asked for only when there is neither."""
        wanted = self.wanted_document or self.target_full_name
        if wanted:
            return wanted
        docs = self.open_documents()
        return docs[0].full_name if docs else None

    def document(self):
        app = self.get_app()
        docs = self.open_documents()
        wanted = self.wanted_document or self.target_full_name
        if wanted:
            return app.documents[pick_document(docs, wanted).index]
        if not docs:
            raise ValueError(
                "No document is open in Word. Open one with word_open_document or "
                "create one with word_create_document.")
        return app.documents[1]
