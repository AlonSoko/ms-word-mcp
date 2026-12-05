"""Word on Windows, over COM.

Everything here runs on the worker thread, which is the COM apartment Word's
objects belong to. The module imports on any platform so the tests can load
it; only connecting needs pywin32.
"""

from __future__ import annotations

import contextlib
import logging
import time

from .documents import OpenDocument, pick_document
from .worker import BALLOON_REVISIONS, MIXED_REVISIONS, Worker, WordBusy

logger = logging.getLogger(__name__)

#: View.MarkupMode: wdBalloonRevisions, and wdMixedRevisions (deletions inline,
#: comments and formatting in balloons). See Worker.deletions_inline.

try:  # pragma: no cover - Windows only
    import pythoncom
    import pywintypes
    import win32com.client

    ComError = pywintypes.com_error
except ImportError:  # the tests, and macOS
    pythoncom = None
    win32com = None

    class ComError(Exception):  # type: ignore[no-redef]
        """Stands in for pywintypes.com_error where pywin32 is missing."""

        def __init__(self, hresult=0, strerror="", excepinfo=None, argerror=None):
            super().__init__(hresult, strerror, excepinfo, argerror)
            self.hresult = hresult
            self.strerror = strerror
            self.excepinfo = excepinfo

# RPC_E_CALL_REJECTED and RPC_E_SERVERCALL_RETRYLATER: Word has a modal dialog
# or a menu open and refuses calls until it closes.
BUSY_HRESULTS = frozenset({-2147418111, -2147417846})

UNGROUPED_NOTE = (
    "This document is not Word's active one, so Word keeps each change of this "
    "call as its own undo step: one Undo does not take the whole call back.")


def describe_com_error(exc: BaseException) -> str:
    """The most useful sentence a com_error carries."""
    excepinfo = getattr(exc, "excepinfo", None)
    if excepinfo and len(excepinfo) > 2 and excepinfo[2]:
        return str(excepinfo[2]).strip()
    strerror = getattr(exc, "strerror", None)
    return str(strerror or exc)


def names_of(doc) -> tuple[str, str]:
    """A document's Name and FullName.

    Exporting a document never saved to a PDF leaves Word answering an empty
    Name and FullName for it until it is closed (measured, Word 365); its
    window keeps the caption, "Document1", which then stands in for both."""
    name, full_name = doc.Name, doc.FullName
    if not name and not full_name:
        try:
            caption = doc.Windows.Item(1).Caption if doc.Windows.Count else ""
        except Exception:  # noqa: BLE001 - no window: the empty name stays
            caption = ""
        name = full_name = caption
    return name, full_name


class ComWord(Worker):
    """The worker, connected to Word over COM."""

    def __init__(self) -> None:
        super().__init__()
        from .bridge import Bridge

        self.vba = Bridge("windows")

    def thread_setup(self) -> None:
        if pythoncom is not None:
            pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)

    def thread_teardown(self) -> None:
        self.vba.remove()
        if pythoncom is not None:
            pythoncom.CoUninitialize()

    def is_busy_error(self, exc: BaseException) -> bool:
        return isinstance(exc, ComError) and getattr(exc, "hresult", None) in BUSY_HRESULTS

    def wait_until_responsive(self, deadline: float) -> None:
        if self.app is None:
            return
        attempt = 0
        while True:
            try:
                _ = self.app.Name
                return
            except ComError as exc:
                if not self.is_busy_error(exc):
                    return  # stale or gone: connecting deals with it
            except AttributeError:
                return
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                raise WordBusy(self.busy_message())
            time.sleep(min(self.busy_backoff[min(attempt, len(self.busy_backoff) - 1)],
                           remaining))
            attempt += 1

    @contextlib.contextmanager
    def deletions_inline(self):
        """Worker.deletions_inline: each window of the call's document."""
        switched = []
        try:
            windows = self.document().Windows
            count = windows.Count
        except Exception:  # noqa: BLE001 - no document, or no Word: nothing to switch
            logger.debug("Could not check the view's markup", exc_info=True)
            count = 0
        for i in range(1, count + 1):
            # Each window on its own: one whose view cannot be asked does not
            # leave the others in balloons.
            try:
                view = windows.Item(i).View
                if view.MarkupMode == BALLOON_REVISIONS:
                    view.MarkupMode = MIXED_REVISIONS
                    switched.append(view)
            except Exception:  # noqa: BLE001 - a window closed, or a view without markup
                logger.debug("Could not check window %d's markup", i, exc_info=True)
        self._local.switched = switched
        try:
            yield
        finally:
            self._local.switched = []
            for view in switched:
                try:
                    view.MarkupMode = BALLOON_REVISIONS
                except Exception:  # noqa: BLE001 - the window closed during the call
                    logger.debug("Could not put the balloons back", exc_info=True)

    def run_call(self, job):
        # One undo step per writing call. Word gathers every change made
        # through COM between StartCustomRecord and EndCustomRecord into one
        # entry named after the tool, so a single Undo takes the call back.
        # A record the user's own macro already started is left alone.
        #
        # Measured on Word 16 (docs/PROBES.md): the record holds only while
        # the document written to is Word's active one. Writing to another
        # ends it at once, and each change becomes its own undo step. The
        # server does not switch the user's window to make it hold; the
        # result says how the call can be undone instead.
        record = None
        grouped = False
        if job.undo:
            try:
                self._local.document = job.document
                app = self.get_app()
                target = self.document()
                active = app.ActiveDocument
                grouped = target.FullName == active.FullName
                candidate = app.UndoRecord
                if grouped and not candidate.IsRecordingCustomRecord:
                    candidate.StartCustomRecord(job.undo[:64])
                    record = candidate
            except Exception:  # noqa: BLE001 - the call still runs, ungrouped
                logger.debug("Could not start an undo record", exc_info=True)
                grouped = False
        try:
            result = job.func(*job.args, **job.kwargs)
            if record is not None and not record.IsRecordingCustomRecord:
                grouped = False
        finally:
            if record is not None:
                try:
                    record.EndCustomRecord()
                except Exception:  # noqa: BLE001
                    logger.debug("Could not end the undo record", exc_info=True)
        if job.undo and not grouped and isinstance(result, dict) and "error" not in result:
            result = {**result, "undo": UNGROUPED_NOTE}
        return result

    # -- connecting -------------------------------------------------------

    def connect(self, allow_launch: bool = False):
        """Word's Application object, attaching to a running Word first."""
        if win32com is None:
            raise RuntimeError("pywin32 is not installed, so Word cannot be reached.")
        try:
            app = win32com.client.GetActiveObject("Word.Application")
            self.launched_by_us = False
        except ComError:
            if not allow_launch:
                raise ConnectionError(
                    "Word is not running. Start it, or call word_create_document or "
                    "word_open_document, which start it.") from None
            app = win32com.client.Dispatch("Word.Application")
            self.launched_by_us = True
            app.Visible = True
        self.app = app
        return app

    def get_app(self, allow_launch: bool = False):
        """The connected Application, reconnecting if the old one went away."""
        if self.app is not None:
            try:
                _ = self.app.Name
                return self.app
            except ComError as exc:
                if self.is_busy_error(exc):
                    raise
                self.app = None
            except AttributeError:
                self.app = None
        return self.connect(allow_launch)

    # -- documents --------------------------------------------------------

    def open_documents(self) -> list[OpenDocument]:
        app = self.get_app()
        docs = app.Documents
        return [OpenDocument(i, *names_of(docs.Item(i))) for i in range(1, docs.Count + 1)]

    def document(self):
        """The Document this call works on. Worker thread only.

        Never activates a window: reading or writing a document through its
        ranges leaves the user's own window, and the cursor in it, alone.
        """
        app = self.get_app()
        wanted = self.wanted_document
        if wanted:
            found = pick_document(self.open_documents(), wanted)
            return app.Documents.Item(found.index)
        if self.target_full_name:
            # An error when it has gone, as on the Mac: writing to whatever
            # happens to be active would change a document nobody chose.
            found = pick_document(self.open_documents(), self.target_full_name)
            return app.Documents.Item(found.index)
        if app.Documents.Count == 0:
            raise ValueError(
                "No document is open in Word. Open one with word_open_document or "
                "create one with word_create_document.")
        return app.ActiveDocument

    def window_of(self, doc):
        """The document's first window, or None if it has none."""
        try:
            windows = doc.Windows
            return windows.Item(1) if windows.Count else None
        except ComError:
            return None
