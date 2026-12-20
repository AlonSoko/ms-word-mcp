"""Word for Mac opens a file the way Finder does, so its sandbox asks nothing.

Opened over Apple Events, every file Word had not been let into stopped the
call on a prompt to grant access (measured 2026-12-11: 10.7 s while it waited;
60 s and a failed call when nobody saw it). Handed over through Launch Services
(`open -b`), the same kind of file in a folder Word had never seen opened with
no prompt, and was read, edited and saved. Launch Services has no read-only
switch, so the server keeps a file opened with read_only from being saved over.
"""

from __future__ import annotations

import subprocess

import pytest

from ms_word_mcp import backend
from ms_word_mcp.backend.documents import OpenDocument
from ms_word_mcp.tools import mac


class _Value:
    def __init__(self, get):
        self._get = get

    def get(self):
        return self._get()


class FakeDoc:
    def __init__(self, full_name):
        self.full = full_name
        self.saves = []
        self.closed = None

    name = property(lambda self: _Value(lambda: self.full.rsplit("/", 1)[-1]))
    posix_full_name = property(lambda self: _Value(lambda: self.full))
    path = property(lambda self: _Value(lambda: self.full.rsplit("/", 1)[0]))
    saved = property(lambda self: _Value(lambda: True))
    read_only = property(lambda self: _Value(lambda: False))

    def count(self, each):
        return 3

    def save(self):
        self.saves.append(self.full)

    def save_as(self, file_name, file_format):
        with open(file_name, "wb") as f:
            f.write(b"copy")
        self.saves.append(file_name)

    def close(self, saving):
        self.closed = saving


class FakeSetting:
    def __init__(self):
        self.value = "low"

    def get(self):
        return self.value

    def set(self, value):
        self.value = value


class FakeApp:
    def __init__(self, word):
        self.word = word
        self.automation_security = FakeSetting()

    @property
    def documents(self):
        return {d.index: self.word.docs[d.full_name] for d in self.word.open_documents()}

    def open(self, **kw):  # the Apple Event way: must not be used any more
        raise AssertionError("opened over Apple Events, which prompts for access")


class FakeWord:
    def __init__(self):
        self.docs: dict[str, FakeDoc] = {}
        self.target_full_name = None
        self.kept_read_only: set[str] = set()
        self.app = FakeApp(self)
        self._doc = None

    def get_app(self, allow_launch=False):
        return self.app

    def open_documents(self):
        return [OpenDocument(i, p.rsplit("/", 1)[-1], p) for i, p in enumerate(self.docs, 1)]

    def document(self):
        return self._doc


K = type("K", (), {"msoAutomationSecurityForceDisable": "force_disable", "paragraph": "p",
                   "yes": "yes", "no": "no", "format_document": "docx"})


@pytest.fixture
def word(monkeypatch, tmp_path):
    fake = FakeWord()
    handed = []

    def run(argv, **kw):
        handed.append(argv)
        path = argv[-1]
        fake.docs[path] = FakeDoc(path)  # Word opens it, as Launch Services does
        return subprocess.CompletedProcess(argv, 0, "", "")

    monkeypatch.setattr(backend, "word", fake)
    monkeypatch.setattr(mac, "_k", lambda: K)
    monkeypatch.setattr(mac.subprocess, "run", run)
    fake.handed = handed
    return fake


def _file(tmp_path, name="report.docx"):
    path = tmp_path / name
    path.write_bytes(b"x")
    return str(path)


def test_a_file_is_handed_to_word_as_finder_does(word, tmp_path):
    path = _file(tmp_path)
    result = mac.open_document(path, read_only=False, visible=True)
    assert word.handed == [["open", "-g", "-b", "com.microsoft.Word", path]]
    assert result["success"] and result["full_name"] == path and not result["read_only"]
    assert word.target_full_name == path
    assert word.app.automation_security.value == "low"  # macros setting came back


def test_a_file_word_opens_later_is_waited_for(word, tmp_path, monkeypatch):
    path = _file(tmp_path)
    late = []

    def run(argv, **kw):
        late.append(argv[-1])
        return subprocess.CompletedProcess(argv, 0, "", "")

    def sleep(seconds):
        if late:  # Word has it open on the next look
            word.docs[late.pop()] = FakeDoc(path)

    monkeypatch.setattr(mac.subprocess, "run", run)
    monkeypatch.setattr(mac.time, "sleep", sleep)
    assert mac.open_document(path, read_only=False, visible=True)["full_name"] == path


def test_a_file_word_never_opens_is_an_error_that_says_why(word, tmp_path, monkeypatch):
    monkeypatch.setattr(mac.subprocess, "run",
                        lambda argv, **kw: subprocess.CompletedProcess(argv, 0, "", ""))
    monkeypatch.setattr(mac, "OPEN_WAIT", 0.0)
    monkeypatch.setattr(mac.time, "sleep", lambda s: None)
    with pytest.raises(RuntimeError, match="not among the open documents.*dialog"):
        mac.open_document(_file(tmp_path), read_only=False, visible=True)
    assert word.target_full_name is None


def test_a_refusal_from_macos_is_said(word, tmp_path, monkeypatch):
    monkeypatch.setattr(mac.subprocess, "run", lambda argv, **kw: subprocess.CompletedProcess(
        argv, 1, "", "LSOpenURLsWithRole() failed"))
    with pytest.raises(RuntimeError, match="could not hand .* to Word: LSOpenURLs"):
        mac.open_document(_file(tmp_path), read_only=False, visible=True)


def test_read_only_is_kept_by_the_server(word, tmp_path):
    path = _file(tmp_path)
    result = mac.open_document(path, read_only=True, visible=True)
    assert result["read_only"] is True
    doc = word._doc = word.docs[path]
    with pytest.raises(ValueError, match="opened with read_only.*Nothing was saved"):
        mac.save_document()
    with pytest.raises(ValueError, match="opened with read_only"):
        mac.close_document(True)
    assert doc.saves == [] and doc.closed is None


def test_closing_without_saving_forgets_read_only(word, tmp_path):
    path = _file(tmp_path)
    mac.open_document(path, read_only=True, visible=True)
    word._doc = word.docs[path]
    mac.close_document(False)
    assert word.docs[path].closed == "no" and word.kept_read_only == set()


def test_a_file_opened_to_write_saves(word, tmp_path):
    path = _file(tmp_path)
    mac.open_document(path, read_only=False, visible=True)
    doc = word._doc = word.docs[path]
    assert mac.save_document()["success"]
    assert doc.saves == [path]


def test_an_open_file_is_not_handed_over_again(word, tmp_path):
    path = _file(tmp_path)
    word.docs[path] = FakeDoc(path)
    assert mac.open_document(path, read_only=False, visible=True)["already_open"]
    assert word.handed == []


def test_save_as_onto_a_read_only_file_is_refused_and_a_copy_saves(word, tmp_path):
    path = _file(tmp_path)
    mac.open_document(path, read_only=True, visible=True)
    doc = word._doc = word.docs[path]
    with pytest.raises(ValueError, match="opened with read_only, so saving it as itself"):
        mac.save_document_as(path, overwrite=True)
    assert doc.saves == [] and open(path, "rb").read() == b"x"
    copy = str(tmp_path / "copy.docx")
    assert mac.save_document_as(copy, overwrite=False)["success"]
    assert doc.saves == [copy]
    # The document is the copy now, which read_only did not ask about.
    assert word.kept_read_only == set()


def test_a_file_closed_in_word_and_opened_again_to_write_saves(word, tmp_path):
    """Closed by the user in Word after an open with read_only, which the server
    does not see: opened again without read_only, it saves."""
    path = _file(tmp_path)
    mac.open_document(path, read_only=True, visible=True)
    del word.docs[path]  # the user closed it in Word
    mac.open_document(path, read_only=False, visible=True)
    doc = word._doc = word.docs[path]
    assert mac.save_document()["success"] and doc.saves == [path]


@pytest.mark.parametrize("where", ["container", "template"])
def test_word_s_own_files_and_templates_open_over_apple_events(word, tmp_path, monkeypatch,
                                                               where):
    """A file in Word's own folder prompted for access when handed over by Launch
    Services, and a template handed over makes a new document from it."""
    if where == "container":
        monkeypatch.setattr(mac, "WORD_REACHES", (str(tmp_path),))
        path = _file(tmp_path)
    else:
        path = _file(tmp_path, "letter.dotx")
    opened = []

    def ae_open(**kw):
        opened.append(kw)
        word.docs[kw["file_name"]] = FakeDoc(kw["file_name"])

    monkeypatch.setattr(word.app, "open", ae_open)
    result = mac.open_document(path, read_only=True, visible=True)
    assert word.handed == [] and opened == [
        {"file_name": path, "read_only": True, "add_to_recent_files": False}]
    assert result["full_name"] == path and word.kept_read_only == set()


def test_save_as_onto_a_read_only_file_by_another_path_to_it_is_refused(word, tmp_path):
    path = _file(tmp_path)
    mac.open_document(path, read_only=True, visible=True)
    word._doc = word.docs[path]
    link = tmp_path / "link"
    try:
        link.symlink_to(tmp_path)
    except OSError as exc:
        # Windows without Developer Mode or admin rights: ERROR_PRIVILEGE_NOT_HELD.
        # Any other failure is a real fault and fails the test.
        if getattr(exc, "winerror", None) != 1314:
            raise
        pytest.skip(f"this account may not make symlinks: {exc}")
    with pytest.raises(ValueError, match="opened with read_only"):
        mac.save_document_as(str(link / "report.docx"), overwrite=True)


def test_read_only_holds_when_the_open_ends_after_the_call_gave_up(word, tmp_path, monkeypatch):
    """Word showed a dialog past OPEN_WAIT; answered, the file opens writable and
    the call is made again with read_only, as the error says."""
    path = _file(tmp_path)
    monkeypatch.setattr(mac.subprocess, "run",
                        lambda argv, **kw: subprocess.CompletedProcess(argv, 0, "", ""))
    monkeypatch.setattr(mac, "OPEN_WAIT", 0.0)
    monkeypatch.setattr(mac.time, "sleep", lambda s: None)
    with pytest.raises(RuntimeError, match="not among the open documents"):
        mac.open_document(path, read_only=True, visible=True)
    word.docs[path] = FakeDoc(path)  # the dialog answered
    assert mac.open_document(path, read_only=True, visible=True)["already_open"]
    word._doc = word.docs[path]
    with pytest.raises(ValueError, match="opened with read_only"):
        mac.save_document()
