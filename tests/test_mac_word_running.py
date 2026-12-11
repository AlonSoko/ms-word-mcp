"""Whether Word is still running is asked of its process, not of pgrep each time."""
import os
import subprocess
import sys
import types

import pytest

from ms_word_mcp.backend import mac


def _word(monkeypatch, pgrep_pids):
    """A MacWord whose pgrep answers `pgrep_pids` (a list, changed by the test)
    and counts its runs."""
    runs = []

    def fake_run(args, **kwargs):
        assert args[:2] == ["pgrep", "-x"]
        runs.append(args)
        out = "".join(f"{pid}\n" for pid in pgrep_pids)
        return types.SimpleNamespace(returncode=0 if pgrep_pids else 1, stdout=out)

    monkeypatch.setattr(mac.subprocess, "run", fake_run)
    word = object.__new__(mac.MacWord)
    word._pids = ()
    word.app = None
    return word, runs


def _alive(monkeypatch, alive):
    def fake_kill(pid, sig):
        assert sig == 0
        if pid not in alive:
            raise ProcessLookupError(pid)
    monkeypatch.setattr(mac.os, "kill", fake_kill)


def test_a_connected_word_is_checked_without_pgrep(monkeypatch):
    word, runs = _word(monkeypatch, [4242])
    _alive(monkeypatch, {4242})
    assert word._word_running() is True       # connect's own pgrep
    word.app = app = object()
    for _ in range(20):
        assert word.get_app() is app
    assert len(runs) == 1


def test_a_word_quit_since_is_connected_again(monkeypatch):
    pids = [4242]
    word, _ = _word(monkeypatch, pids)
    _alive(monkeypatch, set())                 # 4242 has gone
    word._word_running()
    word.app = object()
    pids.clear()
    connected = []
    monkeypatch.setattr(word, "connect", lambda allow_launch=False: connected.append(1) or "new")
    assert word.get_app() == "new"
    assert connected == [1]


def test_a_word_started_again_is_a_new_connection(monkeypatch):
    pids = [4242]
    word, _ = _word(monkeypatch, pids)
    word._word_running()
    word.app = object()
    pids[:] = [5151]                           # quit and started again
    _alive(monkeypatch, {5151})
    monkeypatch.setattr(word, "connect", lambda allow_launch=False: "new")
    assert word.get_app() == "new"


def test_with_no_process_known_pgrep_is_asked_as_before(monkeypatch):
    word, runs = _word(monkeypatch, [4242])
    _alive(monkeypatch, {4242})
    word.app = app = object()                  # no pid recorded yet
    assert word.get_app() is app
    assert len(runs) == 1
    assert word._pids == (4242,)


def test_a_process_of_another_user_counts_as_running(monkeypatch):
    word, _ = _word(monkeypatch, [4242])
    word._word_running()

    def denied(pid, sig):
        raise PermissionError(pid)
    monkeypatch.setattr(mac.os, "kill", denied)
    assert word._still_running() is True


def test_pgrep_failing_answers_not_running(monkeypatch):
    def broken(*a, **k):
        raise subprocess.TimeoutExpired("pgrep", 5)
    monkeypatch.setattr(mac.subprocess, "run", broken)
    word = object.__new__(mac.MacWord)
    word._pids = (4242,)
    assert word._word_running() is False
    assert word._pids == ()


@pytest.mark.skipif(sys.platform != "darwin", reason="on Windows os.kill ends the process")
def test_the_real_check_finds_this_process():
    """os.kill(pid, 0) on a live process answers that it runs."""
    word = object.__new__(mac.MacWord)
    word._pids = (os.getpid(),)
    assert word._still_running() is True
