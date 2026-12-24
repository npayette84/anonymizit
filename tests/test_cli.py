"""The command, as somebody types it. No models, so this runs everywhere."""

import signal
import threading

import pytest

from anonymizit import __version__, cli
from anonymizit.cli import main

TEXT = "Jane Doe (jane.doe@example.com) pays $1,200 to Brindle Foods on 3 March 2025."


@pytest.fixture
def note(tmp_path):
    path = tmp_path / "note.txt"
    path.write_text(TEXT, encoding="utf-8")
    return path


def test_one_file(note, tmp_path, capsys):
    out = tmp_path / "out.txt"
    assert main([str(note), "-o", str(out), "--no-models", "--name", "Brindle Foods"]) == 0
    text = out.read_text(encoding="utf-8")
    assert not [value for value in ("jane.doe", "1,200", "Brindle", "2025") if value in text]
    assert (tmp_path / "out.report.md").exists()
    assert str(out) in capsys.readouterr().out
    assert note.read_text(encoding="utf-8") == TEXT


def test_a_list_of_names_and_details_kept(note, tmp_path):
    names, out = tmp_path / "names.txt", tmp_path / "out.txt"
    names.write_text("# our clients\nBrindle Foods | Brindle\nperson: Jane Doe\n", encoding="utf-8")
    assert main([str(note), "-o", str(out), "--no-models", "--known", str(names), "--keep-details", "--text", "box"]) == 0
    text = out.read_text(encoding="utf-8")
    assert "Jane" not in text and "Brindle" not in text and "█" in text
    assert "$1,200" in text and "3 March 2025" in text


def test_several_files_get_names_that_say_nothing(note, tmp_path):
    second = tmp_path / "Jane Doe.txt"
    second.write_text("Call Jane.", encoding="utf-8")
    folder = tmp_path / "out"
    folder.mkdir()
    assert main([str(note), str(second), "-o", str(folder), "--no-models"]) == 0
    assert sorted(p.name for p in folder.glob("*.txt")) == ["document-1-anonymized.txt", "document-2-anonymized.txt"]


def test_one_bad_file_does_not_stop_the_others(note, tmp_path, capsys):
    bad = tmp_path / "sheet.xyz"
    bad.write_text("?", encoding="utf-8")
    folder = tmp_path / "out"
    folder.mkdir()
    assert main([str(bad), str(note), "-o", str(folder), "--no-models"]) == 1
    assert "not anonymized" in capsys.readouterr().err
    assert len(list(folder.glob("*.txt"))) == 1


def test_no_file_is_replaced_without_a_word(note, tmp_path, capsys):
    mine = tmp_path / "mine.txt"
    mine.write_text("my own notes", encoding="utf-8")
    assert main([str(note), "-o", str(mine), "--no-models"]) == 2
    assert "already there" in capsys.readouterr().err and mine.read_text(encoding="utf-8") == "my own notes"
    assert main([str(note), "-o", str(mine), "--no-models", "--overwrite"]) == 0
    # The command made this one, so it can make it again.
    assert main([str(note), "-o", str(mine), "--no-models"]) == 0


def test_no_report_replaces_a_source(tmp_path, capsys):
    source = tmp_path / "x.report.md"
    source.write_text("Call Jane.", encoding="utf-8")
    assert main([str(source), "-o", str(tmp_path / "x.md"), "--no-models", "--overwrite"]) == 2
    assert source.read_text(encoding="utf-8") == "Call Jane."


def test_a_report_about_another_type_is_not_ours(note, tmp_path, capsys):
    assert main([str(note), "-o", str(tmp_path / "clean.txt"), "--no-models"]) == 0
    (tmp_path / "in.md").write_text("Call Jane.", encoding="utf-8")
    (tmp_path / "clean.md").write_text("Something else.", encoding="utf-8")
    assert main([str(tmp_path / "in.md"), "-o", str(tmp_path / "clean.md"), "--no-models"]) == 2
    assert (tmp_path / "clean.md").read_text(encoding="utf-8") == "Something else."


def test_one_file_into_a_folder(note, tmp_path):
    assert main([str(note), "-o", f"{tmp_path}/out/", "--no-models"]) == 0
    assert (tmp_path / "out" / "document-anonymized.txt").exists()


def test_no_source_is_replaced(note, tmp_path, capsys):
    second = tmp_path / "document-1-anonymized.txt"
    second.write_text("Call Jane.", encoding="utf-8")
    assert main([str(note), str(second), "-o", str(tmp_path), "--no-models", "--overwrite"]) == 2
    assert "one of the sources" in capsys.readouterr().err and second.read_text(encoding="utf-8") == "Call Jane."


def test_a_missing_list_stops_everything(note, tmp_path, capsys):
    assert main([str(note), "--known", str(tmp_path / "nothing.txt"), "--no-models"]) == 2
    assert "anonymizit:" in capsys.readouterr().err


def test_signals_are_only_caught_while_it_works(note, tmp_path, monkeypatch):
    """Another program can call this command too, and nohup wants it to go on when the window closes."""
    names = [getattr(signal, name) for name in ("SIGTERM", "SIGHUP") if hasattr(signal, name)]
    seen, work = [], cli._run
    monkeypatch.setattr(cli, "_run", lambda *args: seen.append([signal.getsignal(name) for name in names]) or work(*args))
    before = [signal.getsignal(name) for name in names]
    command = [str(note), "-o", str(tmp_path / "out.txt"), "--no-models"]
    try:
        signal.signal(names[-1], signal.SIG_IGN)
        ignored = [signal.getsignal(name) for name in names]
        assert main(command) == 0 and [signal.getsignal(name) for name in names] == ignored
        assert seen[0][-1] == signal.SIG_IGN and seen[0][:-1] != ignored[:-1]
    finally:
        for name, old in zip(names, before):
            signal.signal(name, old)
    thread = threading.Thread(target=lambda: seen.append(main(command)))
    thread.start()
    thread.join()
    assert seen[-1] == 0  # Python listens to signals in the first thread only


def test_version(capsys):
    with pytest.raises(SystemExit):
        main(["--version"])
    assert __version__ in capsys.readouterr().out
