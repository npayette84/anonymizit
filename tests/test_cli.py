"""The command, as somebody types it. No models, so this runs everywhere."""

import os
import signal
import subprocess
import sys
import threading
from pathlib import PurePosixPath, PureWindowsPath

import pytest

from anonymizit import __version__, cli
from anonymizit.batch import result_places
from anonymizit.cli import main
from anonymizit.settings import Settings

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


def test_several_files_keep_their_names_unless_asked(note, tmp_path):
    second = tmp_path / "Jane Doe.txt"
    second.write_text("Call Jane.", encoding="utf-8")
    folder = tmp_path / "out"
    folder.mkdir()
    assert main([str(note), str(second), "-o", str(folder), "--no-models"]) == 0
    assert sorted(p.name for p in folder.glob("*.txt")) == ["Jane Doe-anonymizit.txt", "note-anonymizit.txt"]
    assert main([str(note), str(second), "-o", str(tmp_path / "neutral"), "--no-models", "--anonymize-file-names"]) == 0
    assert sorted(p.name for p in (tmp_path / "neutral").glob("*.txt")) == ["document-1-anonymized.txt", "document-2-anonymized.txt"]


def test_one_file_without_a_place_for_the_result(note, tmp_path):
    for more, name in (([], "note-anonymizit.txt"), (["--anonymize-file-names"], "document-anonymized.txt")):
        assert main([str(note), "--no-models", *more]) == 0
        assert (tmp_path / name).exists()
    assert note.read_text(encoding="utf-8") == TEXT


def test_a_file_name_that_tells_is_said(note, tmp_path):
    telling = tmp_path / "Offer_Brindle_Foods.txt"
    telling.write_text(TEXT, encoding="utf-8")
    assert main([str(note), str(telling), "-o", str(tmp_path / "out"), "--no-models", "--name", "Brindle Foods"]) == 0
    reports = {path.name.partition("-")[0]: path.read_text(encoding="utf-8") for path in (tmp_path / "out").glob("*.md")}
    assert "--anonymize-file-names" in reports["Offer_Brindle_Foods"] and "--anonymize-file-names" not in reports["note"]
    assert "Brindle" not in reports["Offer_Brindle_Foods"]


@pytest.mark.parametrize("name, tells", [("BrindleFoods2024", True), ("Brindle offer", True), ("5145550134", True), ("Doe", False), ("tremblay_cv", True), ("Contrat Roy", True), ("Food offer 2024", False)])
def test_what_a_file_name_tells(tmp_path, name, tells):
    source = tmp_path / f"{name}.txt"
    source.write_text("Brindle Foods, 514-555-0134, asked in 2024. Marie Tremblay and Jean Roy signed.", encoding="utf-8")
    assert main([str(source), "--no-models", "--name", "Brindle Foods", "--name", "person: Marie Tremblay", "--name", "person: Jean Roy"]) == 0
    assert ("name of the file" in (tmp_path / f"{name}-anonymizit.report.md").read_text(encoding="utf-8")) == tells


def test_a_star_that_no_shell_replaced(note, tmp_path):
    (tmp_path / "other.txt").write_text(TEXT, encoding="utf-8")
    for _ in range(2):  # the second time beside the results of the first
        assert main([str(tmp_path / "*.*"), "--no-models"]) == 0
    assert sorted(path.name for path in tmp_path.glob("*.txt")) == ["note-anonymizit.txt", "note.txt", "other-anonymizit.txt", "other.txt"]
    assert main([str(tmp_path / "*.pdf"), "-o", str(tmp_path / "out"), "--no-models"]) == 1


def test_two_files_with_one_name_get_a_report_each(note, tmp_path):
    (tmp_path / "note.md").write_text("Call 514-555-0134.", encoding="utf-8")
    for _ in range(2):
        assert main([str(note), str(tmp_path / "note.md"), "-o", str(tmp_path / "out"), "--no-models"]) == 0
    assert sorted(path.name for path in (tmp_path / "out").glob("*.md")) == ["note-2-anonymizit.md", "note-2-anonymizit.report.md", "note-anonymizit.report.md"]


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
    assert (tmp_path / "out" / "note-anonymizit.txt").exists()


def test_no_source_is_replaced(note, tmp_path, capsys):
    second = tmp_path / "note-anonymizit.txt"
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


def test_a_folder_with_folders_in_it(note, tmp_path, capsys):
    source = tmp_path / "Brindle Foods"
    (source / "Jane Doe" / "old").mkdir(parents=True)
    (source / ".git").mkdir()
    for place in ("plan.txt", "Jane Doe/a.txt", "Jane Doe/old/b.txt", ".git/c.txt", ".hidden.txt", "~$plan.txt", "Thumbs.db", "Jane Doe/data.csv"):
        (source / place).write_text(TEXT, encoding="utf-8")
    out = source / "out"
    for _ in range(2):  # the results of the first time are no sources of the second
        assert main([str(source), "-o", str(out), "--no-models"]) == 0
    files = sorted(path.relative_to(out).as_posix() for path in out.rglob("*.txt"))
    assert files == ["Jane Doe/a-anonymizit.txt", "Jane Doe/old/b-anonymizit.txt", "plan-anonymizit.txt"]
    assert "data.csv: skipped" in capsys.readouterr().err


def test_what_a_folder_leaves_out_is_said(note, tmp_path, capsys):
    source = tmp_path / "source"
    (source / "locked").mkdir(parents=True)
    (source / "plan.txt").write_text(TEXT + " We met Zorbex and Zorbex.", encoding="utf-8")
    (source / "gone.txt").symlink_to(tmp_path / "nowhere.txt")
    (source / "elsewhere").symlink_to(tmp_path)
    (source / "locked").chmod(0)
    command = [str(source), "-o", str(tmp_path / "out"), "--review", str(source / "review"), "--no-models"]
    try:
        locked = not os.access(source / "locked", os.R_OK)  # root can read everything
        for _ in range(2):
            assert main(command) == int(locked)
        said = capsys.readouterr().err
    finally:
        (source / "locked").chmod(0o700)
    assert "gone.txt: skipped" in said and "elsewhere: skipped, a link" in said and ("locked: skipped" in said) == locked
    assert (source / "review" / "possible-names.txt").exists() and len(list((tmp_path / "out").rglob("*.txt"))) == 1
    # Another place for the results and no word about the review: what is there from last time is still no source.
    assert main([str(source), "-o", str(source / "new"), "--no-models"]) == 0
    assert main([str(source), "-o", str(tmp_path / "third"), "--no-models"]) == 0
    said = capsys.readouterr().err
    assert "review: skipped, a review folder" in said and "plan-anonymizit.txt: skipped, it came from" in said and "plan-anonymizit.report.md: skipped" in said
    assert len(list((tmp_path / "third").rglob("*.txt"))) == 1


def test_one_name_that_leads_nowhere_does_not_stop_the_others(note, tmp_path, capsys):
    assert main([str(note), str(tmp_path / ("x" * 300 + ".txt")), "-o", str(tmp_path / "out"), "--no-models"]) == 1
    assert "not anonymized" in capsys.readouterr().err and (tmp_path / "out" / "note-anonymizit.txt").exists()


def test_without_a_terminal(note, tmp_path, monkeypatch):
    monkeypatch.setattr(sys, "stdout", None)
    assert main([str(note), "-o", str(tmp_path / "out.txt"), "--no-models"]) == 0


def test_what_an_earlier_run_left_is_said(note, tmp_path, capsys):
    source, out = tmp_path / "source", tmp_path / "source" / "out"
    source.mkdir()
    for name in ("a.txt", "b.txt"):
        (source / name).write_text(TEXT, encoding="utf-8")
    assert main([str(source), "-o", str(out), "--no-models"]) == 0
    (source / "b.txt").unlink()
    capsys.readouterr()
    assert main([str(source), "-o", str(out), "--no-models"]) == 0
    said = capsys.readouterr().err
    assert f"{out}: from an earlier run and not made again, so it can hold what you hide now: b-anonymizit.txt\n" in said and "a-anonymizit" not in said and "out: skipped, the folder for" in said


def test_an_old_result_of_a_file_that_fails_now(note, tmp_path, capsys):
    out = tmp_path / "out.txt"
    assert main([str(note), "-o", str(out), "--no-models"]) == 0
    note.write_bytes(b"\x00\x01\x02")
    capsys.readouterr()
    assert main([str(note), "-o", str(out), "--no-models"]) == 1
    assert "out.txt: from an earlier run" in capsys.readouterr().err


def test_a_folder_with_nothing_in_it_is_said(note, tmp_path, capsys):
    (tmp_path / "empty").mkdir()
    assert main([str(note), str(tmp_path / "empty"), "-o", str(tmp_path / "out"), "--no-models"]) == 0
    assert "empty: skipped, there is no file in it" in capsys.readouterr().err


def test_a_source_cannot_hold_its_results(note, tmp_path, capsys):
    (tmp_path / "other").mkdir()
    for sources in ([tmp_path], [tmp_path, tmp_path / "other"]):
        assert main([*map(str, sources), "-o", str(tmp_path), "--no-models"]) == 2
        assert "another folder" in capsys.readouterr().err


def test_places_from_any_system():
    for kind in (PurePosixPath, PureWindowsPath):
        places = [kind("a/b/x.txt"), kind("y.pdf"), kind("a/z.mp4"), kind("Y.xls")]
        assert [path.as_posix() for path in result_places(places, Settings())] == ["a/b/x-anonymizit.txt", "y-anonymizit.pdf", "a/z-anonymizit.mp4", "Y-2-anonymizit.xlsx"]
        assert [path.as_posix() for path in result_places(places[:3], Settings(anonymize_file_names=True))] == ["folder-1/folder-2/document-1-anonymized.txt", "document-2-anonymized.pdf", "folder-1/video-3-anonymized.mp4"]


def test_a_name_that_cannot_be_printed(tmp_path):
    # A Mac takes no name that is no text. There it is a terminal that only knows plain letters.
    odd, terminal = ("é.txt".encode(), "ascii:strict") if sys.platform == "darwin" else (b"\xff\xfe.txt", "utf-8:strict")
    source = os.fsencode(tmp_path / "source")
    os.mkdir(source)
    for name in (odd, b"b.txt"):
        with open(os.path.join(source, name), "w", encoding="utf-8") as file:
            file.write(TEXT)
    done = subprocess.run([sys.executable, "-m", "anonymizit.cli", tmp_path / "source", "-o", tmp_path / "out", "--no-models"], env=os.environ | {"PYTHONIOENCODING": terminal}, capture_output=True)
    assert done.returncode == 0 and len(list((tmp_path / "out").glob("*.txt"))) == 2


def test_a_folder_needs_a_place_for_the_results(note, tmp_path, capsys):
    (tmp_path / "empty").mkdir()
    assert main([str(tmp_path), "--no-models"]) == 2
    assert main([str(tmp_path), "-o", str(note), "--no-models"]) == 2
    assert main([str(tmp_path / "empty"), "-o", str(tmp_path / "out"), "--no-models"]) == 2
    assert note.read_text(encoding="utf-8") == TEXT
