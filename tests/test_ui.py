"""The page: what its server gives away, what it does with files, and what is left afterwards. No models, so this runs everywhere."""

import http.client
import io
import json
import os
import re
import signal
import subprocess
import sys
import threading
import time
import zipfile
from pathlib import Path
from urllib.parse import quote, unquote

import docx
import pytest
from PIL import Image

import anonymizit
from anonymizit.pipeline import NAMES_HEAD
from anonymizit.report import Report
from anonymizit.settings import KEEP
from anonymizit.ui import server as ui
from anonymizit.ui import main
from anonymizit.ui.worker import _ON_THE_PAGE, for_the_page

NOTE = "Jane Doe (jane.doe@example.com) pays $1,200 to Brindle Foods on 3 March 2025."


class Page:
    """What page.html does, without a browser."""

    def __init__(self, server):
        self.server = server
        self.info = self.ask("POST", "/api/work")
        self.work = f"/api/work/{self.info['id']}"

    def send(self, method, path, body=None, **headers):
        connection = http.client.HTTPConnection("127.0.0.1", self.server.server_port, timeout=30)
        headers = {"X-Key": self.server.key} | {name.replace("_", "-"): value for name, value in headers.items()}
        connection.request(method, path, body, headers)
        answer = connection.getresponse()
        return answer.status, dict(answer.getheaders()), answer.read()

    def ask(self, method, path, body=None, status=200, **headers):
        got, _, data = self.send(method, path, body, **headers)
        assert got == status, data
        return json.loads(data)

    def add(self, path, data, where="files", status=200):
        return self.ask("PUT", f"{self.work}/{where}", data if isinstance(data, bytes) else data.encode(), status, X_Path=quote(path)).get("id")

    def run(self, **chosen):
        self.ask("POST", f"{self.work}/run", json.dumps(chosen))
        return self.wait()

    def wait(self):
        for _ in range(600):
            now = self.ask("GET", self.work)
            if now["state"] == "done":
                return now
            time.sleep(0.1)
        raise AssertionError("it never ended")


@pytest.fixture
def server():
    with ui.Server(models=False) as one:
        threading.Thread(target=one.serve_forever, kwargs={"poll_interval": 0.05}, daemon=True).start()
        yield one
        one.shutdown()


@pytest.fixture
def page(server):
    return Page(server)


def picture(color="red"):
    out = io.BytesIO()
    Image.new("RGB", (60, 40), color).save(out, "PNG")
    return out.getvalue()


def test_files_in_folders_become_clean_files_in_neutral_folders(page, server):
    page.add("Brindle/2025/Jane Doe.txt", NOTE)
    page.add("Brindle/plan.txt", "Brindle Foods has a plan.")
    now = page.run(known_names=["Brindle Foods", "person: Jane Doe"], anonymize_file_names=True)
    assert [f["state"] for f in now["files"]] == ["done", "done"]
    assert [f["path"] for f in now["files"]] == ["Brindle/2025/Jane Doe.txt", "Brindle/plan.txt"]
    names = [f["output"] for f in now["files"]]
    assert not any(word in name for name in names for word in ("Brindle", "Jane", "2025"))
    assert names[0].count("/") == 2 and names[1].count("/") == 1 and names[0].split("/")[0] == names[1].split("/")[0]
    status, headers, data = page.send("GET", now["files"][0]["download"], X_Key="")
    assert status == 200 and names[0].split("/")[-1] in headers["Content-Disposition"]
    assert data.decode() == "PERSON_1 (EMAIL_1) pays AMOUNT_1 to COMPANY_1 on DATE_1."
    with zipfile.ZipFile(io.BytesIO(page.send("GET", now["result"]["zip"])[2])) as together:
        assert sorted(together.namelist()) == sorted(names)
    found = {one["label"]: one["values"] for one in now["result"]["found"]}
    assert "Jane Doe" in found["PERSON_1"]


def test_files_keep_their_names_unless_asked(page):
    page.add("Été/Jane Doe \"n° 1\".txt", NOTE)
    file = page.run(known_names=["person: Jane Doe"])["files"][0]
    assert file["output"] == "Été/Jane Doe \"n° 1\"-anonymizit.txt"
    status, headers, _ = page.send("GET", file["download"])
    assert status == 200 and unquote(headers["Content-Disposition"]) == "attachment; filename*=UTF-8''Jane Doe \"n° 1\"-anonymizit.txt"
    assert [line for line in file["report"]["review"] if "name of the file" in line and "--" not in line]


def test_choices_reach_the_files_and_can_change(page):
    page.add("note.txt", NOTE)
    now = page.run(keep=["amounts"], known_names=["Brindle Foods"])
    first = now["files"][0]["download"]
    assert b"$1,200" in page.send("GET", first)[2] and b"Brindle" not in page.send("GET", first)[2]
    now = page.run(keep=["dates"], keep_values=["Brindle Foods"])
    text = page.send("GET", now["files"][0]["download"])[2]
    assert b"$1,200" not in text and b"3 March 2025" in text and b"Brindle Foods" in text
    assert page.send("GET", first)[0] == 404


def test_one_bad_file_does_not_stop_the_others(page):
    page.add("broken.docx", b"this is no document")
    page.add("note.txt", NOTE)
    now = page.run()
    assert [f["state"] for f in now["files"]] == ["failed", "done"]
    assert now["files"][0]["message"] and "/" not in now["files"][0]["message"]
    assert not now["files"][0]["download"]


def test_pictures_can_be_kept_after_a_look(page, tmp_path):
    d = docx.Document()
    d.add_paragraph("Look at this:")
    d.add_picture(io.BytesIO(picture()))
    d.save(tmp_path / "in.docx")
    page.add("in.docx", (tmp_path / "in.docx").read_bytes())
    now = page.run()
    [shown] = now["result"]["pictures"]
    status, headers, data = page.send("GET", shown["url"])
    assert status == 200 and headers["Content-Type"] == "image/png" and Image.open(io.BytesIO(data)).size == (60, 40)
    assert not [line for line in now["files"][0]["report"]["review"] if "--" in line or "review folder" in line]
    assert page.run(keep_pictures=[shown["code"]])["result"]["pictures"] == []


def test_names_that_nobody_recognized_are_listed(page):
    page.add("note.txt", "We met Zorbex in Laval. Then Zorbex called.")
    assert "Zorbex" in page.run()["result"]["names"]


@pytest.mark.parametrize(
    "headers",
    [
        {"X_Key": ""},
        {"X_Key": "x" * 43},
        {"X_Key": "é"},
        {"Host": "example.com"},
        {"Host": "example.com:80"},
    ],
)
def test_nobody_else_gets_an_answer(page, headers):
    if "X_Key" in headers and headers["X_Key"] == "é":
        headers = {"X_Key": "é".encode()}
    for method, path in (("POST", "/api/work"), ("GET", page.work), ("DELETE", page.work), ("POST", "/api/quit"), ("PUT", f"{page.work}/files")):
        status, _, data = page.send(method, path, b"", **headers)
        assert status == 403 and b"key" not in data
    assert page.ask("GET", page.work)["state"] == "ready"


def test_a_name_of_another_site_gets_no_page_and_no_file(page):
    page.add("note.txt", NOTE)
    link = page.run()["files"][0]["download"]
    for path in ("/", link):
        assert page.send("GET", path)[0] == 200
        assert page.send("GET", path, Host="evil.example")[0] == 403
    assert page.send("GET", link[:-1])[0] == 404
    assert page.send("GET", "/get/../../etc/passwd")[0] == 404


def test_the_address_that_the_browser_gets_works_once(server):
    ticket = server.address_once.partition("#")[2]
    connection = Page.send
    page = Page.__new__(Page)
    page.server = server
    status, _, data = connection(page, "POST", "/api/work", X_Key=ticket)
    assert status == 200 and json.loads(data)["key"] == server.key
    assert connection(page, "POST", "/api/work", X_Key=ticket)[0] == 403


def test_the_page_loads_nothing_from_anywhere(page):
    status, headers, data = page.send("GET", "/", X_Key="")
    text = data.decode()
    assert status == 200 and "NONCE" not in text and page.server.key not in text
    rules = headers["Content-Security-Policy"]
    assert "default-src 'none'" in rules and "connect-src 'self'" in rules and "unsafe" not in rules
    assert not [address for address in re.findall(r"(?:https?:)?//[\w.-]+\.\w+", text) if "www.w3.org" not in address]
    assert headers["Cache-Control"] == "no-store"


@pytest.mark.parametrize("path", ["notes.csv", "folder", "a/../b.txt", ".hidden.txt", "~$plan.docx", "__MACOSX/a.txt", "", "a/.git/b.txt"])
def test_files_that_are_not_read(page, path):
    page.add(path, "text", status=415)


def test_a_name_cannot_leave_the_folder(page, server):
    page.add("/etc/x\\..\\note\n.txt", NOTE)
    assert {p.parent.name for p in server.folder.rglob("*.txt")} == {"in"}
    assert [f["output"] for f in page.run()["files"]] == ["etc/x_.._note_-anonymizit.txt"]


@pytest.mark.parametrize(
    "chosen, says",
    [
        ({"keep": ["names"]}, "keep can be"),
        ({"review_folder": "/tmp"}, "unknown setting"),
        ({"logos": ["/etc/passwd"]}, "unknown setting"),
        ({"voice": "loud"}, "voice"),
        ([], "unknown setting"),
        ({"keep": 5}, "cannot be read"),
        ({"keep": None}, "cannot be read"),
        ({"keep": [[1]]}, "cannot be read"),
        ({"spots": 5}, "cannot be read"),
        ({"cover": ["abc"]}, "an area as"),
        ({"spots": {"1": ["1,2,3"]}}, "an area as"),
        ({"silence": ["0:12"]}, "a start and an end"),
        ({"known_names": ["Brindle Foods"], "keep_values": ["Brindle Foods"]}, "on the list"),
    ],
)
def test_settings_that_make_no_sense(page, chosen, says):
    page.add("note.txt", NOTE)
    link = page.run()["files"][0]["download"]
    assert page.send("GET", link)[0] == 200  # and what was there before stays
    assert says in page.ask("POST", f"{page.work}/run", json.dumps(chosen), 400)["error"]


def test_nothing_to_do_yet(page):
    page.ask("POST", f"{page.work}/run", "{}", 400)
    page.ask("POST", f"{page.work}/run", "{", 400)


def test_a_file_can_be_taken_back_after_a_run(page):
    numbers = [page.add(f"{name}.txt", NOTE) for name in "abc"]
    now = page.run()
    link, zipped = now["files"][0]["download"], now["result"]["zip"]
    page.ask("DELETE", f"{page.work}/files/{numbers[0]}")
    after = page.ask("GET", page.work)
    assert page.send("GET", link)[0] == page.send("GET", zipped)[0] == 404
    assert [page.send("GET", f["download"])[0] for f in after["files"]] == [200, 200]
    with zipfile.ZipFile(io.BytesIO(page.send("GET", after["result"]["zip"])[2])) as together:
        assert sorted(together.namelist()) == sorted(f["output"] for f in after["files"])
    page.ask("DELETE", f"{page.work}/files/{numbers[1]}")
    assert "zip" not in page.ask("GET", page.work)["result"]


def test_a_worker_that_cannot_start(page, server, monkeypatch):
    page.add("note.txt", NOTE)
    with monkeypatch.context() as broken:
        broken.setattr("multiprocessing.process.BaseProcess.start", lambda process: (_ for _ in ()).throw(OSError(11, "no room")))
        assert "cannot start" in page.ask("POST", f"{page.work}/run", "{}", 503)["error"]
    with monkeypatch.context() as broken:
        broken.setattr(server, "_listen", None)
        broken.setattr(ui.threading, "Thread", lambda **how: (_ for _ in ()).throw(RuntimeError("can't start new thread")))
        with pytest.raises(ui.Refused, match="cannot start"):
            server.start({})
    assert server._process is None
    assert page.run()["files"][0]["state"] == "done"


def test_reports_and_lists_of_names_are_no_sources(page, server):
    for name, text in (("possible-names.txt", f"{NAMES_HEAD}.\nZorbex\n"), ("a.report.md", Report(file_type="txt").as_text())):
        assert "earlier run" in page.ask("PUT", f"{page.work}/files", text.encode(), 415, X_Path=name)["error"]
    assert not list(server.folder.rglob("*.*"))


def test_a_port_that_is_taken(server, capsys):
    assert main(["--port", str(server.server_port), "--no-browser", "--no-models"]) == 2
    assert "cannot start" in capsys.readouterr().err


def test_a_strange_link_among_the_old_folders(server, tmp_path):
    link = server.folder.parent / "anonymizit-ui-99999999999999999999999-x"
    link.symlink_to(tmp_path)
    try:
        with ui.Server(models=False):
            assert tmp_path.exists()
    finally:
        link.unlink()


def test_a_name_found_in_a_later_file_is_no_question_any_more(page):
    page.add("a.txt", "We met Zorbex in May.")
    page.add("b.txt", "Zorbex Inc. called.")
    now = page.run()
    assert "Zorbex" not in now["result"]["names"] and b"Zorbex" not in page.send("GET", now["files"][0]["download"])[2]


@pytest.mark.skipif(os.name != "posix", reason="no such signals there")
def test_ctrl_c_twice_leaves_nothing(tmp_path):
    process = subprocess.Popen([sys.executable, "-c", "import sys; from anonymizit.ui import main; sys.exit(main(['--no-browser', '--no-models']))"], stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, env=os.environ | {"TMPDIR": str(tmp_path)})
    address = re.search(r":(\d+)/#(\S+)", process.stdout.readline())
    there = type("There", (), {"server_port": int(address[1]), "key": address[2]})
    page = Page(there)
    page.add("long.txt", LATE["a.txt"] * 3)
    page.ask("POST", f"{page.work}/run", "{}")
    time.sleep(0.3)
    process.send_signal(signal.SIGINT)
    time.sleep(0.05)
    process.send_signal(signal.SIGINT)
    _, errors = process.communicate(timeout=30)
    errors = [line for line in errors.splitlines() if "[W:onnxruntime:" not in line]  # on some computers it says that it doesn't know the graphics card
    assert process.returncode == 0 and not errors and not list(tmp_path.iterdir())


def test_a_file_can_be_taken_back(page, server):
    number = page.add("note.txt", NOTE)
    page.ask("DELETE", f"{page.work}/files/{number}")
    assert not list(server.folder.rglob("*.txt")) and page.ask("GET", page.work)["files"] == []


def test_a_run_can_be_stopped(page, server):
    page.add("long.txt", "\n".join(f"Paul Roy paid ${n:,} to Eva Roy on 3 March 2025." for n in range(1000, 60000)))
    page.ask("POST", f"{page.work}/run", "{}")
    page.ask("POST", f"{page.work}/run", "{}", 409)
    page.ask("PUT", f"{page.work}/files", b"x", 409, X_Path="a.txt")
    page.ask("POST", f"{page.work}/stop")
    now = page.ask("GET", page.work)
    assert now["state"] == "done" and now["files"][0]["state"] == "failed" and "stopped" in now["message"]
    page.ask("DELETE", f"{page.work}/files/{now['files'][0]['id']}")
    page.add("note.txt", NOTE)
    assert page.run()["files"][0]["state"] == "done"


def test_everything_goes_with_the_page(page, server):
    page.add("note.txt", NOTE)
    page.run()
    assert list(server.folder.rglob("*.txt"))
    page.ask("DELETE", page.work)
    assert not [p for p in server.folder.rglob("*") if p.is_file()]
    page.ask("GET", page.work, status=410)


def test_a_second_page_takes_over(page, server):
    page.add("note.txt", NOTE)
    second = Page(server)
    page.ask("GET", page.work, status=410)
    assert not list(server.folder.rglob("*.txt"))
    assert second.ask("GET", second.work)["files"] == []


def test_a_second_look_that_is_quicker_than_its_news(page, server):
    """The worker can have replaced the first result by the time that the server reads that it will."""
    number = page.add("a.txt", NOTE)
    link = page.run()["files"][0]["download"]
    work = server.work
    work.state = "running"
    server._note(work, "again", [number])
    assert page.send("GET", link)[0] == 404
    server._note(work, "start", number)
    server._note(work, "done", number, {"replaced": 1, "review": [], "limits": [], "text": ""})
    work.state = "done"
    status, _, data = page.send("GET", page.ask("GET", page.work)["files"][0]["download"])
    assert status == 200 and b"Jane" not in data


def test_a_page_that_is_never_heard_again(page, server, monkeypatch):
    page.add("note.txt", NOTE)
    monkeypatch.setattr(ui, "IDLE", 0)
    monkeypatch.setattr(server.closing, "wait", lambda seconds: time.sleep(0.05) or server.closing.is_set())
    threading.Thread(target=server._watch, daemon=True).start()
    time.sleep(0.5)
    assert server.work is None and not list(server.folder.rglob("*.txt"))


def test_quit_stops_the_server_and_leaves_nothing():
    server = ui.Server(models=False)
    ended = threading.Thread(target=lambda: (server.serve_forever(poll_interval=0.05), server.server_close()), daemon=True)
    ended.start()
    page = Page(server)
    page.add("note.txt", NOTE)
    assert page.ask("POST", "/api/quit") == {"left": ""} and not list(server.folder.rglob("*.txt"))
    ended.join(20)
    assert not ended.is_alive() and not server.folder.exists()


def test_a_refused_file_gets_an_answer(page):
    """Also when it is large: a browser listens once it has sent everything."""
    page.add("notes.csv", b"x" * (8 << 20), status=415)
    page.ask("GET", page.work)


@pytest.mark.skipif(os.name != "posix", reason="nobody can be asked there")
def test_the_copies_of_a_killed_run_go_with_the_next_start(server):
    ended = subprocess.Popen(["true"])
    ended.wait()
    left, mine = (server.folder.parent / f"anonymizit-ui-{number}-test" for number in (ended.pid, os.getpid()))
    for folder in (left, mine):
        folder.mkdir()
    try:
        with ui.Server(models=False):
            assert not left.exists() and mine.exists() and server.folder.exists()
    finally:
        mine.rmdir()


def test_a_worker_that_dies_does_not_take_the_page_along(page, server):
    page.add("long.txt", "\n".join(f"Paul Roy paid ${n:,} to Eva Roy on 3 March 2025." for n in range(1000, 60000)))
    page.ask("POST", f"{page.work}/run", "{}")
    time.sleep(0.5)
    server._process.kill()
    now = page.wait()
    assert "by itself" in now["message"] and now["files"][0]["state"] == "failed"
    page.ask("DELETE", f"{page.work}/files/{now['files'][0]['id']}")
    page.add("note.txt", NOTE)
    assert page.run()["files"][0]["state"] == "done"


LATE = {
    "a.txt": "\n".join(f"Falconer paid ${n:,} on 3 March 2025." for n in range(1000, 4000)),
    "b.txt": "Falconer came by. We thank Falconer for it.",
    "c.txt": "Dear Ms. Marta Falconer,",
}


@pytest.mark.parametrize("ends", ["stop", "crash"])
@pytest.mark.parametrize("when", ["in the last file", "again"])
def test_a_run_that_ends_early_has_no_results(page, server, ends, when):
    """c.txt says who Falconer is, and b.txt was done before that."""
    if when == "in the last file":
        files = {"b.txt": LATE["b.txt"], "c.txt": f"{LATE['c.txt']}\n{LATE['a.txt'] * 5}"}
    else:
        files = {"broken.pdf": "no PDF"} | LATE
    for name, text in files.items():
        page.add(name, text)
    page.ask("POST", f"{page.work}/run", "{}")
    links = set()
    for _ in range(3000):
        now = page.ask("GET", page.work)
        links |= {f["download"] for f in now["files"] if f["download"]}
        if now["state"] == "done" or "later file" in now["message"] or (when != "again" and now["files"][-1]["state"] == "working"):
            break
        time.sleep(0.01)
    page.ask("POST", f"{page.work}/stop") if ends == "stop" else server._process.kill()
    now = page.wait()
    assert "no results" in now["message"] and "zip" not in now["result"]
    assert when != "again" or "damaged" in now["files"][0]["message"]
    assert {f["state"] for f in now["files"]} == {"failed"} and [f["message"] for f in now["files"]].count("It stopped at this file.") == 1
    assert links and all(page.send("GET", link)[0] == 404 for link in links)


def test_only_this_user_can_read_the_copies(page, server):
    page.add("note.txt", NOTE)
    assert server.folder.stat().st_mode & 0o077 == 0


def test_reports_speak_the_language_of_the_page(page):
    report = Report()
    report.cover_picture("picture 1", "nobody reviewed it")
    assert "--" not in for_the_page(report.to_review[0])
    source = "\n".join(path.read_text(encoding="utf-8") for path in Path(anonymizit.__file__).parent.rglob("*.py") if path.parent.name != "ui")
    for command, _ in _ON_THE_PAGE:  # when a report says it in other words, the page has to follow
        assert command.replace("\\", "") in source
    text = page.send("GET", "/")[2].decode()
    assert all(f'"{kind}":' in text for kind in KEEP)
