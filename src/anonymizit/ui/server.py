"""The small web server behind the page.

It only listens on this computer. The page itself holds nothing of anybody. Everything else needs the key that the address of the
page carries behind its #, which a browser never sends anywhere by itself, or a secret link that only somebody with the key gets.
So no other website and no other user of the computer can ask for a file.
"""

from __future__ import annotations

import contextlib
import hmac
import json
import multiprocessing
import os
import re
import secrets
import shutil
import tempfile
import threading
import zipfile
from dataclasses import replace
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path, PurePosixPath
from urllib.parse import quote, unquote

from .. import __version__
from ..batch import is_left_over, result_places, starts_with
from ..engines.video import check_choices
from ..errors import AnonymizitError
from ..finders import Finder
from ..pipeline import NAMES_HEAD, PICTURES, READS
from ..report import FIRST_LINE
from ..settings import KEEP, Settings
from .worker import serve

IDLE = 60 * 60  # seconds without a word from the page, after which its files go
_BLOCK = 1 << 20
_DEEPEST = 100  # folders in folders
_CHOICES = {"text", "keep", "keep_values", "known_names", "keep_pictures", "gaps", "macros", "voice", "faces", "cover", "silence", "anonymize_file_names"}


def _is_number(text: str) -> bool:
    return text.isascii() and text.isdigit()


class Refused(Exception):
    def __init__(self, status: int, message: str) -> None:
        super().__init__(message)
        self.status = status


def _installed() -> dict[str, bool]:
    from .. import faces, ocr
    from ..engines import xls
    from ..finders import gliner, names

    def there(*modules: str) -> bool:
        from importlib.util import find_spec

        return all(find_spec(module) for module in modules)

    return {"names": names.available(), "titles": gliner.available(), "ocr": ocr.available(), "video": faces.available() and there("av"), "voice": there("pyworld"), "xls": xls.program() is not None}


def _new_folder() -> Path:
    """A private folder for copies. Those of a run that was killed, with nobody left to tidy up, go first."""
    mine = Path(tempfile.gettempdir())
    for old in mine.glob("anonymizit-ui-*-*") if os.name == "posix" else ():
        try:
            if old.lstat().st_uid == os.getuid():
                os.kill(int(old.name.split("-")[2]), 0)  # asks whether it still runs, and does nothing to it
        except ProcessLookupError:
            shutil.rmtree(old, ignore_errors=True)
        except (OSError, ValueError, OverflowError):
            continue
    return Path(tempfile.mkdtemp(prefix=f"anonymizit-ui-{os.getpid()}-"))


def _gone(path: Path) -> None:
    """On Windows a file that is just being downloaded cannot go. Then it goes with the folder."""
    with contextlib.suppress(OSError):
        path.unlink(missing_ok=True)


class Work:
    """The files of one page, their results, and nothing of them anywhere else."""

    def __init__(self, folder: Path) -> None:
        self.id = secrets.token_urlsafe(16)
        self.folder = folder / self.id
        for name in ("in", "logos"):
            (self.folder / name).mkdir(parents=True, mode=0o700)
        self.files: dict[int, dict] = {}
        self.logos: dict[int, Path] = {}
        self.sources: dict[int, Path] = {}
        self.outputs: dict[int, Path] = {}
        self.counter = 0
        self.run = 0
        self.state = "ready"  # ready, running, done
        self.message = ""
        self.result: dict = {}
        self.links: dict[str, tuple[Path, str]] = {}  # secret: what it opens, and the name it is saved under

    def next(self) -> int:
        self.counter += 1
        return self.counter

    def link(self, path: Path, name: str) -> str:
        secret = secrets.token_urlsafe(24)
        self.links[secret] = (path, name)
        return f"/get/{secret}"

    def forget_results(self) -> None:
        self.links.clear()
        self.outputs.clear()
        self.result, self.message = {}, ""
        for name in ("out", "review"):
            shutil.rmtree(self.folder / name, ignore_errors=True)
        self._without_zip()
        for file in self.files.values():
            file.update(state="waiting", message="", output="", download="", report=None)

    def unlink(self, number: int, **news: str) -> None:
        """Nobody can get the result of one file any more."""
        self.links = {secret: one for secret, one in self.links.items() if one[0] != self.outputs.get(number)}
        self.files[number].update({"download": "", "report": None} | news)

    def drop(self, number: int, **news: str) -> None:
        """The result of one file goes, with every link to it."""
        self.unlink(number, **news)
        if output := self.outputs.get(number):
            _gone(output)

    def _without_zip(self) -> None:
        zipped = self.folder / "all.zip"
        self.links = {secret: one for secret, one in self.links.items() if one[0] != zipped}
        self.result.pop("zip", None)
        _gone(zipped)

    def zip(self) -> None:
        """All results in one file, when there are several."""
        self._without_zip()
        done = [(self.outputs[n], f["output"]) for n, f in self.files.items() if f["state"] == "done"]
        if len(done) < 2:
            return
        try:
            with zipfile.ZipFile(self.folder / "all.zip", "w") as together:
                for path, name in done:
                    together.write(path, name)
        except OSError:  # no room for it, and each file can still be saved by itself
            _gone(self.folder / "all.zip")
        else:
            self.result["zip"] = self.link(self.folder / "all.zip", "anonymized.zip")

    def settings(self, chosen: dict) -> tuple[dict, dict[int, list[str]]]:
        """What was chosen, and the spots to cover in single videos."""
        if not isinstance(chosen, dict) or set(chosen) - _CHOICES - {"spots"}:
            raise Refused(400, "unknown setting")
        try:
            spots = {int(number): [str(place) for place in places] for number, places in chosen.get("spots", {}).items()}
            chosen = {name: set(value) if name in {"keep", "keep_pictures"} else value for name, value in chosen.items() if name != "spots"}
            chosen["logos"] = [str(path) for path in self.logos.values()]
            settings = Settings(**chosen)
            check_choices(settings.cover + sum(spots.values(), []), settings.silence)
            Finder(replace(settings, find_names=False))  # a name can be on both lists
        except AnonymizitError as error:
            raise Refused(400, str(error)) from error
        except (TypeError, AttributeError, ValueError) as error:
            raise Refused(400, "the settings cannot be read") from error
        return chosen, spots


class Server(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = os.name != "nt"

    def __init__(self, port: int = 0, models: bool = True) -> None:
        self.closing = threading.Event()
        self.lock = threading.RLock()
        self.folder: Path | None = None
        self._process = self._pipe = None
        super().__init__(("127.0.0.1", port), _Handler)  # it closes itself when the port is taken
        self.key = secrets.token_urlsafe(32)
        self.ticket = secrets.token_urlsafe(32)
        self.hosts = {f"{name}:{self.server_port}" for name in ("127.0.0.1", "localhost")}
        self.address = f"http://127.0.0.1:{self.server_port}/#{self.key}"
        # While a browser starts, others on this computer can see the address it gets. This one works once.
        self.address_once = f"http://127.0.0.1:{self.server_port}/#{self.ticket}"
        self.page = (Path(__file__).parent / "page.html").read_text(encoding="utf-8")
        self.folder = _new_folder()
        self.installed = _installed() | ({} if models else {"names": False, "titles": False, "off": True})
        self.find_names = "auto" if models else False
        self.work: Work | None = None
        self.quiet = 0  # seconds
        threading.Thread(target=self._watch, daemon=True).start()

    def server_close(self) -> None:
        super().server_close()
        self.closing.set()
        with self.lock:
            self.end_worker()
        if self.folder:
            shutil.rmtree(self.folder, ignore_errors=True)

    def handle_error(self, request, client_address) -> None:
        """A browser that closes a connection early is no news, and the terminal shows nothing about anybody's files."""

    # --- one page at a time ---------------------------------------------------------------------------------------

    def new_work(self) -> Work:
        with self.lock:
            self.forget()
            self.work = Work(self.folder)
            return self.work

    def use_ticket(self, knows) -> bool:
        with self.lock:
            if self.ticket and knows(self.ticket):
                self.ticket = ""
                return True
            return False

    def forget(self) -> None:
        with self.lock:
            if self.work:
                if self.work.state == "running":
                    self.end_worker()
                shutil.rmtree(self.work.folder, ignore_errors=True)
                self.work = None

    def _watch(self) -> None:
        """A page that was closed says so. One whose browser broke down does not, and then its files go after a while."""
        while not self.closing.wait(30):
            with self.lock:
                self.quiet += 30  # counted here, because a clock can go on while the computer sleeps
                if self.work and self.work.state != "running" and self.quiet > IDLE:
                    self.forget()

    # --- the worker -----------------------------------------------------------------------------------------------

    def start(self, chosen: dict) -> None:
        with self.lock:
            work = self.work
            if work.state == "running":
                raise Refused(409, "it is running already")
            if not work.files:
                raise Refused(400, "there is no file yet")
            settings, spots = work.settings(chosen)
            try:
                if self._process is None or not self._process.is_alive():
                    self._start_worker()
            except (OSError, RuntimeError, MemoryError) as error:
                self.end_worker()
                raise Refused(503, "the work cannot start. The computer may be short of memory") from error
            work.forget_results()
            numbers = list(work.files)
            for number, name in zip(numbers, result_places([PurePosixPath(work.files[n]["path"]) for n in numbers], Settings(**settings))):
                work.outputs[number] = work.folder / "out" / name
                work.files[number]["output"] = name.as_posix()
            work.run += 1
            work.state = "running"
            with contextlib.suppress(OSError):  # it died just now, and _listen says so
                self._pipe.send({
                    "run": (work.id, work.run), "settings": settings | {"find_names": self.find_names}, "review": str(work.folder / "review"),
                    "files": [(n, str(work.sources[n]), str(work.outputs[n]), spots.get(n, [])) for n in numbers],
                })

    def _start_worker(self) -> None:
        shutil.rmtree(self.folder / "copies", ignore_errors=True)  # of one that died
        context = multiprocessing.get_context("spawn")
        ours, theirs = context.Pipe()
        process = context.Process(target=serve, args=(theirs, str(self.folder)), daemon=True)
        process.start()
        self._process, self._pipe = process, ours
        theirs.close()
        threading.Thread(target=self._listen, args=(self._pipe,), daemon=True).start()

    def _listen(self, pipe) -> None:
        with contextlib.suppress(EOFError, OSError):
            while True:
                run, what, *rest = pipe.recv()
                with self.lock:
                    if self.work and run == (self.work.id, self.work.run) and self.work.state == "running":
                        self._note(self.work, what, *rest)
        with self.lock:  # it ended without being asked to, for want of memory for example
            if pipe is self._pipe and self.work and self.work.state == "running":
                there = any(file["state"] == "working" for file in self.work.files.values())
                self._over(self.work, f"The work stopped by itself, so there are no results. The computer may be short of memory.{' Remove the file it stopped at to get the others.' if there else ''}")

    def _note(self, work: Work, what: str, *rest) -> None:
        if what == "again":
            work.message = f"Names were found in a later file. Looking for them in {'an earlier one' if len(rest[0]) == 1 else f'{len(rest[0])} earlier ones'} too."
            for number in rest[0]:  # these results still hold a name that is known by now
                work.unlink(number, state="waiting")  # the worker replaces the file, and may have done so already
        elif what == "stopped":
            self._over(work, rest[0])
        elif what == "finished":
            for some in ("pictures", "spots"):
                for one in rest[0][some]:
                    image = one.pop("image")
                    one["url"] = work.link(Path(image), "") if image else None
            work.result = rest[0]
            self._over(work)
        else:
            file = work.files[rest[0]]
            if what == "start":
                file.update(state="working", message="", download="", report=None)
            elif what == "failed":
                work.drop(rest[0], state="failed", message=rest[1], output="")
            else:
                file.update(state="done", report=rest[1], download=work.link(work.outputs[rest[0]], PurePosixPath(file["output"]).name))

    def _over(self, work: Work, stopped: str = "") -> None:
        work.state, work.message = "done", stopped
        if stopped:  # a name in the file it was at can also stand in those that were done, and nobody looked for it there
            for number, file in work.files.items():
                if file["state"] == "failed":
                    continue  # it has a reason of its own
                work.drop(number, state="failed", message="It stopped at this file." if file["state"] == "working" else "", output="")
        work.zip()

    def stop_run(self) -> None:
        with self.lock:
            if self.work and self.work.state == "running":
                self.end_worker()
                self._over(self.work, "You stopped this run, so there are no results.")

    def end_worker(self) -> None:
        process, pipe, self._process, self._pipe = self._process, self._pipe, None, None
        if process is None:
            return
        process.terminate()  # it ends the programs it started
        process.join(10)
        if process.is_alive():
            process.kill()
            process.join()
        pipe.close()
        shutil.rmtree(self.folder / "copies", ignore_errors=True)


class _Handler(BaseHTTPRequestHandler):
    server: Server
    protocol_version = "HTTP/1.1"
    server_version, sys_version = "anonymizit", ""
    timeout = 120

    def log_message(self, *args) -> None:
        """Nothing about anybody's files goes to the terminal."""

    # --- answers --------------------------------------------------------------------------------------------------

    def _head(self, status: int, kind: str, length: int, **more: str) -> None:
        self.send_response(status)
        for name, value in {
            "Content-Type": kind, "Content-Length": str(length), "Cache-Control": "no-store", "X-Content-Type-Options": "nosniff",
            "Referrer-Policy": "no-referrer", "Cross-Origin-Resource-Policy": "same-origin", "X-Frame-Options": "DENY",
        }.items():
            self.send_header(name, value)
        for name, value in more.items():
            self.send_header(name.replace("_", "-"), value)
        self.end_headers()

    def _json(self, what: object, status: int = 200) -> None:
        data = json.dumps(what).encode()
        self._head(status, "application/json", len(data))
        self.wfile.write(data)

    def _refuse(self, status: int, message: str) -> None:
        self.close_connection = True  # what the browser still sends is not read
        self._json({"error": message}, status)

    # --- requests -------------------------------------------------------------------------------------------------

    def _answer(self) -> None:
        self.taken = 0  # how much of what comes with the request was read
        try:
            # A name that somebody else's website points at this computer is not one of these.
            if self.headers.get("Host", "") not in self.server.hosts:
                raise Refused(403, "this page has another address")
            path = self.path.partition("?")[0]
            if self.command == "GET" and path == "/":
                return self._page()
            if self.command == "GET" and path.startswith("/get/"):
                return self._file(path.removeprefix("/get/"))
            if not path.startswith("/api/"):
                raise Refused(404, "nothing here")
            if not self._knows(self.server.key) and not (path == "/api/work" and self.server.use_ticket(self._knows)):
                raise Refused(403, "open the page from the address in the terminal")
            self.server.quiet = 0
            try:
                self._api(path.removeprefix("/api/").split("/"))
            except Refused:
                self._skip()
                raise
        except Refused as error:
            self._refuse(error.status, str(error))
        except (ConnectionError, TimeoutError):
            self.close_connection = True

    do_GET = do_POST = do_PUT = do_DELETE = _answer

    def _knows(self, secret: str) -> bool:
        return hmac.compare_digest(self.headers.get("X-Key", "").encode(), secret.encode())

    def _page(self) -> None:
        nonce = secrets.token_urlsafe(16)
        data = self.server.page.replace("NONCE", nonce).encode()
        self._head(200, "text/html; charset=utf-8", len(data), Content_Security_Policy=(
            f"default-src 'none'; script-src 'nonce-{nonce}'; style-src 'nonce-{nonce}'; img-src 'self' data:; connect-src 'self'; "
            "base-uri 'none'; form-action 'none'; frame-ancestors 'none'"
        ))
        self.wfile.write(data)

    def _file(self, secret: str) -> None:
        with self.server.lock:
            path, name = self.server.work.links.get(secret, (None, "")) if self.server.work else (None, "")
            try:
                file = open(path, "rb") if path else None  # noqa: SIM115
            except OSError:
                file = None
        if file is None:
            raise Refused(404, "this file is gone")
        with file:
            size = os.fstat(file.fileno()).st_size
            more = {"Content_Disposition": f"attachment; filename*=UTF-8''{quote(name, safe='')}"} if name else {}
            self._head(200, "application/octet-stream" if name else "image/png", size, **more)
            shutil.copyfileobj(file, self.wfile, _BLOCK)

    def _body(self, most: int) -> bytes:
        length = self._length()
        if length > most:
            raise Refused(413, "too much at once")
        self.taken = length
        return self.rfile.read(length)

    def _skip(self) -> None:
        """Read what is left of a refused file, because a browser only listens once it has sent all of it."""
        left = self._length() - self.taken
        while left > 0 and (block := self.rfile.read(min(_BLOCK, left))):
            left -= len(block)

    def _length(self) -> int:
        length = self.headers.get("Content-Length", "0")
        if not _is_number(length) or self.headers.get("Transfer-Encoding"):
            raise Refused(411, "the length is missing")
        return int(length)

    def _api(self, way: list[str]) -> None:
        server = self.server
        match self.command, way:
            case "POST", ["work"]:
                self._body(0)
                work = server.new_work()
                return self._json({"id": work.id, "key": server.key, "version": __version__, "keep": KEEP, "reads": sorted(READS), "installed": server.installed})
            case "POST", ["quit"]:
                self._body(0)
                server.forget()
                self._json({"left": str(server.folder) if any(path.is_file() for path in server.folder.rglob("*")) else ""})
                server.closing.set()
                threading.Thread(target=server.shutdown, daemon=True).start()
                return None
        if len(way) < 2 or way[0] != "work" or not (work := server.work) or way[1] != work.id:
            raise Refused(410, "this page is no longer in use, because Anonymizit was opened again or was idle for an hour. Reload it to start over")
        match self.command, way[2:]:
            case "GET", []:
                with server.lock:
                    return self._json({"state": work.state, "message": work.message, "files": list(work.files.values()), "result": work.result if work.state == "done" else {}})
            case "DELETE", []:
                self._body(0)
                server.forget()
                return self._json({})
            case "PUT", ["files" | "logos" as where]:
                return self._take(work, where)
            case "DELETE", ["files" | "logos" as where, number] if _is_number(number):
                self._body(0)
                self._remove(work, where, int(number))
                return self._json({})
            case "POST", ["run"]:
                try:
                    chosen = json.loads(self._body(8 << 20))
                except ValueError as error:
                    raise Refused(400, "the settings cannot be read") from error
                server.start(chosen)
                return self._json({})
            case "POST", ["stop"]:
                self._body(0)
                server.stop_run()
                return self._json({})
        raise Refused(404, "nothing here")

    def _take(self, work: Work, where: str) -> None:
        """A file comes as it is, with its place in the folder beside it. It is kept under a number."""
        place = PurePosixPath(re.sub(r"[\x00-\x1f\\]", "_", unquote(self.headers.get("X-Path", ""))).lstrip("/"))
        suffix = place.suffix.lower()
        if not place.name or ".." in place.parts or len(place.parts) > _DEEPEST or is_left_over(place) or suffix not in (READS if where == "files" else PICTURES):
            raise Refused(415, "this type of file is not read")
        length = self._length()
        if length > shutil.disk_usage(work.folder).free:
            raise Refused(507, "there is not enough room on the disk")
        with self.server.lock:
            if work.state == "running":
                raise Refused(409, "wait until the run is over")
            number = work.next()
        path = work.folder / ("in" if where == "files" else "logos") / f"{number}{suffix}"
        try:
            with open(path, "xb") as file:
                left = length
                while left:
                    block = self.rfile.read(min(_BLOCK, left))
                    if not block:
                        raise ConnectionError
                    self.taken += len(block)
                    file.write(block)
                    left -= len(block)
        except OSError as error:
            path.unlink(missing_ok=True)
            if isinstance(error, (ConnectionError, TimeoutError)) or not work.folder.exists():
                raise ConnectionError from error
            raise Refused(507, "the file cannot be stored") from error
        if starts_with(path, NAMES_HEAD) or starts_with(path, FIRST_LINE):
            _gone(path)
            raise Refused(415, "it is a report or a list of names from an earlier run")
        with self.server.lock:
            if work.state == "running":
                _gone(path)
                raise Refused(409, "wait until the run is over")
            if where == "logos":
                work.logos[number] = path
            else:
                work.sources[number] = path
                work.files[number] = {"id": number, "path": place.as_posix(), "size": length, "state": "waiting", "message": "", "output": "", "download": "", "report": None}
        self._json({"id": number})

    def _remove(self, work: Work, where: str, number: int) -> None:
        with self.server.lock:
            if work.state == "running":
                raise Refused(409, "wait until the run is over")
            path = (work.logos if where == "logos" else work.sources).pop(number, None)
            if path:
                _gone(path)
            if where == "files" and path:
                if number in work.outputs:
                    work.drop(number)
                    del work.outputs[number]
                del work.files[number]
                if "zip" in work.result:
                    work.zip()
