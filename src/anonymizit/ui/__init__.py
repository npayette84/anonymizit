"""A page in the browser that does the work of the command. The page and its server are on the same computer, and nothing leaves it."""

from __future__ import annotations

import argparse
import signal
import sys
import webbrowser

from ..batch import tidy_when_stopped


def main(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(prog="anonymizit ui", description="Open a page in your browser to anonymize files and folders. Everything stays on this computer.")
    parser.add_argument("--port", type=int, default=0, help="the port of the page (default: any free one)")
    parser.add_argument("--no-browser", action="store_true", help="only show the address")
    parser.add_argument("--no-models", action="store_true", help="use your list and fixed patterns only")
    args = parser.parse_args(argv)
    from .server import Server

    try:
        server = Server(args.port, models=not args.no_models)
    except (OSError, OverflowError) as error:
        print(f"anonymizit: the page cannot start. {error}", file=sys.stderr)
        return 2
    with tidy_when_stopped(), server:
        print(f"Anonymizit is open at {server.address}\nOnly this computer can reach it. Press Ctrl+C here to stop.", flush=True)
        if not args.no_browser:
            webbrowser.open(server.address_once)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            signal.signal(signal.SIGINT, signal.SIG_IGN)  # a second one would leave copies behind
            print()
    return 0
