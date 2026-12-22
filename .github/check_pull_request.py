"""Does a pull request follow the rules in CONTRIBUTING.md? Run by .github/workflows/pull-request.yml.

It reads the pull request as it is now, not as it was when the run was asked for, so running it again gives a fresh answer.
"""

from __future__ import annotations

import json
import os
import re
import sys
import urllib.request

STEPS = ("Reviewed", "Tested", "Documented", "Clean")
# Work here is signed by people. A tool gets no line of its own.
TOOL_MAIL = r"(?:noreply@|[^<>\s]*\[bot\])"
TOOL_CREDIT = re.compile(rf"^\W*(?:generated with\b|assisted-by:|co-authored-by:.*<{TOOL_MAIL})", re.I | re.M)


def problems(body: str | None, head: str, commits: list[str], authors: list[str] = ()) -> list[str]:
    """What is wrong, in words. Nothing means the rules are followed."""
    body = re.sub(r"<!--.*?-->", "", (body or "").replace("\r", ""), flags=re.S)
    out = []
    what = re.search(r"^## What changes\s*\n(.*?)(?=^## |\Z)", body, re.M | re.S)
    if not what or not what.group(1).strip():
        out.append('"What changes" is empty.')
    for step in STEPS:
        if not re.search(rf"^\s*[-*] \[x\] \**{step}\b", body, re.M | re.I):
            out.append(f'"{step}" is not ticked.')
    checked = re.search(r"^Checked commit:\s*`?([0-9a-f]{7,40})\b", body, re.M)
    if not checked:
        out.append('"Checked commit:" names no commit.')
    elif not head.startswith(checked.group(1)):
        out.append(f"The checks were done on {checked.group(1)[:7]}, and the newest commit is {head[:7]}. Check that one too, then change the line.")
    out += [f"A commit is signed by a tool: {mail}." for mail in sorted(set(authors)) if re.match(TOOL_MAIL, mail, re.I)]
    for place, text in [("The description", body), *((f'The commit "{message.splitlines()[0]}"', message) for message in commits if message)]:
        if TOOL_CREDIT.search(text):
            out.append(f"{place} credits a tool. Take that line out.")
    return out


def _get(path: str):
    request = urllib.request.Request(f"{os.environ['GITHUB_API_URL']}/repos/{os.environ['GITHUB_REPOSITORY']}/pulls/{os.environ['PULL_REQUEST']}{path}")
    request.add_header("Authorization", f"Bearer {os.environ['GITHUB_TOKEN']}")
    with urllib.request.urlopen(request, timeout=30) as answer:
        return json.load(answer)


def main() -> int:
    pull = _get("")
    commits = [row["commit"] for page in (1, 2, 3) for row in _get(f"/commits?per_page=100&page={page}")]
    authors = [commit["author"]["email"] for commit in commits]
    found = problems(pull["body"], pull["head"]["sha"], [commit["message"] for commit in commits], authors)
    if len(commits) < pull["commits"]:  # GitHub lists 250 at most
        found.append(f"Only {len(commits)} of {pull['commits']} commits can be read. Split the pull request.")
    for problem in found:
        print(f"::error::{problem}")
    print("See CONTRIBUTING.md." if found else "The pull request follows the rules.")
    return 1 if found else 0


if __name__ == "__main__":
    sys.exit(main())
