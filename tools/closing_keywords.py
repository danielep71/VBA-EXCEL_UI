#!/usr/bin/env python3
"""
Warn when a pull request into a release branch uses an issue-closing keyword.

GitHub closes an issue from a closing keyword (close, fix or resolve, in any of
their forms, followed by an issue reference) only when the pull request or the
commit reaches the default branch. Pull requests here merge into
release/vX.Y.Z, so a keyword there closes nothing at the merge: the issue stays
open until I close it by hand. A keyword in a commit message also travels with
the commit and closes the issue later, unannounced, when the release reaches
main. Release pull requests and their commits therefore cite issues with
"Refs #N".

The check reads the pull_request event GitHub wrote for the run and, when
given, the pull request's commits as JSON lines of {"sha", "message"}. It
prints one GitHub warning annotation per closing reference and always exits 0:
it informs the author and blocks nothing. It makes no network request; the
workflow that runs it lists the commits.

usage:
  closing_keywords.py --event EVENT.json [--commits COMMITS.jsonl]
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

# The keywords GitHub documents for linking a pull request to an issue, each
# followed by an optional colon and a same-repository, cross-repository or URL
# reference.
KEYWORD_RE = re.compile(
    r"(?<![\w-])(?P<keyword>close[sd]?|fix(?:e[sd])?|resolve[sd]?)\s*:?\s+"
    r"(?P<ref>(?:[\w.-]+/[\w.-]+)?#\d+|https://github\.com/[\w.-]+/[\w.-]+/issues/\d+)",
    re.IGNORECASE,
)

RELEASE_PREFIX = "release/"


def closing_references(text: str) -> list[str]:
    """Return every closing reference in text, as 'keyword reference'."""
    return [f"{m.group('keyword')} {m.group('ref')}" for m in KEYWORD_RE.finditer(text or "")]


def findings(base_ref: str, body: str, commits: list[tuple[str, str]]) -> list[str]:
    """Return one message per closing reference, or none when base_ref is not a release."""
    if not base_ref.startswith(RELEASE_PREFIX):
        return []
    advice = "Use 'Refs #N' and close the issue by hand after the merge."
    # GitHub reads a description only for the pull request's own base, so a
    # description keyword is simply ignored; a commit keyword travels with the
    # commit and closes the issue when the release merges into main.
    found = [
        f"the pull request description says '{ref}'; a merge into {base_ref} "
        f"closes no issue. {advice}"
        for ref in closing_references(body)
    ]
    for sha, message in commits:
        found += [
            f"commit {sha[:7]} says '{ref}'; a merge into {base_ref} closes no "
            f"issue, and the keyword would close it later, when the release "
            f"reaches main. {advice}"
            for ref in closing_references(message)
        ]
    return found


def read_commits(path: Path) -> list[tuple[str, str]]:
    """Read JSON lines of {"sha", "message"} written by the workflow."""
    commits: list[tuple[str, str]] = []
    for line in path.read_text(encoding="utf-8").splitlines():
        if line.strip():
            item = json.loads(line)
            commits.append((str(item["sha"]), str(item["message"])))
    return commits


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Warn on issue-closing keywords in a pull request into a release branch.")
    parser.add_argument("--event", type=Path, required=True,
                        help="the pull_request event JSON (GITHUB_EVENT_PATH)")
    parser.add_argument("--commits", type=Path,
                        help="the pull request's commits as JSON lines of sha and message")
    args = parser.parse_args(argv)

    event = json.loads(args.event.read_text(encoding="utf-8"))
    pull = event.get("pull_request") or {}
    base_ref = str((pull.get("base") or {}).get("ref") or "")
    body = str(pull.get("body") or "")
    commits = read_commits(args.commits) if args.commits else []

    messages = findings(base_ref, body, commits)
    for message in messages:
        print(f"::warning title=Closing keyword::{message}")
    if not messages:
        print(f"ok   no closing keyword in a pull request into {base_ref or '(no base)'}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
