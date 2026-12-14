"""Tests for the closing-keyword warning (tools/closing_keywords.py)."""

from __future__ import annotations

import contextlib
import io
import json
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))

import closing_keywords as ck  # noqa: E402


class ClosingReferences(unittest.TestCase):
    def test_every_documented_keyword_is_found(self) -> None:
        for word in ("close", "closes", "closed", "fix", "fixes", "fixed",
                     "resolve", "resolves", "resolved", "Closes", "FIXES"):
            with self.subTest(word=word):
                self.assertEqual(ck.closing_references(f"{word} #12"), [f"{word} #12"])

    def test_a_colon_and_other_reference_forms_are_found(self) -> None:
        text = ("Closes: #1\nfixes owner/repo#2\n"
                "resolves https://github.com/owner/repo/issues/3")
        self.assertEqual(ck.closing_references(text),
                         ["Closes #1", "fixes owner/repo#2",
                          "resolves https://github.com/owner/repo/issues/3"])

    def test_references_that_close_nothing_are_ignored(self) -> None:
        for text in ("Refs #12", "Related to #12", "Closes #", "prefix #12",
                     "fixture #12", "hotfix #12", "unresolved #12", "the fix is in #12"):
            with self.subTest(text=text):
                self.assertEqual(ck.closing_references(text), [])


class Findings(unittest.TestCase):
    def test_a_release_pull_request_warns_for_its_body_and_commits(self) -> None:
        found = ck.findings("release/v1.1.3", "Closes #7",
                            [("abcdef1234", "Fix it\n\nFixes #8"), ("1234567aaa", "Refs #9")])
        self.assertEqual(len(found), 2)
        self.assertIn("the pull request description says 'Closes #7'", found[0])
        self.assertIn("commit abcdef1 says 'Fixes #8'", found[1])
        self.assertIn("Refs #N", found[0])
        self.assertNotIn("reaches main", found[0])
        self.assertIn("when the release reaches main", found[1])

    def test_a_pull_request_into_main_is_not_checked(self) -> None:
        self.assertEqual(ck.findings("main", "Closes #7", [("abc", "Fixes #8")]), [])


class Main(unittest.TestCase):
    def run_main(self, base: str, body: str, commits: list[dict[str, str]] | None) -> tuple[int, str]:
        with tempfile.TemporaryDirectory() as tmp:
            event = Path(tmp) / "event.json"
            event.write_text(json.dumps({"pull_request": {"base": {"ref": base}, "body": body}}),
                             encoding="utf-8")
            argv = ["--event", str(event)]
            if commits is not None:
                lines = Path(tmp) / "commits.jsonl"
                lines.write_text("".join(json.dumps(c) + "\n" for c in commits), encoding="utf-8")
                argv += ["--commits", str(lines)]
            out = io.StringIO()
            with contextlib.redirect_stdout(out):
                code = ck.main(argv)
        return code, out.getvalue()

    def test_warnings_are_annotations_and_the_exit_code_is_zero(self) -> None:
        code, out = self.run_main("release/v1.1.3", "Closes #7",
                                  [{"sha": "abcdef1234", "message": "Resolves #8"}])
        self.assertEqual(code, 0)
        self.assertEqual(out.count("::warning title=Closing keyword::"), 2)

    def test_a_clean_pull_request_says_so(self) -> None:
        code, out = self.run_main("release/v1.1.3", "Refs #7", None)
        self.assertEqual(code, 0)
        self.assertIn("ok   no closing keyword", out)
        self.assertNotIn("::warning", out)

    def test_a_null_body_is_accepted(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            event = Path(tmp) / "event.json"
            event.write_text(json.dumps({"pull_request": {"base": {"ref": "release/v1"}, "body": None}}),
                             encoding="utf-8")
            with contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(ck.main(["--event", str(event)]), 0)


if __name__ == "__main__":
    unittest.main()
