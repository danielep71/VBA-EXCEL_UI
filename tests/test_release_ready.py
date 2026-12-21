"""Tests for release.py ready and the asset declarations of verify-published.

Every repository here is a temporary Git repository and every GitHub response
is a fixture, so no test needs the network or this repository's history.
"""

from __future__ import annotations

import contextlib
import io
import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))

import release  # noqa: E402
import wiki_badges  # noqa: E402

GIT_ENV = dict(os.environ, GIT_CONFIG_NOSYSTEM="1", GIT_CONFIG_GLOBAL=os.devnull,
               GIT_AUTHOR_NAME="Test", GIT_AUTHOR_EMAIL=release.OWNER_EMAIL,
               GIT_COMMITTER_NAME="Test", GIT_COMMITTER_EMAIL="test@example.invalid")
for _name in ("GIT_DIR", "GIT_WORK_TREE", "GIT_INDEX_FILE", "GIT_COMMON_DIR"):
    GIT_ENV.pop(_name, None)

REPOSITORY = "example-org/sample-project"
TAG = "v9.9.9"
CHANGELOG = "# Changelog\n\n## [Unreleased]\n\n## [9.9.9] - 2026-01-02\n\n- A change.\n"
RULES: list[dict[str, Any]] = [
    {"type": "pull_request",
     "parameters": {"dismiss_stale_reviews_on_push": True, "required_review_thread_resolution": True}},
    {"type": "required_status_checks",
     "parameters": {"strict_required_status_checks_policy": True,
                    "required_status_checks": [{"context": release.REQUIRED_CHECK}]}},
]


def git(root: Path, *args: str) -> str:
    return subprocess.run(["git", *args], cwd=root, env=GIT_ENV, check=True,
                          capture_output=True, text=True).stdout.strip()


def codex_comment(sha: str, status: str = "completed", unresolved: bool = False,
                  updated: str = "2026-01-02T10:00:00Z", login: str = release.CODEX_LOGIN) -> dict[str, Any]:
    state = {"code_review": {"commit_sha": sha, "has_unresolved_findings": unresolved, "status": status}}
    return {"user": {"login": login}, "updated_at": updated,
            "body": f"Summary\n<!-- codex-review-state:v1 {json.dumps(state)} -->\n"}


class FakeApi:
    """Serves every endpoint release.py ready reads, from fixtures a test can change."""

    def __init__(self, merge: str, head: str) -> None:
        self.pulls = [{"number": 12, "merge_commit_sha": merge, "merged_at": "2026-01-02T11:00:00Z",
                       "base": {"ref": "main"}, "head": {"sha": head}}]
        self.comments = [codex_comment(head)]
        self.rules: list[dict[str, Any]] = RULES
        self.milestones = [{"number": 7, "title": "v9.9.9 - Next"}, {"number": 8, "title": "v9.9.10 - Later"}]
        self.milestone_items: list[dict[str, Any]] = []
        self.p1: list[dict[str, Any]] = []
        self.alerts: dict[str, Any] = {"code-scanning": [], "dependabot": [], "secret-scanning": []}
        self.checks = [{"name": release.REQUIRED_CHECK, "head_sha": merge, "status": "completed",
                        "conclusion": "success", "app": {"slug": release.CHECK_APP}},
                       {"name": "CodeQL", "status": "completed", "conclusion": "success",
                        "app": {"slug": "github-advanced-security"}},
                       {"name": "Analyze", "status": "completed", "conclusion": "skipped",
                        "app": {"slug": "github-actions"}}]
        self.main_runs: dict[str, dict[str, Any] | None] = {}

    def get_json(self, path: str) -> Any:
        prefix = f"/repos/{REPOSITORY}"
        assert path.startswith(prefix), path
        path = path[len(prefix):]
        first = path.endswith("page=1")
        if "/check-runs?" in path:
            return {"total_count": len(self.checks), "check_runs": self.checks}
        if path.endswith("/pulls") and path.startswith("/commits/"):
            return self.pulls
        if path.startswith("/issues/12/comments?"):
            return self.comments if first else []
        if path == "/rules/branches/main":
            return self.rules
        if path.startswith("/milestones?state=open&"):
            return self.milestones if first else []
        if path.startswith("/issues?milestone=7&state=open&"):
            return self.milestone_items if first else []
        if path.startswith("/issues?labels=P1&state=open&"):
            return self.p1 if first else []
        if path.startswith("/actions/workflows/"):
            workflow = path.split("/actions/workflows/", 1)[1].split("/", 1)[0]
            run = self.main_runs.get(workflow, {"conclusion": "success", "event": "schedule"})
            fork = {"conclusion": "failure", "event": "pull_request", "head_repository": {"full_name": "a/fork"}}
            own = [] if run is None else [{"head_repository": {"full_name": REPOSITORY}, **run}]
            return {"workflow_runs": [fork, *own]}
        for name, alerts in self.alerts.items():
            if path.startswith(f"/{name}/alerts?state=open&"):
                if isinstance(alerts, int):
                    raise release.NotFound(path)
                return alerts if first or name == "dependabot" else []
        raise release.NotFound(path)

    def download(self, url: str) -> bytes:
        raise AssertionError("ready downloads nothing")


class Ready(unittest.TestCase):
    """A tag on the merge commit of a reviewed pull request, and a Wiki that tracks it."""

    def setUp(self) -> None:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name) / "repository"
        self.root.mkdir()
        git(self.root, "init", "-q", "-b", "main")
        self.commit({"VERSION": "9.9.8\n", "CHANGELOG.md": CHANGELOG.replace("9.9.9", "9.9.8")})
        git(self.root, "tag", "-a", "v9.9.8", "-m", "v9.9.8")
        git(self.root, "checkout", "-q", "-b", "work")
        self.head = self.commit({"VERSION": "9.9.9\n", "CHANGELOG.md": CHANGELOG})
        git(self.root, "checkout", "-q", "main")
        git(self.root, "merge", "-q", "--no-ff", "-m", "Merge pull request #12", "work")
        self.merge = git(self.root, "rev-parse", "HEAD")
        git(self.root, "tag", "-a", TAG, "-m", TAG)
        self.wiki = Path(directory.name) / "wiki"
        self.wiki.mkdir()
        git(self.wiki, "init", "-q", "-b", "master")
        self.commit({"Home.md": wiki_badges._badge(TAG) + "# Home\n", "_Sidebar.md": "- [Home](Home)\n"},
                    self.wiki)
        self.api = FakeApi(self.merge, self.head)

    def commit(self, files: dict[str, str], root: Path | None = None, message: str = "change") -> str:
        where = root or self.root
        for path, text in files.items():
            target = where / path
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_text(text, encoding="utf-8")
        git(where, "add", "-A")
        git(where, "commit", "-q", "-m", message)
        return git(where, "rev-parse", "HEAD")

    def findings(self, allowed: set[int] | None = None) -> list[str]:
        found, _ = release.ready(self.root, TAG, "main", self.api, REPOSITORY, self.wiki, allowed or set())
        return found

    def test_ready_on_the_merge_commit_of_a_reviewed_pull_request(self) -> None:
        found, names = release.ready(self.root, TAG, "main", self.api, REPOSITORY, self.wiki, set())
        self.assertEqual(found, [])
        self.assertEqual(names["tagged"], self.merge)
        self.assertEqual(names["pull request"], f"#12 at {self.head}")
        self.assertEqual(names["previous tag"], "v9.9.8")
        self.assertEqual(names["Wiki"], git(self.wiki, "rev-parse", "HEAD"))

    def test_the_tag_must_name_the_merge_commit_with_the_head_tree(self) -> None:
        self.api.pulls = []
        self.assertIn("is not the merge commit of a pull request into main", self.findings()[0])
        self.api.pulls = [{"number": 12, "merge_commit_sha": self.merge, "merged_at": "x",
                           "base": {"ref": "release"}, "head": {"sha": self.head}}]
        self.assertIn("is not the merge commit", self.findings()[0])
        later = self.commit({"README.md": "after review\n"})
        self.api.pulls = [{"number": 12, "merge_commit_sha": self.merge, "merged_at": "x",
                           "base": {"ref": "main"}, "head": {"sha": later}}]
        self.api.comments = [codex_comment(later)]
        self.assertEqual(self.findings(), [f"{self.merge} does not carry the tree of the head {later} of #12"])

    def test_the_latest_codex_review_must_have_completed_on_the_head(self) -> None:
        cases = {"is stale": [codex_comment(self.merge)],
                 "has not completed": [codex_comment(self.head, "in_progress")],
                 "unresolved findings": [codex_comment(self.head, unresolved=True)],
                 "has no Codex review state": [codex_comment(self.head, login="someone-else"),
                                               {"user": {"login": release.CODEX_LOGIN},
                                                "body": "<!-- codex-review-state:v1 {bad} -->"}]}
        for expected, comments in cases.items():
            with self.subTest(expected):
                self.api.comments = comments
                found = self.findings()
                self.assertEqual(len(found), 1, found)
                self.assertIn(expected, found[0])
        self.api.comments = [codex_comment(self.head, updated="2026-01-02T10:00:00Z"),
                             codex_comment(self.merge, updated="2026-01-02T12:00:00Z")]
        self.assertIn("is stale", self.findings()[0])

    def test_weakened_rules(self) -> None:
        self.api.rules = [{"type": "required_status_checks",
                           "parameters": {"strict_required_status_checks_policy": False,
                                          "required_status_checks": [{"context": release.REQUIRED_CHECK}]}}]
        self.assertEqual(len(self.findings()), 3)

    def test_milestone_and_p1_issues(self) -> None:
        self.api.milestone_items = [{"number": 42, "title": "Unfinished"},
                                    {"number": 43, "title": "Attest", "pull_request": {}}]
        self.api.p1 = [{"number": 50, "title": "Wrong window"}, {"number": 51, "title": "A PR", "pull_request": {}}]
        self.assertEqual(self.findings(), [
            "issue #42 is still open in milestone 'v9.9.9 - Next': Unfinished",
            "pull request #43 is still open in milestone 'v9.9.9 - Next': Attest",
            "P1 issue #50 is open: Wrong window"])
        self.api.p1 = []
        self.assertEqual(self.findings({42, 43}), [])
        self.api.milestones = []
        self.assertEqual(self.findings(), ["no open milestone is titled v9.9.9"])
        self.api.milestones = [{"number": 7, "title": "v9.9.9"}, {"number": 9, "title": "v9.9.9 - Next"}]
        self.assertEqual(self.findings(), ["2 open milestones match v9.9.9: 'v9.9.9', 'v9.9.9 - Next'"])

    def test_severe_or_unreadable_alerts_block(self) -> None:
        self.api.alerts = {
            "code-scanning": [
                {"number": 1, "html_url": "u1", "tool": {"name": "CodeQL"},
                 "rule": {"id": "py/x", "severity": "warning", "security_severity_level": "high"}},
                {"number": 2, "tool": {"name": "Scorecard"}, "rule": {"id": "Pinned", "severity": "error"}},
                {"number": 3, "tool": {"name": "CodeQL"},
                 "rule": {"id": "py/y", "severity": "error", "security_severity_level": "medium"}}],
            "dependabot": [{"number": 5, "dependency": {"package": {"name": "ruff"}},
                            "security_advisory": {"severity": "critical", "ghsa_id": "GHSA-1"}},
                           {"number": 6, "security_advisory": {"severity": "low"}}],
            "secret-scanning": 403}
        found = self.findings()
        self.assertEqual(found[:3], ["open code scanning alert #1 (high): CodeQL py/x u1",
                                     "open code scanning alert #2 (error): Scorecard Pinned",
                                     "open Dependabot alert #5 (critical): ruff GHSA-1"])
        self.assertIn("the secret scanning alerts cannot be read", found[3])
        self.assertEqual(len(found), 4)

    def test_every_check_on_the_tag_and_on_main_must_pass(self) -> None:
        self.api.checks += [{"name": "Lint", "status": "completed", "conclusion": "failure",
                             "html_url": "c1", "app": {"slug": "github-actions"}},
                            {"name": "Slow", "status": "in_progress", "app": {"slug": "github-actions"}}]
        self.api.main_runs = {"external-links.yml": {"conclusion": "failure", "event": "schedule",
                                                     "created_at": "2026-12-14", "html_url": "r1"},
                              "scorecard.yml": None}
        self.assertEqual(self.findings(), [
            f"check run 'Lint' concluded failure on {self.merge} c1",
            f"check run 'Slow' on {self.merge} is still in_progress",
            "the latest run of external-links.yml on main (schedule, 2026-12-14) concluded failure r1",
            "scorecard.yml has no completed run on main"])

    def test_commits_since_the_previous_tag_must_be_mine_or_a_bot(self) -> None:
        def commit_as(email: str, message: str = "change", name: str = "Someone") -> str:
            log = self.root / "log.md"
            log.write_text((log.read_text(encoding="utf-8") if log.exists() else "") + email + "\n",
                           encoding="utf-8")
            git(self.root, "add", "-A")
            env = {k: v for k, v in GIT_ENV.items() if not k.startswith("GIT_AUTHOR")}
            subprocess.run(["git", "commit", "-q", f"--author={name} <{email}>", "-m", message],
                           cwd=self.root, check=True, env=env)
            return git(self.root, "rev-parse", "HEAD")

        private = commit_as("someone@example.invalid")
        other = commit_as("123+other@users.noreply.github.com", name="Other")
        commit_as("49699333+dependabot[bot]@users.noreply.github.com", name="dependabot[bot]")
        assisted = commit_as(release.OWNER_EMAIL, "c\n\nCo-Authored-By: A <noreply@anthropic.com>")
        copilot = commit_as(release.OWNER_EMAIL, "c\n\nCo-authored-by: C <175728472+Copilot@users.noreply.github.com>")
        human = commit_as(release.OWNER_EMAIL, "c\n\nCo-Authored-By: Claude Martin <1+cm@users.noreply.github.com>")
        found, previous = release.author_findings(self.root, "v9.9.10", human)
        self.assertEqual(previous, TAG)
        self.assertEqual(found, [
            f"commit {copilot[:12]} has a Co-Authored-By trailer that credits an assistant",
            f"commit {assisted[:12]} has a Co-Authored-By trailer that credits an assistant",
            f"commit {other[:12]} is authored by Other with 123+other@users.noreply.github.com",
            f"commit {private[:12]} is authored by Someone with an address that is not a GitHub noreply address"])
        self.assertNotIn("someone@example.invalid", " ".join(found))
        shallow = self.root.parent / "shallow"
        git(self.root.parent, "clone", "-q", "--depth", "1", self.root.as_uri(), str(shallow))
        found, previous = release.author_findings(shallow, TAG, "HEAD")
        self.assertIsNone(previous)
        self.assertIn("the clone is shallow", found[0])

    def test_the_wiki_must_be_clean_committed_and_current(self) -> None:
        (self.wiki / "Draft.md").write_text(wiki_badges._badge(TAG), encoding="utf-8")
        self.assertIn("uncommitted changes", self.findings()[0])
        self.commit({"Draft.md": wiki_badges._badge("v9.9.8")}, self.wiki)
        found = self.findings()
        self.assertTrue(found and all(finding.startswith("Wiki:") for finding in found), found)
        copy = self.root.parent / "copy"
        copy.mkdir()
        (copy / "Home.md").write_text(wiki_badges._badge(TAG), encoding="utf-8")
        found, revision = release.wiki_findings(copy, "9.9.9")
        self.assertIsNone(revision)
        self.assertTrue(any("cannot be read" in finding for finding in found), found)
        found, _ = release.wiki_findings(self.root.parent / "absent", "9.9.9")
        self.assertIn("does not exist", found[0])

    def test_command_line(self) -> None:
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            status = release.main(["--root", str(self.root), "ready", TAG, "--repository", REPOSITORY,
                                   "--wiki", str(self.wiki), "--main-ref", "main", "--allow-open", "42"],
                                  api=self.api)
        self.assertEqual(status, 0, out.getvalue())
        self.assertIn("allowed open: #42", out.getvalue())
        self.assertTrue(out.getvalue().rstrip().endswith("RESULT: READY"))


class DeclaredAssets(unittest.TestCase):
    def test_evidence_folder_and_asset_files(self) -> None:
        with tempfile.TemporaryDirectory() as name:
            folder = Path(name)
            evidence = folder / "evidence"
            evidence.mkdir()
            (evidence / "a.json").write_bytes(b"a")
            sums = evidence / f"X-evidence-{release.SUMS}.txt"
            sums.write_text(release.render_sums({"a.json": release.sha256_bytes(b"a")}), encoding="utf-8")
            workbook = folder / "Book.xlsm"
            workbook.write_bytes(b"book")
            declared = release.declared_assets([("x.txt", "0" * 64)], [workbook], evidence)
            self.assertEqual(declared, [("x.txt", "0" * 64), ("Book.xlsm", release.sha256_bytes(b"book")),
                                        (sums.name, release.sha256_bytes(sums.read_bytes())),
                                        ("a.json", release.sha256_bytes(b"a"))])
            (evidence / f"Y-evidence-{release.SUMS}.txt").write_text("", encoding="utf-8")
            with self.assertRaises(release.ReleaseError):
                release.declared_assets([], [], evidence)


if __name__ == "__main__":
    unittest.main()
