"""Tests for the release-readiness check (tools/release_readiness.py).

Every repository here is a temporary Git repository and every GitHub response
is a fixture, so no test needs the network or this repository's history. The
fixtures demonstrate the three failures the check exists for: a stale review,
an unresolved thread and a stale certification.
"""

from __future__ import annotations

import base64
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
import release_readiness as readiness  # noqa: E402
import wiki_badges  # noqa: E402

GIT_ENV = dict(os.environ, GIT_CONFIG_NOSYSTEM="1", GIT_CONFIG_GLOBAL=os.devnull,
               GIT_AUTHOR_NAME="Test", GIT_AUTHOR_EMAIL=readiness.OWNER_EMAIL,
               GIT_COMMITTER_NAME="Test", GIT_COMMITTER_EMAIL="test@example.invalid")
for _name in ("GIT_DIR", "GIT_WORK_TREE", "GIT_INDEX_FILE", "GIT_COMMON_DIR"):
    GIT_ENV.pop(_name, None)

REPOSITORY = "example-org/sample-project"
NUMBER = 12

RULES: list[dict[str, Any]] = [
    {"type": "pull_request",
     "parameters": {"required_approving_review_count": 0, "dismiss_stale_reviews_on_push": True,
                    "require_last_push_approval": False, "required_review_thread_resolution": True}},
    {"type": "required_status_checks",
     "parameters": {"strict_required_status_checks_policy": True,
                    "required_status_checks": [{"context": release.REQUIRED_CHECK}]}},
]


def git(root: Path, *args: str) -> str:
    return subprocess.run(["git", *args], cwd=root, env=GIT_ENV, check=True,
                          capture_output=True, text=True).stdout.strip()


def codex_comment(sha: str, status: str = "completed", unresolved: bool = False,
                  updated: str = "2026-01-02T10:00:00Z", login: str = readiness.CODEX_LOGIN) -> dict[str, Any]:
    state = {"code_review": {"commit_sha": sha, "has_any_findings": unresolved,
                             "has_unresolved_findings": unresolved, "status": status},
             "security_review": {"commit_sha": None, "status": None}}
    return {"user": {"login": login}, "updated_at": updated,
            "body": f"Summary\n<!-- codex-review-state:v1 {json.dumps(state)} -->\n"}


def check_run(sha: str, conclusion: str = "success") -> dict[str, Any]:
    return {"name": release.REQUIRED_CHECK, "head_sha": sha, "status": "completed",
            "conclusion": conclusion, "app": {"slug": release.CHECK_APP}}


class FakeApi:
    """Serves a pull request, its comments, check runs, rules and threads."""

    def __init__(self, head: str, comments: list[dict[str, Any]],
                 threads: list[list[dict[str, Any]]]) -> None:
        self.head = head
        self.comments = comments
        self.thread_pages = threads
        self.paths: list[str] = []
        self.cursors: list[Any] = []
        self.pushed: str | None = None
        self.milestone_items: list[dict[str, Any]] = []
        self.p1: list[dict[str, Any]] = []
        self.main_runs: dict[str, dict[str, Any] | None] = {}
        self.alerts: dict[str, list[dict[str, Any]]] = {"code-scanning": [], "dependabot": [],
                                                        "secret-scanning": []}

    def get_json(self, path: str) -> Any:
        self.paths.append(path)
        if path == f"/repos/{REPOSITORY}/pulls/{NUMBER}":
            return {"state": "open", "merged": False, "merge_commit_sha": "f" * 40,
                    "head": {"sha": self.head, "ref": "release/v9.9.9"}, "base": {"ref": "main"}}
        if path.startswith(f"/repos/{REPOSITORY}/issues/{NUMBER}/comments?"):
            if self.pushed is not None:
                self.head = self.pushed
            page = int(path.rsplit("page=", 1)[1])
            return self.comments[(page - 1) * readiness.PAGE:page * readiness.PAGE]
        if path.startswith(f"/repos/{REPOSITORY}/commits/") and "/check-runs?" in path:
            sha = path.split("/commits/", 1)[1].split("/", 1)[0]
            return {"total_count": 1, "check_runs": [check_run(sha)]}
        if path == f"/repos/{REPOSITORY}/rules/branches/main":
            return RULES
        if path == f"/repos/{REPOSITORY}/contents/VERSION?ref={self.head}":
            return {"encoding": "base64", "content": base64.b64encode(b"9.9.9\n").decode("ascii")}
        if path.startswith(f"/repos/{REPOSITORY}/milestones?state=open&"):
            return [] if not path.endswith("page=1") else [
                {"number": 7, "title": "v9.9.9 - Next"}, {"number": 8, "title": "v9.9.10 - Later"}]
        if path.startswith(f"/repos/{REPOSITORY}/issues?milestone=7&state=open&"):
            return [] if not path.endswith("page=1") else self.milestone_items
        if path.startswith(f"/repos/{REPOSITORY}/issues?labels=P1&state=open&"):
            return [] if not path.endswith("page=1") else self.p1
        if path.startswith(f"/repos/{REPOSITORY}/actions/workflows/"):
            workflow = path.split("/actions/workflows/", 1)[1].split("/", 1)[0]
            run = self.main_runs.get(workflow, {"conclusion": "success", "event": "schedule"})
            own = {"head_repository": {"full_name": REPOSITORY}}
            fork_pr = {"conclusion": "success", "event": "pull_request",
                       "head_repository": {"full_name": "someone/fork"}}
            return {"workflow_runs": [fork_pr] + ([] if run is None else [{**own, **run}])}
        for name, alerts in self.alerts.items():
            if name == "dependabot" and path == f"/repos/{REPOSITORY}/dependabot/alerts?state=open&per_page=100":
                return alerts
            if name != "dependabot" and path.startswith(f"/repos/{REPOSITORY}/{name}/alerts?state=open&"):
                return [] if not path.endswith("page=1") else alerts
        raise release.NotFound(path)

    def graphql(self, query: str, variables: dict[str, Any]) -> Any:
        self.cursors.append(variables["after"])
        index = 0 if variables["after"] is None else int(variables["after"])
        nodes = self.thread_pages[index]
        more = index + 1 < len(self.thread_pages)
        return {"repository": {"pullRequest": {"reviewThreads": {
            "pageInfo": {"hasNextPage": more, "endCursor": str(index + 1) if more else None},
            "nodes": nodes}}}}


class Readiness(unittest.TestCase):
    """A repository with a certified commit and a later head."""

    def setUp(self) -> None:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name) / "repository"
        self.root.mkdir()
        git(self.root, "init", "-q", "-b", "main")
        self.certified = self.commit({"src/M_A.bas": "Option Explicit\r\n", "README.md": "one\n",
                                      "VERSION": "9.9.9\n"})
        self.head = self.commit({"README.md": "two\n", "docs/NOTES.md": "notes\n"})
        self.wiki = Path(directory.name) / "wiki"
        self.wiki.mkdir()
        git(self.wiki, "init", "-q", "-b", "master")
        self.wiki_revision = self.commit({"Home.md": wiki_badges._badge("v9.9.9") + "# Home\n",
                                          "_Sidebar.md": "- [Home](Home)\n"}, self.wiki)

    def commit(self, files: dict[str, str], root: Path | None = None) -> str:
        where = root or self.root
        for path, text in files.items():
            target = where / path
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_text(text, encoding="utf-8")
        git(where, "add", "-A")
        git(where, "commit", "-q", "-m", "change")
        return git(where, "rev-parse", "HEAD")

    def data(self, **changes: Any) -> dict[str, Any]:
        data: dict[str, Any] = {
            "schema": readiness.SNAPSHOT_SCHEMA, "repository": REPOSITORY, "pull_request": NUMBER,
            "captured_at": "2026-01-02T11:00:00Z", "state": "open", "merged": False, "head_sha": self.head,
            "head_ref": "release/v9.9.9", "base_ref": "main",
            "codex": readiness.codex_states([codex_comment(self.head)]),
            "threads": [{"resolved": True, "outdated": False, "path": "src/M_A.bas", "line": 3}],
            "check_runs": [check_run(self.head)], "rules": RULES,
            "version": "9.9.9", "closes": [41],
            "milestone": {"milestones": [{"number": 7, "title": "v9.9.9 - Next"}],
                          "open_items": [{"number": 41, "title": "Release v9.9.9", "pull_request": False}]},
            "p1_open": [],
            "security_alerts": {source: {"error": None, "alerts": []} for source in readiness.ALERT_SOURCES},
            "head_checks": [{"name": release.REQUIRED_CHECK, "app": release.CHECK_APP,
                             "status": "completed", "conclusion": "success"},
                            {"name": "CodeQL", "app": "github-advanced-security",
                             "status": "completed", "conclusion": "success"},
                            {"name": "Analyze (${{ matrix.language }})", "app": "github-actions",
                             "status": "completed", "conclusion": "skipped"}],
            "main_runs": {workflow: {"conclusion": "success", "event": "schedule"}
                          for workflow in readiness.MAIN_WORKFLOWS},
        }
        data.update(changes)
        return data

    def findings(self, data: dict[str, Any], certified: str | None = None,
                 tag_candidate: str | None = None, wiki_revision: str | None = None,
                 allowed: set[int] | None = None) -> list[str]:
        found, _ = readiness.evaluate(self.root, data, certified or self.certified, tag_candidate,
                                      self.wiki, wiki_revision or self.wiki_revision, allowed)
        return found

    def test_open_milestone_items_block_unless_closed_or_allowed(self) -> None:
        items = [{"number": 41, "title": "Release v9.9.9", "pull_request": False},
                 {"number": 42, "title": "Unfinished work", "pull_request": False},
                 {"number": 43, "title": "Attest the release", "pull_request": False},
                 {"number": NUMBER, "title": "The release pull request", "pull_request": True}]
        data = self.data(milestone={"milestones": [{"number": 7, "title": "v9.9.9 - Next"}], "open_items": items})
        self.assertEqual(self.findings(data), [
            "issue #42 is still open in milestone 'v9.9.9 - Next': Unfinished work",
            "issue #43 is still open in milestone 'v9.9.9 - Next': Attest the release"])
        self.assertEqual(self.findings(data, allowed={42, 43}), [])

    def test_a_missing_or_ambiguous_milestone_blocks(self) -> None:
        found = self.findings(self.data(milestone={"milestones": [], "open_items": []}))
        self.assertEqual(found, ["no open milestone is titled v9.9.9"])
        two = [{"number": 7, "title": "v9.9.9 - Next"}, {"number": 9, "title": "v9.9.9"}]
        found = self.findings(self.data(milestone={"milestones": two, "open_items": []}))
        self.assertEqual(found, ["2 open milestones match v9.9.9: 'v9.9.9 - Next', 'v9.9.9'"])

    def alerts(self, **sources: Any) -> dict[str, Any]:
        recorded: dict[str, Any] = {source: {"error": None, "alerts": []} for source in readiness.ALERT_SOURCES}
        recorded.update(sources)
        return recorded

    def test_severe_open_alerts_block(self) -> None:
        code = [readiness.alert_brief("code scanning", {
                    "number": 1, "html_url": "u1", "tool": {"name": "CodeQL"},
                    "rule": {"id": "py/x", "severity": "warning", "security_severity_level": "high"}}),
                readiness.alert_brief("code scanning", {
                    "number": 2, "tool": {"name": "Scorecard"}, "rule": {"id": "PinnedDeps", "severity": "error"}}),
                readiness.alert_brief("code scanning", {
                    "number": 3, "tool": {"name": "CodeQL"},
                    "rule": {"id": "py/y", "severity": "error", "security_severity_level": "medium"}}),
                readiness.alert_brief("code scanning", {
                    "number": 4, "tool": {"name": "Scorecard"}, "rule": {"id": "Fuzzing", "severity": "warning"}})]
        dependabot = [readiness.alert_brief("Dependabot", {
                          "number": 5, "dependency": {"package": {"name": "ruff"}},
                          "security_advisory": {"severity": "critical", "ghsa_id": "GHSA-1"}}),
                      readiness.alert_brief("Dependabot", {
                          "number": 6, "dependency": {"package": {"name": "mypy"}},
                          "security_advisory": {"severity": "low", "ghsa_id": "GHSA-2"}})]
        secret = [readiness.alert_brief("secret scanning", {"number": 7, "secret_type_display_name": "Token"})]
        found = self.findings(self.data(security_alerts=self.alerts(**{
            "code scanning": {"error": None, "alerts": code},
            "Dependabot": {"error": None, "alerts": dependabot},
            "secret scanning": {"error": None, "alerts": secret}})))
        self.assertEqual(found, ["open code scanning alert #1 (high): CodeQL py/x u1",
                                 "open code scanning alert #2 (error): Scorecard PinnedDeps",
                                 "open Dependabot alert #5 (critical): ruff GHSA-1",
                                 "open secret scanning alert #7 (secret): Token"])

    def test_an_unreadable_alert_list_blocks(self) -> None:
        found = self.findings(self.data(security_alerts=self.alerts(**{
            "secret scanning": {"error": "HTTP 403", "alerts": []}})))
        self.assertEqual(len(found), 1)
        self.assertIn("the secret scanning alerts cannot be read (HTTP 403)", found[0])
        found = self.findings(self.data(security_alerts={}))
        self.assertEqual(found, [f"the {source} alerts were not read" for source in readiness.ALERT_SOURCES])

    def test_every_check_on_the_head_and_on_main_must_pass(self) -> None:
        checks = [{"name": release.REQUIRED_CHECK, "app": release.CHECK_APP,
                   "status": "completed", "conclusion": "failure"},
                  {"name": "CodeQL", "app": "github-advanced-security", "status": "completed",
                   "conclusion": "failure", "url": "c1"},
                  {"name": "Analyze (python)", "app": "github-actions", "status": "in_progress",
                   "conclusion": None},
                  {"name": "Gate", "app": "github-actions", "status": "completed", "conclusion": "neutral"}]
        runs: dict[str, Any] = {workflow: {"conclusion": "success"} for workflow in readiness.MAIN_WORKFLOWS}
        runs["external-links.yml"] = {"conclusion": "failure", "event": "schedule",
                                      "created_at": "2026-12-14T06:48:45Z", "url": "r1"}
        runs["scorecard.yml"] = None
        del runs["wiki-badges.yml"]
        found = [f for f in self.findings(self.data(head_checks=checks, main_runs=runs))
                 if "Repository and module checks" not in f]
        self.assertEqual(found, [
            "check run 'CodeQL' concluded failure on the head c1",
            "check run 'Analyze (python)' on the head is still in_progress",
            "the latest run of external-links.yml on main (schedule, 2026-12-14T06:48:45Z) concluded failure r1",
            "scorecard.yml has no completed run on main",
            "the runs of wiki-badges.yml on main were not read"])
        found = self.findings(self.data(head_checks=None, main_runs={}))
        self.assertEqual(found[0], "the check runs on the head were not read")
        self.assertEqual(len(found), 1 + len(readiness.MAIN_WORKFLOWS))

    def commit_as(self, email: str, message: str = "change", name: str = "Someone") -> str:
        (self.root / "docs").mkdir(exist_ok=True)
        log = self.root / "docs" / "log.md"
        log.write_text((log.read_text(encoding="utf-8") if log.exists() else "") + message + email + "\n",
                       encoding="utf-8")
        git(self.root, "add", "-A")
        subprocess.run(["git", "-c", f"user.name={name}", "-c", f"user.email={email}", "commit", "-q",
                        f"--author={name} <{email}>", "-m", message], cwd=self.root, check=True,
                       env={k: v for k, v in GIT_ENV.items() if not k.startswith("GIT_AUTHOR")})
        return git(self.root, "rev-parse", "HEAD")

    def head_data(self, head: str) -> dict[str, Any]:
        return self.data(head_sha=head, codex=readiness.codex_states([codex_comment(head)]),
                         check_runs=[check_run(head)])

    def test_commits_since_the_previous_tag_must_be_mine_or_a_bot(self) -> None:
        self.commit_as("someone@example.invalid", name="Old")  # before the tag: not read
        git(self.root, "tag", "-a", "v9.9.8", "-m", "v9.9.8")
        private = self.commit_as("someone@example.invalid")
        other = self.commit_as("123+other@users.noreply.github.com", name="Other")
        self.commit_as("49699333+dependabot[bot]@users.noreply.github.com", name="dependabot[bot]")
        assisted = self.commit_as(readiness.OWNER_EMAIL, "change\n\nCo-Authored-By: Assistant <noreply@anthropic.com>")
        copilot = self.commit_as(readiness.OWNER_EMAIL,
                                 "change\n\nCo-authored-by: Copilot <175728472+Copilot@users.noreply.github.com>")
        bot = self.commit_as(readiness.OWNER_EMAIL,
                             "change\n\nCo-Authored-By: Review <1+review-agent[bot]@users.noreply.github.com>")
        # A person named like an assistant is still a person.
        human = self.commit_as(readiness.OWNER_EMAIL,
                               "change\n\nCo-Authored-By: Claude Martin <123+cmartin@users.noreply.github.com>")
        found, tag = readiness.author_findings(self.root, human)
        self.assertEqual(tag, "v9.9.8")
        self.assertEqual(found, [
            f"commit {bot[:12]} has a Co-Authored-By trailer that credits an assistant",
            f"commit {copilot[:12]} has a Co-Authored-By trailer that credits an assistant",
            f"commit {assisted[:12]} has a Co-Authored-By trailer that credits an assistant",
            f"commit {other[:12]} is authored by Other with 123+other@users.noreply.github.com",
            f"commit {private[:12]} is authored by Someone with an address that is not a GitHub noreply address"])
        self.assertNotIn("someone@example.invalid", " ".join(self.findings(self.head_data(human), certified=self.head)))

    def test_a_shallow_clone_is_refused(self) -> None:
        git(self.root, "tag", "-a", "v9.9.8", "-m", "v9.9.8", self.certified)
        self.commit_as("someone@example.invalid")
        shallow = self.root.parent / "shallow"
        git(self.root.parent, "clone", "-q", "--depth", "1", self.root.as_uri(), str(shallow))
        found, tag = readiness.author_findings(shallow, "HEAD")
        self.assertIsNone(tag)
        self.assertEqual(len(found), 1)
        self.assertIn("the clone is shallow", found[0])

    def test_closing_references_bare_or_qualified_by_this_repository(self) -> None:
        body = (f"Closes #41, fixes {REPOSITORY}#50 and Resolves: {REPOSITORY.upper()}#51.\n"
                "Fixes other-org/other-project#52; refs #53; prefixes#54")
        self.assertEqual(readiness.closed_issues(body, REPOSITORY), [41, 50, 51])

    def test_an_open_p1_issue_blocks_unless_the_pull_request_closes_it(self) -> None:
        p1 = [{"number": 50, "title": "Wrong window restored", "pull_request": False}]
        self.assertEqual(self.findings(self.data(p1_open=p1)),
                         ["P1 issue #50 is open: Wrong window restored"])
        self.assertEqual(self.findings(self.data(p1_open=p1, closes=[41, 50])), [])

    def test_ready_when_only_documentation_changed_after_certification(self) -> None:
        self.assertEqual(self.findings(self.data()), [])

    def test_stale_review_of_an_earlier_head(self) -> None:
        found = self.findings(self.data(codex=readiness.codex_states([codex_comment(self.certified)])))
        self.assertEqual(len(found), 1)
        self.assertIn("the Codex review is stale", found[0])

    def test_the_latest_review_state_counts(self) -> None:
        comments = [codex_comment(self.head, updated="2026-01-02T10:00:00Z"),
                    codex_comment(self.certified, updated="2026-01-02T12:00:00Z")]
        self.assertIn("stale", " ".join(self.findings(self.data(codex=readiness.codex_states(comments)))))

    def test_a_running_review_is_not_ready(self) -> None:
        found = self.findings(self.data(codex=readiness.codex_states([codex_comment(self.head, "in_progress")])))
        self.assertEqual(len(found), 1)
        self.assertIn("has not completed", found[0])

    def test_no_review_is_not_silence(self) -> None:
        other = codex_comment(self.head, login="someone-else")
        found = self.findings(self.data(codex=readiness.codex_states([other])))
        self.assertIn("no Codex review state", found[0])

    def test_unresolved_review_findings(self) -> None:
        found = self.findings(self.data(codex=readiness.codex_states([codex_comment(self.head, unresolved=True)])))
        self.assertIn("unresolved findings", found[0])

    def test_unresolved_thread_blocks_even_when_outdated(self) -> None:
        threads = [{"resolved": False, "outdated": True, "path": "src/M_A.bas", "line": 9,
                    "url": "https://example.invalid/r1"}]
        found = self.findings(self.data(threads=threads))
        self.assertEqual(found, ["unresolved review thread (outdated, src/M_A.bas:9) https://example.invalid/r1"])

    def test_stale_certification_after_a_tool_change(self) -> None:
        head = self.commit({"tools/build.py": "print()\n"})
        found = self.findings(self.data(head_sha=head, codex=readiness.codex_states([codex_comment(head)]),
                                        check_runs=[check_run(head)]))
        self.assertEqual(len(found), 1)
        self.assertIn("the certification is stale", found[0])
        self.assertIn("tools/build.py", found[0])

    def test_certification_of_a_commit_outside_the_head(self) -> None:
        git(self.root, "checkout", "-q", "-b", "side", self.certified)
        side = self.commit({"README.md": "side\n"})
        found = self.findings(self.data(), certified=side)
        self.assertIn("is not an ancestor", found[0])

    def test_failed_check_on_the_head(self) -> None:
        found = self.findings(self.data(check_runs=[check_run(self.head, "failure")]))
        self.assertTrue(any("concluded failure" in finding for finding in found))

    def test_weakened_rules(self) -> None:
        rules = [{"type": "pull_request", "parameters": {"dismiss_stale_reviews_on_push": False}},
                 {"type": "required_status_checks",
                  "parameters": {"strict_required_status_checks_policy": False,
                                 "required_status_checks": [{"context": release.REQUIRED_CHECK}]}}]
        found = self.findings(self.data(rules=rules))
        self.assertEqual(len(found), 3)

    def test_closed_pull_request(self) -> None:
        self.assertIn("closed without a merge", self.findings(self.data(state="closed"))[0])
        self.assertEqual(self.findings(self.data(state="closed", merged=True)), [])

    def test_tag_candidate_must_be_the_merge_commit_with_the_reviewed_tree(self) -> None:
        git(self.root, "checkout", "-q", "-b", "target", self.certified)
        git(self.root, "merge", "-q", "--no-ff", "-m", "merge", self.head)
        merge = git(self.root, "rev-parse", "HEAD")
        merged = self.data(state="closed", merged=True, merge_commit_sha=merge)
        self.assertEqual(self.findings(merged, tag_candidate=merge), [])
        # The head itself has the reviewed tree but is not the merge commit.
        found = self.findings(merged, tag_candidate=self.head)
        self.assertEqual(found, [f"the tag candidate {self.head} is not the merge commit {merge} "
                                 "of the pull request"])
        # Nor is a later commit, and its tree differs as well.
        later = self.commit({"README.md": "after review\n"})
        found = self.findings(self.data(state="closed", merged=True, merge_commit_sha=later), tag_candidate=later)
        self.assertEqual(len(found), 1)
        self.assertIn("has tree", found[0])
        found = self.findings(merged, tag_candidate=self.certified)
        self.assertIn("is not the merge commit", found[0])
        self.assertIn("does not contain the head", found[1])

    def test_tag_candidate_of_an_open_pull_request(self) -> None:
        found = self.findings(self.data(), tag_candidate=self.head)
        self.assertEqual(found, ["the pull request is not merged; tag only its merge commit on main"])
        found = self.findings(self.data(base_ref="release/v9.9.9", merged=True, merge_commit_sha=self.head),
                              tag_candidate=self.head)
        self.assertEqual(found, ["the pull request merges into release/v9.9.9, not main"])

    def test_stale_wiki_badges(self) -> None:
        self.commit({"Examples.md": wiki_badges._badge("v9.9.8") + "# Examples\n"}, self.wiki)
        found = self.findings(self.data())
        self.assertTrue(found)
        self.assertTrue(all(finding.startswith("Wiki:") or "not at the recorded" in finding
                            for finding in found), found)

    def test_wiki_at_another_commit(self) -> None:
        found = self.findings(self.data(), wiki_revision="1" * 40)
        self.assertEqual(len(found), 1)
        self.assertIn("not at the recorded final Wiki commit", found[0])

    def test_wiki_with_uncommitted_pages(self) -> None:
        (self.wiki / "Draft.md").write_text(wiki_badges._badge("v9.9.9"), encoding="utf-8")
        found = self.findings(self.data())
        self.assertEqual(len(found), 1)
        self.assertIn("uncommitted changes", found[0])

    def test_wiki_without_a_revision_or_clone(self) -> None:
        copy = self.root.parent / "copy"
        copy.mkdir()
        (copy / "Home.md").write_text(wiki_badges._badge("v9.9.9"), encoding="utf-8")
        found, _ = readiness.evaluate(self.root, self.data(), self.certified, None, copy, self.wiki_revision)
        self.assertEqual(len(found), 1)
        self.assertIn("cannot be read", found[0])
        found, _ = readiness.evaluate(self.root, self.data(), self.certified, None,
                                      self.root.parent / "absent", self.wiki_revision)
        self.assertIn("does not exist", found[0])

    def test_missing_head_commit(self) -> None:
        found = self.findings(self.data(head_sha="0" * 40, codex=readiness.codex_states([codex_comment("0" * 40)]),
                                        check_runs=[check_run("0" * 40)]))
        self.assertEqual(found, [f"the head {'0' * 40} is not in the local clone; fetch it"])

    def test_codex_states_ignore_malformed_comments(self) -> None:
        comments = [{"user": {"login": readiness.CODEX_LOGIN}, "body": "<!-- codex-review-state:v1 {bad} -->"},
                    {"user": {"login": readiness.CODEX_LOGIN}, "body": "no state"}]
        self.assertEqual(readiness.codex_states(comments), [])

    def test_snapshot_reads_every_page(self) -> None:
        comments = [{"user": {"login": "person"}, "body": "hi", "updated_at": "2026-01-01T00:00:00Z"}] * 100
        comments.append(codex_comment(self.head))
        pages = [[{"isResolved": True, "isOutdated": False, "path": "a", "line": 1,
                   "comments": {"nodes": [{"url": "u1"}]}}],
                 [{"isResolved": False, "isOutdated": False, "path": "b", "line": 2,
                   "comments": {"nodes": [{"url": "u2"}]}}]]
        api = FakeApi(self.head, comments, pages)
        api.milestone_items = [{"number": 60, "title": "Open work"},
                               {"number": 61, "title": "A pull request", "pull_request": {}}]
        api.p1 = [{"number": 62, "title": "Broken"}, {"number": 63, "title": "A P1 PR", "pull_request": {}}]
        data = readiness.snapshot(api, REPOSITORY, NUMBER)
        self.assertEqual(data["version"], "9.9.9")
        self.assertEqual(data["milestone"]["milestones"], [{"number": 7, "title": "v9.9.9 - Next"}])
        self.assertEqual(data["p1_open"], [{"number": 62, "title": "Broken", "pull_request": False}])
        self.assertEqual(self.findings(data), [
            "unresolved review thread (b:2) u2",
            "issue #60 is still open in milestone 'v9.9.9 - Next': Open work",
            "pull request #61 is still open in milestone 'v9.9.9 - Next': A pull request",
            "P1 issue #62 is open: Broken"])
        api.milestone_items, api.p1 = [], []
        api.alerts["dependabot"] = [{"number": 8, "html_url": "u8", "dependency": {"package": {"name": "pip"}},
                                     "security_advisory": {"severity": "high", "ghsa_id": "GHSA-3"}}]
        del api.alerts["secret-scanning"]
        data = readiness.snapshot(api, REPOSITORY, NUMBER)
        self.assertEqual(data["security_alerts"]["secret scanning"], {"error": "HTTP 404", "alerts": []})
        self.assertEqual(self.findings(data)[1:], [
            "open Dependabot alert #8 (high): pip GHSA-3 u8",
            "the secret scanning alerts cannot be read (HTTP 404); use a token with access to them "
            "and make sure the feature is on"])
        api.main_runs["labels-drift.yml"] = {"conclusion": "failure", "event": "schedule",
                                             "created_at": "t", "html_url": "r2"}
        data = readiness.snapshot(api, REPOSITORY, NUMBER)
        self.assertEqual(data["head_checks"][0]["name"], release.REQUIRED_CHECK)
        self.assertEqual(data["main_runs"]["labels-drift.yml"],
                         {"conclusion": "failure", "event": "schedule", "created_at": "t", "url": "r2"})
        self.assertIn("the latest run of labels-drift.yml on main (schedule, t) concluded failure r2",
                      self.findings(data))
        # A newer passing run from a fork's pull request never masks it.
        api.main_runs["labels-drift.yml"] = {"conclusion": "success", "event": "pull_request"}
        data = readiness.snapshot(api, REPOSITORY, NUMBER)
        self.assertIsNone(data["main_runs"]["labels-drift.yml"])
        api.main_runs.clear()
        api.alerts["dependabot"] = [{"number": n} for n in range(100)]
        api.alerts["secret-scanning"] = []
        data = readiness.snapshot(api, REPOSITORY, NUMBER)
        self.assertEqual(data["security_alerts"]["Dependabot"],
                         {"error": "100 or more open alerts; read them on GitHub", "alerts": []})
        api.alerts["dependabot"] = []
        api.cursors.clear()
        data = readiness.snapshot(api, REPOSITORY, NUMBER)
        self.assertEqual(api.cursors, [None, "1"])
        self.assertEqual(len(data["codex"]), 1)
        self.assertEqual(data["rules"], RULES)
        self.assertEqual(self.findings(data), ["unresolved review thread (b:2) u2"])
        # An open pull request's merge_commit_sha is a test merge, never a tag candidate.
        self.assertIsNone(data["merge_commit_sha"])

    def test_snapshot_refuses_a_head_that_moved_while_read(self) -> None:
        api = FakeApi(self.certified, [codex_comment(self.certified)], [[]])
        api.pushed = self.head
        with self.assertRaisesRegex(release.ReleaseError, "moved .* while it was read"):
            readiness.snapshot(api, REPOSITORY, NUMBER)

    def run_main(self, *args: str, api: FakeApi | None = None) -> tuple[int, str]:
        out = io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(out):
            code = readiness.main([str(NUMBER), "--repository", REPOSITORY, "--certified", self.certified,
                                   "--wiki", str(self.wiki), "--wiki-revision", self.wiki_revision,
                                   "--root", str(self.root), *args], api=api)
        return code, out.getvalue()

    def test_command_line_saves_and_rejudges_a_snapshot(self) -> None:
        api = FakeApi(self.head, [codex_comment(self.head)], [[]])
        saved = self.root.parent / f"{self.root.name}-snapshot.json"
        self.addCleanup(lambda: saved.unlink(missing_ok=True))
        code, out = self.run_main("--save-snapshot", str(saved), api=api)
        self.assertEqual(code, 0, out)
        self.assertIn("RESULT: READY", out)
        self.assertIn(f"reviewed:       {self.head}", out)
        code, out = self.run_main("--snapshot", str(saved))
        self.assertEqual(code, 0, out)
        stale = self.commit({"src/M_A.bas": "Option Explicit\r\n' changed\r\n"})
        code, out = self.run_main("--snapshot", str(saved), "--certified", stale)
        self.assertEqual(code, 1, out)
        self.assertIn("RESULT: NOT READY", out)

    def test_command_line_refuses_a_snapshot_of_another_pull_request(self) -> None:
        saved = self.root.parent / f"{self.root.name}-other.json"
        self.addCleanup(lambda: saved.unlink(missing_ok=True))
        saved.write_text(json.dumps(self.data(pull_request=NUMBER + 1)), encoding="utf-8")
        code, out = self.run_main("--snapshot", str(saved))
        self.assertEqual(code, 2)
        self.assertIn("not example-org/sample-project #12", out)


if __name__ == "__main__":
    unittest.main()
