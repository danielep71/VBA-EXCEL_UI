#!/usr/bin/env python3
"""Decide whether a release pull request is ready to merge.

A review or a certification run says something only about the commit it saw.
This tool compares the pull request's current head with each of them and
reports NOT READY when any one no longer applies:

- review: the latest Codex review state on the pull request must have
  status "completed", name exactly the current head SHA and report no
  unresolved findings. A review still running, or one of an earlier head, is
  stale; receiving no new comment yet is not a completed review;
- threads: every review thread must be resolved, outdated or not;
- check: "Repository and module checks" must have concluded success on the
  current head (the rule tools/release.py verify applies to a tag);
- certification: the certified commit (--certified) must be an ancestor of the
  head, and every path that differs between the two must be documentation
  (tools/release_evidence.py DOCUMENTATION_RULE). A module, test or tool
  change after the certified commit makes the certification stale;
- rules: the rules GitHub applies to the base branch must still dismiss stale
  approvals on push, require resolved review threads and require the check
  above as a strict status check;
- Wiki: the Wiki clone (--wiki) must be clean, at exactly the recorded final
  Wiki commit (--wiki-revision), and pass every badge rule of
  tools/wiki_badges.py against VERSION at the head. A missing, failed, stale or
  unreadable Wiki result blocks readiness;
- milestone: the open milestone of the version at the head (its title starts
  with "v<VERSION>") must exist and hold no open issue or pull request, other
  than an issue the pull request closes ("Closes #N" in its description) or
  one allowed with --allow-open, such as an issue that only a published
  release can close;
- P1: no issue labelled P1 may be open anywhere in the repository, unless the
  pull request closes it;
- security alerts: no open code scanning alert of security severity high or
  critical (or, without one, of severity error), no open Dependabot alert of
  severity high or critical, and no open secret scanning alert. A dismissed
  alert is a recorded decision and does not block. An alert list that cannot
  be read, because the token lacks access or the feature is off, blocks too;
- every check: every other check run on the head must have completed as
  success, neutral or skipped, and the latest completed run on main of each
  workflow in MAIN_WORKFLOWS (those that also, or only, run on a schedule) must
  have concluded success;
- authors: every commit between the latest vX.Y.Z tag before the head and the
  head, merges excluded, must be authored with my GitHub noreply address or a
  GitHub bot's, and none may carry a Co-Authored-By trailer that credits an
  assistant. Fetch the tags first, or older commits are checked too;
- tag candidate (--tag-candidate, optional): the pull request must be merged
  into main, and the commit must be its merge commit, contain the head and
  have the same tree, so the tag names exactly the reviewed source.

The tool reads the pull request, its comments, the check runs, the branch
rules, VERSION at the head, the milestone, the open P1 issues, the open
security alerts and the latest workflow runs on main with the GitHub REST API,
and the review threads with the GraphQL API, using the token in GITHUB_TOKEN.
--save-snapshot writes what it read to a JSON file, which records the rules in
force for the release evidence; --snapshot judges a saved file again without
the network. Commits are read from the local
clone, so fetch the head first. Nothing here writes to GitHub.

Exit status: 0 when the pull request is ready, 1 when it is not, 2 for a usage,
Git or network error.
"""

from __future__ import annotations

import argparse
import base64
import json
import os
import re
import sys
import urllib.error
import urllib.parse
import urllib.request
from datetime import UTC, datetime
from pathlib import Path
from typing import Any, Protocol

import release
import wiki_badges
from release_evidence import DOCUMENTATION_RULE, is_documentation

ROOT = Path(__file__).resolve().parents[1]
SNAPSHOT_SCHEMA = 4
# The workflows whose latest completed run on main counts, because they also,
# or only, run on a schedule and can fail without a pull request.
MAIN_WORKFLOWS = ("codeql.yml", "external-links.yml", "labels-drift.yml", "scorecard.yml",
                  "wiki-badges.yml")
PASSING_CONCLUSIONS = {"success", "neutral", "skipped"}
# The only author address of my commits, and the form of a GitHub bot's.
OWNER_EMAIL = "104122869+danielep71@users.noreply.github.com"
BOT_EMAIL_RE = re.compile(r"^\d+\+[A-Za-z0-9-]+\[bot\]@users\.noreply\.github\.com$")
NOREPLY_RE = re.compile(r"@users\.noreply\.github\.com$")
# A Co-Authored-By trailer, and the addresses that identify an assistant rather
# than a person: an assistant vendor's domain, GitHub Copilot's noreply
# address, or any GitHub bot. A person's name is never judged.
CO_AUTHOR_RE = re.compile(r"^co-authored-by:[^<\n]*<([^>\n]+)>", re.IGNORECASE | re.MULTILINE)
ASSISTANT_EMAIL_RE = re.compile(
    r"(?:@anthropic\.com|@openai\.com|^\d+\+copilot@users\.noreply\.github\.com"
    r"|\[bot\]@users\.noreply\.github\.com)$", re.IGNORECASE)
# The three alert lists, by the name the snapshot and the findings use.
ALERT_SOURCES = {"code scanning": "code-scanning", "Dependabot": "dependabot",
                 "secret scanning": "secret-scanning"}
BLOCKING_SEVERITIES = {"high", "critical"}
CODEX_LOGIN = "chatgpt-codex-connector[bot]"
CODEX_STATE_RE = re.compile(r"<!--\s*codex-review-state:v1\s+(\{.*?\})\s*-->", re.DOTALL)
SHA_RE = re.compile(r"^[0-9a-f]{40}$")
# The closing keywords GitHub recognises in a pull request description, with
# a bare (#N) or repository-qualified (owner/name#N) reference.
CLOSES_RE = re.compile(r"\b(?:close[sd]?|fix(?:e[sd])?|resolve[sd]?)\s*:?\s+([\w.-]+/[\w.-]+)?#(\d+)\b",
                       re.IGNORECASE)
PAGE = 100

THREADS_QUERY = """
query($owner: String!, $name: String!, $number: Int!, $after: String) {
  repository(owner: $owner, name: $name) {
    pullRequest(number: $number) {
      reviewThreads(first: 100, after: $after) {
        pageInfo { hasNextPage endCursor }
        nodes {
          isResolved
          isOutdated
          path
          line
          comments(first: 1) { nodes { url } }
        }
      }
    }
  }
}
"""


class ReadinessApi(Protocol):
    """The GitHub requests this tool makes; tests inject a fake."""

    def get_json(self, path: str) -> Any:
        """Return the decoded JSON at a REST API path."""

    def graphql(self, query: str, variables: dict[str, Any]) -> Any:
        """Return the data member of a GraphQL response."""


class GitHubReadinessApi(release.GitHubApi):
    """The REST API of tools/release.py plus one GraphQL query."""

    def graphql(self, query: str, variables: dict[str, Any]) -> Any:
        body = json.dumps({"query": query, "variables": variables}).encode("utf-8")
        request = urllib.request.Request(self.base + "/graphql", data=body, method="POST",
                                         headers=self.headers("application/json"))
        request.add_header("Content-Type", "application/json")
        if self.token:
            request.add_unredirected_header("Authorization", f"Bearer {self.token}")
        with urllib.request.urlopen(request, timeout=60) as response:
            document = json.loads(response.read())
        if not isinstance(document, dict) or document.get("errors") or "data" not in document:
            detail = document.get("errors") if isinstance(document, dict) else document
            raise release.ReleaseError(f"GraphQL query failed: {detail}")
        return document["data"]


# --------------------------------------------------------------------------
# Reading GitHub


def codex_states(comments: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """The Codex review states in the comments, oldest update first."""
    states: list[dict[str, Any]] = []
    for comment in comments:
        if (comment.get("user") or {}).get("login") != CODEX_LOGIN:
            continue
        match = CODEX_STATE_RE.search(str(comment.get("body") or ""))
        if not match:
            continue
        try:
            state = json.loads(match.group(1))
        except json.JSONDecodeError:
            continue
        if isinstance(state, dict):
            states.append({"updated_at": str(comment.get("updated_at") or ""),
                           "code_review": state.get("code_review")})
    return sorted(states, key=lambda item: item["updated_at"])


def issue_comments(api: ReadinessApi, repository: str, number: int) -> list[dict[str, Any]]:
    comments: list[dict[str, Any]] = []
    page = 1
    while True:
        batch = api.get_json(f"/repos/{repository}/issues/{number}/comments?per_page={PAGE}&page={page}")
        if not isinstance(batch, list):
            raise release.ReleaseError("the comments endpoint did not return a list")
        comments += batch
        if len(batch) < PAGE:
            return comments
        page += 1


def review_threads(api: ReadinessApi, repository: str, number: int) -> list[dict[str, Any]]:
    owner, name = repository.split("/", 1)
    threads: list[dict[str, Any]] = []
    after: str | None = None
    while True:
        data = api.graphql(THREADS_QUERY, {"owner": owner, "name": name, "number": number,
                                           "after": after})
        connection = data["repository"]["pullRequest"]["reviewThreads"]
        for node in connection["nodes"]:
            first = (node.get("comments") or {}).get("nodes") or [{}]
            threads.append({"resolved": bool(node.get("isResolved")),
                            "outdated": bool(node.get("isOutdated")),
                            "path": node.get("path"), "line": node.get("line"),
                            "url": first[0].get("url")})
        if not connection["pageInfo"]["hasNextPage"]:
            return threads
        after = connection["pageInfo"]["endCursor"]


def paged(api: ReadinessApi, path: str) -> list[dict[str, Any]]:
    """Every item of a paginated REST list; path already holds a query."""
    items: list[dict[str, Any]] = []
    page = 1
    while True:
        batch = api.get_json(f"{path}&per_page={PAGE}&page={page}")
        if not isinstance(batch, list):
            raise release.ReleaseError(f"{path.split('?', 1)[0]} did not return a list")
        items += batch
        if len(batch) < PAGE:
            return items
        page += 1


def brief(items: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Number, title and kind of each issue or pull request, for the snapshot."""
    return [{"number": item.get("number"), "title": item.get("title"),
             "pull_request": "pull_request" in item} for item in items]


def closed_issues(body: str, repository: str) -> list[int]:
    """The issues of this repository that a pull request description closes."""
    return sorted({int(number) for qualifier, number in CLOSES_RE.findall(body)
                   if not qualifier or qualifier.lower() == repository.lower()})


def version_at(api: ReadinessApi, repository: str, sha: str) -> str:
    """VERSION at a commit, read through the contents API."""
    document = api.get_json(f"/repos/{repository}/contents/VERSION?ref={sha}")
    if not isinstance(document, dict) or document.get("encoding") != "base64":
        raise release.ReleaseError("the contents endpoint did not return VERSION as base64")
    return base64.b64decode(str(document.get("content") or "")).decode("utf-8").strip()


def milestone_state(api: ReadinessApi, repository: str, version: str) -> dict[str, Any]:
    """The open milestones of the version and the open items of the only one."""
    milestones = [m for m in paged(api, f"/repos/{repository}/milestones?state=open")
                  if str(m.get("title") or "") == f"v{version}"
                  or str(m.get("title") or "").startswith(f"v{version} ")]
    found = [{"number": m.get("number"), "title": m.get("title")} for m in milestones]
    items: list[dict[str, Any]] = []
    if len(found) == 1:
        items = brief(paged(api, f"/repos/{repository}/issues?milestone={found[0]['number']}&state=open"))
    return {"milestones": found, "open_items": items}


def alert_brief(source: str, alert: dict[str, Any]) -> dict[str, Any]:
    """Number, severity, subject and URL of one open alert, for the snapshot."""
    rule = alert.get("rule") or {}
    advisory = alert.get("security_advisory") or {}
    if source == "code scanning":
        severity = rule.get("security_severity_level") or rule.get("severity")
        subject = f"{(alert.get('tool') or {}).get('name')} {rule.get('id')}"
    elif source == "Dependabot":
        severity = advisory.get("severity")
        subject = f"{((alert.get('dependency') or {}).get('package') or {}).get('name')} {advisory.get('ghsa_id')}"
    else:
        severity = "secret"
        subject = str(alert.get("secret_type_display_name") or alert.get("secret_type"))
    return {"number": alert.get("number"), "severity": str(severity or "").lower(),
            "security_severity": bool(rule.get("security_severity_level")),
            "subject": subject, "url": alert.get("html_url")}


def security_alerts(api: ReadinessApi, repository: str) -> dict[str, dict[str, Any]]:
    """The open alerts of each source, or why the source could not be read."""
    found: dict[str, dict[str, Any]] = {}
    for source, path in ALERT_SOURCES.items():
        try:
            if source == "Dependabot":
                # This list pages by cursor only and refuses a page parameter,
                # so it is read in one request; a full page means more alerts
                # than were read, which is refused rather than judged.
                alerts = api.get_json(f"/repos/{repository}/{path}/alerts?state=open&per_page={PAGE}")
                if not isinstance(alerts, list):
                    raise release.ReleaseError(f"{path} alerts did not return a list")
                if len(alerts) >= PAGE:
                    found[source] = {"error": f"{PAGE} or more open alerts; read them on GitHub",
                                     "alerts": []}
                    continue
            else:
                alerts = paged(api, f"/repos/{repository}/{path}/alerts?state=open")
        except (release.NotFound, urllib.error.HTTPError) as error:
            code = getattr(error, "code", 404)
            found[source] = {"error": f"HTTP {code}", "alerts": []}
            continue
        found[source] = {"error": None, "alerts": [alert_brief(source, a) for a in alerts]}
    return found


def head_check_runs(api: ReadinessApi, repository: str, sha: str) -> list[dict[str, Any]]:
    """The latest run of every check on the commit, by name, app, status and conclusion."""
    data = api.get_json(f"/repos/{repository}/commits/{sha}/check-runs?filter=latest&per_page={PAGE}")
    if not isinstance(data, dict) or not isinstance(data.get("check_runs"), list):
        raise release.ReleaseError("the check-runs endpoint did not return a check_runs list")
    runs: list[dict[str, Any]] = data["check_runs"]
    if int(data.get("total_count", len(runs))) > len(runs):
        raise release.ReleaseError(f"{data.get('total_count')} check runs; refusing to judge a partial list")
    return [{"name": run.get("name"), "app": (run.get("app") or {}).get("slug"),
             "status": run.get("status"), "conclusion": run.get("conclusion"),
             "url": run.get("html_url")} for run in runs]


def main_runs(api: ReadinessApi, repository: str) -> dict[str, dict[str, Any] | None]:
    """The latest completed run on main of each workflow in MAIN_WORKFLOWS.

    The branch filter matches a branch name only, so a pull request from a fork
    whose branch is called main would match too. Only a run of this repository
    that a pull request did not start counts; the runs are newest first.
    """
    found: dict[str, dict[str, Any] | None] = {}
    for workflow in MAIN_WORKFLOWS:
        data = api.get_json(f"/repos/{repository}/actions/workflows/{workflow}/runs"
                            f"?branch=main&status=completed&per_page={PAGE}")
        runs = data.get("workflow_runs") if isinstance(data, dict) else None
        if not isinstance(runs, list):
            raise release.ReleaseError(f"the runs endpoint of {workflow} did not return a list")
        eligible = [run for run in runs
                    if not str(run.get("event") or "").startswith("pull_request")
                    and str((run.get("head_repository") or {}).get("full_name") or "").lower()
                    == repository.lower()]
        found[workflow] = ({"conclusion": eligible[0].get("conclusion"), "event": eligible[0].get("event"),
                            "created_at": eligible[0].get("created_at"), "url": eligible[0].get("html_url")}
                           if eligible else None)
    return found


def snapshot(api: ReadinessApi, repository: str, number: int) -> dict[str, Any]:
    """Read everything the decision needs, as one JSON-ready document."""
    pull = api.get_json(f"/repos/{repository}/pulls/{number}")
    head = str(pull["head"]["sha"])
    base = str(pull["base"]["ref"])
    version = version_at(api, repository, head)
    milestone = milestone_state(api, repository, version)
    p1 = [item for item in brief(paged(api, f"/repos/{repository}/issues?labels=P1&state=open"))
          if not item["pull_request"]]
    alerts = security_alerts(api, repository)
    head_checks = head_check_runs(api, repository, head)
    workflows = main_runs(api, repository)
    rules = api.get_json(f"/repos/{repository}/rules/branches/{urllib.parse.quote(base, safe='')}")
    comments = issue_comments(api, repository, number)
    threads = review_threads(api, repository, number)
    runs = release.required_check_runs(api, repository, head)  # type: ignore[arg-type]
    # A push while the evidence is read would leave it judging an earlier
    # head, so the pull request is read again and must not have moved.
    again = api.get_json(f"/repos/{repository}/pulls/{number}")
    if str(again["head"]["sha"]) != head or str(again["base"]["ref"]) != base:
        raise release.ReleaseError(f"the pull request moved from {head} into {base} to "
                                   f"{again['head']['sha']} into {again['base']['ref']} "
                                   "while it was read; run the check again")
    return {
        "schema": SNAPSHOT_SCHEMA,
        "repository": repository,
        "pull_request": number,
        "captured_at": datetime.now(UTC).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "state": pull.get("state"),
        "merged": pull.get("merged") is True,
        "merge_commit_sha": pull.get("merge_commit_sha") if pull.get("merged") is True else None,
        "head_sha": head,
        "head_ref": pull["head"]["ref"],
        "base_ref": base,
        "codex": codex_states(comments),
        "threads": threads,
        "check_runs": runs,
        "rules": rules,
        "version": version,
        "closes": closed_issues(str(pull.get("body") or ""), repository),
        "milestone": milestone,
        "p1_open": p1,
        "security_alerts": alerts,
        "head_checks": head_checks,
        "main_runs": workflows,
    }


# --------------------------------------------------------------------------
# Judging


def review_findings(states: list[dict[str, Any]], head: str) -> tuple[list[str], str | None]:
    """Require a completed Codex review of exactly the head with nothing unresolved."""
    if not states:
        return [f"no Codex review state on the pull request; no review of {head} has completed"], None
    review = states[-1].get("code_review") or {}
    reviewed = review.get("commit_sha")
    findings: list[str] = []
    if review.get("status") != "completed":
        findings.append(f"the Codex review has not completed (status: {review.get('status')}); "
                        "wait for the review, not for silence")
    if reviewed != head:
        findings.append(f"the Codex review is stale: it reviewed {reviewed}, the head is {head}")
    if review.get("has_unresolved_findings") is not False:
        findings.append("the Codex review reports unresolved findings "
                        f"(has_unresolved_findings: {review.get('has_unresolved_findings')})")
    return findings, reviewed if isinstance(reviewed, str) else None


def thread_findings(threads: list[dict[str, Any]]) -> list[str]:
    """Every review thread must be resolved; an outdated one too."""
    findings: list[str] = []
    for thread in threads:
        if thread.get("resolved") is True:
            continue
        where = f"{thread.get('path')}:{thread.get('line')}"
        state = "outdated, " if thread.get("outdated") else ""
        url = f" {thread['url']}" if thread.get("url") else ""
        findings.append(f"unresolved review thread ({state}{where}){url}")
    return findings


def rule_findings(rules: list[dict[str, Any]]) -> list[str]:
    """The base branch must keep the review and check rules release readiness relies on."""
    findings: list[str] = []
    pull_rules = [rule.get("parameters") or {} for rule in rules if rule.get("type") == "pull_request"]
    if not any(params.get("dismiss_stale_reviews_on_push") is True for params in pull_rules):
        findings.append("the base branch rules do not dismiss stale approvals on push")
    if not any(params.get("required_review_thread_resolution") is True for params in pull_rules):
        findings.append("the base branch rules do not require resolved review threads")
    strict = [rule.get("parameters") or {} for rule in rules
              if rule.get("type") == "required_status_checks"
              and (rule.get("parameters") or {}).get("strict_required_status_checks_policy") is True]
    if not any(check.get("context") == release.REQUIRED_CHECK
               for params in strict for check in params.get("required_status_checks") or []):
        findings.append(f"the base branch rules do not require '{release.REQUIRED_CHECK}' "
                        "as a strict status check")
    return findings


def issue_findings(data: dict[str, Any], allowed: set[int]) -> list[str]:
    """An open item in the version's milestone, or an open P1 issue anywhere."""
    findings: list[str] = []
    version = data.get("version")
    milestone = data.get("milestone") or {}
    milestones = list(milestone.get("milestones") or [])
    closes = {int(n) for n in data.get("closes") or []}
    if not milestones:
        findings.append(f"no open milestone is titled v{version}")
    elif len(milestones) > 1:
        titles = ", ".join(repr(m.get("title")) for m in milestones)
        findings.append(f"{len(milestones)} open milestones match v{version}: {titles}")
    else:
        title = milestones[0].get("title")
        for item in milestone.get("open_items") or []:
            number = item.get("number")
            if number == data.get("pull_request") or number in closes or number in allowed:
                continue
            kind = "pull request" if item.get("pull_request") else "issue"
            findings.append(f"{kind} #{number} is still open in milestone {title!r}: {item.get('title')}")
    for item in data.get("p1_open") or []:
        if item.get("number") not in closes:
            findings.append(f"P1 issue #{item.get('number')} is open: {item.get('title')}")
    return findings


def alert_findings(data: dict[str, Any]) -> list[str]:
    """An unreadable alert list, or an open alert severe enough to block."""
    findings: list[str] = []
    recorded = data.get("security_alerts") or {}
    for source in ALERT_SOURCES:
        entry = recorded.get(source)
        if not isinstance(entry, dict):
            findings.append(f"the {source} alerts were not read")
            continue
        if entry.get("error"):
            findings.append(f"the {source} alerts cannot be read ({entry['error']}); use a token "
                            "with access to them and make sure the feature is on")
            continue
        for alert in entry.get("alerts") or []:
            severity = alert.get("severity")
            if source == "code scanning":
                blocking = (severity in BLOCKING_SEVERITIES if alert.get("security_severity")
                            else severity == "error")
            else:
                blocking = source == "secret scanning" or severity in BLOCKING_SEVERITIES
            if blocking:
                findings.append(f"open {source} alert #{alert.get('number')} ({severity}): "
                                f"{alert.get('subject')} {alert.get('url') or ''}".rstrip())
    return findings


def check_findings(data: dict[str, Any]) -> list[str]:
    """A check run on the head, or a latest run on main, that did not pass."""
    findings: list[str] = []
    if not isinstance(data.get("head_checks"), list):
        findings.append("the check runs on the head were not read")
    for run in data.get("head_checks") or []:
        name = run.get("name")
        if name == release.REQUIRED_CHECK and run.get("app") == release.CHECK_APP:
            continue  # judged by the required-check rule
        if run.get("status") != "completed":
            findings.append(f"check run {name!r} on the head is still {run.get('status')}")
        elif run.get("conclusion") not in PASSING_CONCLUSIONS:
            findings.append(f"check run {name!r} concluded {run.get('conclusion')} on the head "
                            f"{run.get('url') or ''}".rstrip())
    recorded = data.get("main_runs") or {}
    for workflow in MAIN_WORKFLOWS:
        if workflow not in recorded:
            findings.append(f"the runs of {workflow} on main were not read")
            continue
        latest = recorded[workflow]
        if latest is None:
            findings.append(f"{workflow} has no completed run on main")
        elif latest.get("conclusion") not in PASSING_CONCLUSIONS:
            findings.append(f"the latest run of {workflow} on main ({latest.get('event')}, "
                            f"{latest.get('created_at')}) concluded {latest.get('conclusion')} "
                            f"{latest.get('url') or ''}".rstrip())
    return findings


def commit_exists(root: Path, sha: str) -> bool:
    return release.git(root, "cat-file", "-e", f"{sha}^{{commit}}").returncode == 0


def resolve(root: Path, revision: str) -> str:
    return release.git_text(root, "rev-parse", "--verify", f"{revision}^{{commit}}").strip()


def author_findings(root: Path, head: str) -> tuple[list[str], str | None]:
    """Author and co-author findings for the commits since the previous release tag.

    An author address is named only when it is a GitHub noreply address, so a
    private address never reaches the report. A shallow clone hides commits
    and tags, so it is refused rather than judged.
    """
    if release.git_text(root, "rev-parse", "--is-shallow-repository").strip() == "true":
        return ["the clone is shallow, so the commits since the previous tag cannot all be read; "
                "run git fetch --unshallow --tags origin"], None
    described = release.git(root, "describe", "--tags", "--abbrev=0", "--match", "v[0-9]*", head)
    tag = described.stdout.decode("utf-8", "replace").strip() if described.returncode == 0 else None
    span = f"{tag}..{head}" if tag else head
    log = release.git_text(root, "log", "--no-merges", "--format=%H%x00%an%x00%ae%x00%B%x1e", span)
    findings: list[str] = []
    for record in log.split("\x1e"):
        if not record.strip():
            continue
        sha, name, email, body = record.strip("\n").split("\x00", 3)
        if email != OWNER_EMAIL and not BOT_EMAIL_RE.match(email):
            shown = email if NOREPLY_RE.search(email) else "an address that is not a GitHub noreply address"
            findings.append(f"commit {sha[:12]} is authored by {name} with {shown}")
        if any(ASSISTANT_EMAIL_RE.search(address.strip()) for address in CO_AUTHOR_RE.findall(body)):
            findings.append(f"commit {sha[:12]} has a Co-Authored-By trailer that credits an assistant")
    return findings, tag


def certification_findings(root: Path, certified: str, head: str) -> list[str]:
    """The certified commit must precede the head, and only documentation may differ."""
    if release.git(root, "merge-base", "--is-ancestor", certified, head).returncode != 0:
        return [f"the certified commit {certified} is not an ancestor of the head {head}; "
                "certify the head"]
    changed = [path for path in release.git_text(
        root, "diff", "--name-only", "--no-renames", certified, head).splitlines() if path]
    stale = [path for path in changed if not is_documentation(path)]
    if stale:
        return [f"the certification is stale: {len(stale)} path(s) other than documentation "
                f"({DOCUMENTATION_RULE}) changed after {certified}: {', '.join(stale)}"]
    return []


def tag_findings(root: Path, candidate: str, head: str, data: dict[str, Any]) -> list[str]:
    """A tag candidate must be the merge commit of the pull request on main, with the head's tree."""
    findings: list[str] = []
    merge = data.get("merge_commit_sha")
    if data.get("merged") is not True or not merge:
        findings.append("the pull request is not merged; tag only its merge commit on main")
    elif candidate != merge:
        findings.append(f"the tag candidate {candidate} is not the merge commit {merge} of the pull request")
    if data.get("base_ref") != "main":
        findings.append(f"the pull request merges into {data.get('base_ref')}, not main")
    if release.git(root, "merge-base", "--is-ancestor", head, candidate).returncode != 0:
        findings.append(f"the tag candidate {candidate} does not contain the head {head}")
    candidate_tree = release.git_text(root, "rev-parse", f"{candidate}^{{tree}}").strip()
    head_tree = release.git_text(root, "rev-parse", f"{head}^{{tree}}").strip()
    if candidate_tree != head_tree:
        findings.append(f"the tag candidate {candidate} has tree {candidate_tree}, "
                        f"the reviewed head has tree {head_tree}")
    return findings


def wiki_findings(root: Path, head: str, wiki: Path, revision: str) -> tuple[list[str], str | None]:
    """The Wiki clone must be clean, at the recorded commit, and track VERSION at the head."""
    if not wiki.is_dir():
        return [f"the Wiki clone {wiki} does not exist"], None
    version = release.git_text(root, "show", f"{head}:VERSION").strip()
    if not wiki_badges.VERSION_RE.match(version):
        return [f"VERSION at the head does not hold a release number: {version!r}"], None
    findings = [f"Wiki: {finding.strip()}" for finding in wiki_badges.check_wiki(str(wiki), "v" + version)]
    actual = wiki_badges.wiki_revision(str(wiki))
    if actual is None:
        findings.append(f"the Wiki revision of {wiki} cannot be read; a Wiki result without "
                        "its commit is not release evidence")
        return findings, None
    if actual != revision:
        findings.append(f"the Wiki clone is at {actual}, not at the recorded final Wiki "
                        f"commit {revision}")
    status = release.git(wiki, "status", "--porcelain", "--untracked-files=all")
    if status.returncode != 0 or status.stdout.strip():
        findings.append(f"the Wiki clone {wiki} has uncommitted changes; the pages checked "
                        "are not the recorded commit")
    return findings, actual


def evaluate(root: Path, data: dict[str, Any], certified: str, tag_candidate: str | None,
             wiki: Path, wiki_revision: str,
             allowed: set[int] | None = None) -> tuple[list[str], dict[str, str | None]]:
    """Return every finding and the SHAs the report names."""
    if data.get("schema") != SNAPSHOT_SCHEMA:
        raise release.ReleaseError(f"unsupported snapshot schema {data.get('schema')!r}")
    head = str(data.get("head_sha") or "")
    if not SHA_RE.match(head):
        raise release.ReleaseError(f"the snapshot head {head!r} is not a full SHA")
    findings: list[str] = []
    if data.get("state") != "open" and data.get("merged") is not True:
        findings.append(f"the pull request is {data.get('state')} without a merge")

    review, reviewed = review_findings(list(data.get("codex") or []), head)
    findings += review
    findings += thread_findings(list(data.get("threads") or []))
    findings += release.run_findings(list(data.get("check_runs") or []), head)
    findings += rule_findings(list(data.get("rules") or []))
    findings += issue_findings(data, allowed or set())
    findings += alert_findings(data)
    findings += check_findings(data)

    identities: dict[str, str | None] = {"head": head, "reviewed": reviewed,
                                         "certified": None, "certified tree": None,
                                         "Wiki": None, "tag candidate": None, "previous tag": None}
    if not commit_exists(root, head):
        findings.append(f"the head {head} is not in the local clone; fetch it")
        return findings, identities
    try:
        certified_sha = resolve(root, certified)
    except release.ReleaseError:
        findings.append(f"the certified commit {certified!r} is not in the local clone")
    else:
        identities["certified"] = certified_sha
        identities["certified tree"] = release.git_text(
            root, "rev-parse", f"{certified_sha}^{{tree}}").strip()
        findings += certification_findings(root, certified_sha, head)
    authored, identities["previous tag"] = author_findings(root, head)
    findings += authored
    wiki_found, identities["Wiki"] = wiki_findings(root, head, wiki, wiki_revision)
    findings += wiki_found
    if tag_candidate is not None:
        try:
            candidate_sha = resolve(root, tag_candidate)
        except release.ReleaseError:
            findings.append(f"the tag candidate {tag_candidate!r} is not in the local clone")
        else:
            identities["tag candidate"] = candidate_sha
            findings += tag_findings(root, candidate_sha, head, data)
    return findings, identities


# --------------------------------------------------------------------------
# Command line


def parser() -> argparse.ArgumentParser:
    root = argparse.ArgumentParser(description=__doc__.splitlines()[0] if __doc__ else None)
    root.add_argument("pull_request", type=int, help="the release pull request number")
    root.add_argument("--repository", type=release.repository_name, required=True,
                      help="owner/name (reads GITHUB_TOKEN)")
    root.add_argument("--certified", required=True,
                      help="the commit the Excel certification run tested")
    root.add_argument("--wiki", type=Path, required=True,
                      help="a clean clone of the Wiki at the final reviewed commit")
    root.add_argument("--wiki-revision", required=True,
                      help="the final Wiki commit recorded for the release")
    root.add_argument("--tag-candidate",
                      help="the commit to tag, normally the merge commit on main")
    root.add_argument("--allow-open", type=int, action="append", default=[], metavar="ISSUE",
                      help="an issue of the milestone that may stay open, such as one only the "
                           "published release can close; repeat for each one")
    root.add_argument("--root", type=Path, default=ROOT, help="the Git repository (default: this one)")
    source = root.add_mutually_exclusive_group()
    source.add_argument("--snapshot", type=Path,
                        help="judge this saved snapshot instead of reading GitHub")
    source.add_argument("--save-snapshot", type=Path,
                        help="also write what was read from GitHub to this new file")
    return root


def run(args: argparse.Namespace, api: ReadinessApi | None) -> int:
    if args.snapshot is not None:
        data = json.loads(args.snapshot.read_text(encoding="utf-8"))
        if data.get("repository") != args.repository or data.get("pull_request") != args.pull_request:
            raise release.ReleaseError(f"{args.snapshot} records {data.get('repository')} "
                                       f"#{data.get('pull_request')}, not {args.repository} "
                                       f"#{args.pull_request}")
    else:
        if api is None:
            api = GitHubReadinessApi(os.environ.get("GITHUB_TOKEN", ""))
        data = snapshot(api, args.repository, args.pull_request)
        if args.save_snapshot is not None:
            with args.save_snapshot.open("x", encoding="utf-8") as handle:
                json.dump(data, handle, indent=2, sort_keys=True)
                handle.write("\n")

    findings, identities = evaluate(args.root.resolve(), data, args.certified, args.tag_candidate,
                                    args.wiki, args.wiki_revision, set(args.allow_open))
    print(f"Release readiness for {args.repository} #{args.pull_request} "
          f"({data.get('head_ref')} into {data.get('base_ref')}, read {data.get('captured_at')})")
    for label, value in identities.items():
        print(f"  {label + ':':<16}{value or '-'}")
    if args.allow_open:
        print(f"  {'allowed open:':<16}{', '.join(f'#{n}' for n in sorted(set(args.allow_open)))}")
    for finding in findings:
        print(f"  - {finding}")
    print("RESULT: " + ("NOT READY" if findings else "READY"))
    return 1 if findings else 0


def main(argv: list[str] | None = None, api: ReadinessApi | None = None) -> int:
    args = parser().parse_args(argv)
    try:
        return run(args, api)
    except (release.ReleaseError, OSError, urllib.error.URLError, ValueError, KeyError,
            TypeError) as error:
        print(f"ERROR: {error}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
