#!/usr/bin/env python3
"""Verify, describe, package and check a release of this repository.

Every subcommand reads the release from its annotated tag, so a step cannot run
against a different commit from the one the tag names:

- verify TAG: the tag exists, is annotated and equals "v" + VERSION at the
  tagged commit; CHANGELOG.md at that commit has a dated section for the
  version; the commit is reachable from origin/main; and, with --repository,
  the required check "Repository and module checks" concluded success on that
  exact commit.
- notes TAG: prints the CHANGELOG.md section of the version, the text the
  GitHub release carries.
- is-prerelease TAG: prints "true" when the version has a pre-release suffix,
  such as 1.2.0-rc.1, and "false" otherwise, so the release is published with
  the matching GitHub pre-release flag.
- bundle TAG --out DIR: writes git archive output of the tag as .zip and
  .tar.gz, named VBA-EXCEL_UI-<version>, and a SHA256SUMS file. git archive
  honours the export-ignore attributes in .gitattributes, and the bundle is
  refused if an excluded path such as AGENTS.md is still in it.
- verify-published TAG --repository OWNER/NAME --dir DIR [--evidence DIR]
  [--asset-file PATH] [--asset NAME=SHA256] [--draft]: the GitHub release for
  the tag exists and is published (with --draft: exactly one draft release
  names the tag), its pre-release flag matches the version, its body equals
  the notes, and its assets are exactly the files in DIR/SHA256SUMS, that file,
  and each declared asset, all with matching SHA-256 values. --evidence
  declares the evidence checksum file in a folder and every file it lists;
  --asset-file declares a local file, such as a workbook, by its own SHA-256.
- bundle-diff TAG [--to REVISION]: compares the source archive of a previous
  release tag with the one REVISION would produce (default HEAD, so it can run
  before tagging): the paths added and removed and the size of each .zip. It
  only reports; read it before tagging.
- ready TAG --repository OWNER/NAME --wiki DIR [--allow-open N]: run locally
  before the tag is pushed. Everything verify checks, and: the tagged commit is
  the merge commit of a pull request into main, with the tree of that pull
  request's head; the latest Codex review state on that pull request completed
  on exactly its head with no unresolved finding; the rules on main still
  dismiss stale approvals, require resolved review threads and require the
  required check as a strict check; the version's milestone holds no open
  issue or pull request other than those allowed with --allow-open, and no P1
  issue is open; no blocking security alert is open and every alert list can
  be read; every check run on the tagged commit passed, and so did the latest
  run on main of each workflow in MAIN_WORKFLOWS; every commit since the
  previous release tag is mine or a GitHub bot's; and the Wiki clone in DIR is
  clean and tracks the version.
- evidence TAG --bundle DIR --repository OWNER/NAME --out DIR: binds the Excel
  certification bundle in DIR to the tag (tools/release_evidence.py). The tag
  must be annotated and name no branch, the bundle must pass every check of
  tools/check_excel_evidence.py, only documentation may differ between the
  certified commit and the tagged one, the module digests must match, and the
  required check must have concluded success on the tagged commit. It writes
  VBA-EXCEL_UI-<version>-evidence.json and .txt, copies of certification.json
  and certification.txt, and VBA-EXCEL_UI-<version>-evidence-SHA256SUMS.txt.

The GitHub REST API is read with the token in GITHUB_TOKEN, when set. Nothing
here writes to GitHub: the release workflow creates the release with gh.

Exit status: 0 when every check passed (verify without --repository prints
INCOMPLETE and also exits 0), 1 when a check failed, 2 for a usage, Git or
network error.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import subprocess
import sys
import tarfile
import tempfile
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from collections.abc import Iterable
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Any, Protocol

import check_excel_evidence
import release_evidence
import wiki_badges
from check_repo import RELEASE_HEADING_RE, changelog_section_body, rendered_markdown_lines

ROOT = Path(__file__).resolve().parents[1]
API = "https://api.github.com"
PROJECT = "VBA-EXCEL_UI"
REQUIRED_CHECK = "Repository and module checks"
CHECK_APP = "github-actions"
SUMS = "SHA256SUMS"

# Paths that .gitattributes marks export-ignore and that a source archive must
# therefore never contain. A directory is written with its trailing slash.
EXCLUDED_FROM_ARCHIVE = ("AGENTS.md", ".github/")

# The lower-case tag form that RELEASING.md requires: "v" and a SemVer number.
TAG_RE = re.compile(
    r"^v(?P<version>[0-9]+\.[0-9]+\.[0-9]+(?:-[0-9A-Za-z.\-]+)?(?:\+[0-9A-Za-z.\-]+)?)$")

# Check-run conclusions that do not count against a release: a cancelled or
# skipped run neither passed nor failed. Every other completed conclusion
# other than success is a failure.
NOT_FAILED = {"success", "cancelled", "skipped"}

# ready: the workflows whose latest completed run on main counts, because they
# also, or only, run on a schedule and can fail without a pull request.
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
ALERT_SOURCES = {"code scanning": "code-scanning", "Dependabot": "dependabot",
                 "secret scanning": "secret-scanning"}
BLOCKING_SEVERITIES = {"high", "critical"}
CODEX_LOGIN = "chatgpt-codex-connector[bot]"
CODEX_STATE_RE = re.compile(r"<!--\s*codex-review-state:v1\s+(\{.*?\})\s*-->", re.DOTALL)
PAGE = 100

SUM_LINE_RE = re.compile(r"^(?P<hash>[0-9a-f]{64})  (?P<name>[^/\s][^/]*)$")

# A declared extra asset: a file name without a directory, "=", and a SHA-256.
EXTRA_ASSET_RE = re.compile(r"^(?P<name>[^/\s=][^/=]*)=(?P<hash>[0-9A-Fa-f]{64})$")


class ReleaseError(Exception):
    """A problem that stops a subcommand before it can decide anything."""


class NotFound(Exception):
    """The GitHub API answered 404."""


class Api(Protocol):
    """The two GitHub requests this tool makes; tests inject a fake."""

    def get_json(self, path: str) -> Any:
        """Return the decoded JSON at an API path; raise NotFound on 404."""

    def download(self, url: str) -> bytes:
        """Return the bytes of a release asset from its API URL."""


@dataclass
class GitHubApi:
    """The GitHub REST API, read with an optional token."""

    token: str
    base: str = API

    def headers(self, accept: str) -> dict[str, str]:
        return {"Accept": accept, "X-GitHub-Api-Version": "2022-11-28",
                "User-Agent": f"{PROJECT}-release-tool"}

    def open(self, url: str, accept: str) -> bytes:
        request = urllib.request.Request(url, headers=self.headers(accept))
        if self.token:
            # An asset download redirects to a storage host that must not
            # receive the token, and an unredirected header is not forwarded.
            request.add_unredirected_header("Authorization", f"Bearer {self.token}")
        try:
            with urllib.request.urlopen(request, timeout=60) as response:
                data: bytes = response.read()
                return data
        except urllib.error.HTTPError as error:
            if error.code == 404:
                raise NotFound(url) from error
            raise

    def get_json(self, path: str) -> Any:
        return json.loads(self.open(self.base + path, "application/vnd.github+json"))

    def download(self, url: str) -> bytes:
        return self.open(url, "application/octet-stream")


# --------------------------------------------------------------------------
# Git


def git(root: Path, *args: str) -> subprocess.CompletedProcess[bytes]:
    return subprocess.run(["git", *args], cwd=root, capture_output=True, check=False)


def git_text(root: Path, *args: str) -> str:
    """Run Git and return its output, or raise ReleaseError when it fails."""
    result = git(root, *args)
    if result.returncode != 0:
        detail = result.stderr.decode("utf-8", errors="replace").strip()
        raise ReleaseError(f"git {' '.join(args)} failed: {detail}")
    return result.stdout.decode("utf-8")


def tag_version(tag: str) -> str:
    """Return the version a tag names, or raise ReleaseError for another form."""
    match = TAG_RE.match(tag)
    if not match:
        raise ReleaseError(f"{tag!r} is not a release tag; expected a lower-case 'vX.Y.Z'")
    return match.group("version")


def is_prerelease(version: str) -> bool:
    """Return True when a SemVer version has a pre-release suffix.

    Build metadata after "+" is not a pre-release, so 1.2.0+build.5 is stable
    and 1.2.0-rc.1+build.5 is not.
    """
    return "-" in version.partition("+")[0]


def tag_commit(root: Path, tag: str) -> tuple[str, str] | None:
    """Return (object type, commit SHA) of a tag, or None when it does not exist."""
    ref = f"refs/tags/{tag}"
    if git(root, "rev-parse", "--verify", "--quiet", ref).returncode != 0:
        return None
    kind = git_text(root, "cat-file", "-t", ref).strip()
    sha = git_text(root, "rev-parse", "--verify", f"{ref}^{{commit}}").strip()
    return kind, sha


def file_at(root: Path, sha: str, path: str) -> str | None:
    """Return a file's text at a commit, or None when the commit lacks it."""
    result = git(root, "show", f"{sha}:{path}")
    if result.returncode != 0:
        return None
    return result.stdout.decode("utf-8")


# --------------------------------------------------------------------------
# Changelog


def release_heading(changelog: str, version: str) -> tuple[int, str] | None:
    """Return (line number, date) of the version's release heading, if any."""
    for n, line in rendered_markdown_lines(changelog):
        heading = RELEASE_HEADING_RE.match(line)
        if heading and heading.group("version") == version:
            return n, heading.group("date")
    return None


def release_notes(changelog: str, version: str) -> str | None:
    """Return the body of the version's changelog section, or None."""
    found = release_heading(changelog, version)
    return changelog_section_body(changelog, found[0]) if found else None


def tag_notes(root: Path, tag: str) -> str:
    """Return the changelog section of a tag's version, read at the tagged commit."""
    version = tag_version(tag)
    resolved = tag_commit(root, tag)
    if resolved is None:
        raise ReleaseError(f"tag {tag} does not exist")
    changelog = file_at(root, resolved[1], "CHANGELOG.md")
    notes = release_notes(changelog, version) if changelog is not None else None
    if notes is None:
        raise ReleaseError(f"CHANGELOG.md at {tag} has no section for {version}")
    return notes


def normalized_notes(text: str) -> str:
    """Compare release bodies without line-ending or end-of-text differences."""
    return text.replace("\r\n", "\n").strip()


# --------------------------------------------------------------------------
# verify


def local_findings(root: Path, tag: str, main_ref: str) -> tuple[list[str], str | None]:
    """Return the findings Git can decide, and the tagged commit when it exists."""
    version = tag_version(tag)
    resolved = tag_commit(root, tag)
    if resolved is None:
        return [f"tag {tag} does not exist"], None
    kind, sha = resolved
    findings: list[str] = []
    if kind != "tag":
        findings.append(f"tag {tag} is a lightweight tag; a release tag must be annotated "
                        "(git tag -a)")

    raw = file_at(root, sha, "VERSION")
    if raw is None:
        findings.append(f"VERSION does not exist at {sha}")
    elif raw.strip() != version:
        findings.append(f"tag {tag} does not match VERSION {raw.strip()!r} at {sha}; "
                        f"expected tag v{raw.strip()}")

    changelog = file_at(root, sha, "CHANGELOG.md")
    heading = release_heading(changelog, version) if changelog is not None else None
    if changelog is None:
        findings.append(f"CHANGELOG.md does not exist at {sha}")
    elif heading is None:
        findings.append(f"CHANGELOG.md at {sha} has no '## [{version}] - YYYY-MM-DD' section")
    else:
        try:
            date.fromisoformat(heading[1])
        except ValueError:
            findings.append(f"CHANGELOG.md at {sha}: [{version}] has an invalid date {heading[1]!r}")
        if release_notes(changelog, version) is None:
            findings.append(f"CHANGELOG.md at {sha}: the [{version}] section is empty")

    if git(root, "rev-parse", "--verify", "--quiet", f"{main_ref}^{{commit}}").returncode != 0:
        findings.append(f"{main_ref} does not exist; fetch it before verifying")
    elif git(root, "merge-base", "--is-ancestor", sha, main_ref).returncode != 0:
        findings.append(f"{sha} is not reachable from {main_ref}; tag only a commit on main")
    return findings, sha


def required_check_runs(api: Api, repository: str, sha: str) -> list[dict[str, Any]]:
    """The latest runs of the required check on exactly this commit.

    Only the latest run of each check suite is read, so a job that failed and
    then passed on a re-run counts as passed. Runs from apps other than GitHub
    Actions are ignored, because any app with checks access can name a run.
    """
    query = urllib.parse.urlencode({"check_name": REQUIRED_CHECK, "filter": "latest",
                                    "per_page": "100"})
    data = api.get_json(f"/repos/{repository}/commits/{sha}/check-runs?{query}")
    if not isinstance(data, dict) or not isinstance(data.get("check_runs"), list):
        raise ReleaseError("the check-runs endpoint did not return a check_runs list")
    runs: list[dict[str, Any]] = data["check_runs"]
    if int(data.get("total_count", len(runs))) > len(runs):
        raise ReleaseError(f"{data.get('total_count')} check runs; refusing to judge a partial list")

    return [run for run in runs
            if run.get("name") == REQUIRED_CHECK and run.get("head_sha") == sha
            and (run.get("app") or {}).get("slug") == CHECK_APP]


def run_findings(relevant: list[dict[str, Any]], sha: str) -> list[str]:
    """Require one of the required check's runs to have concluded success, and none to have failed."""
    if not relevant:
        return [f"no '{REQUIRED_CHECK}' check run exists on {sha}"]

    completed = [run for run in relevant if run.get("status") == "completed"]
    failed = sorted({str(run.get("conclusion")) for run in completed
                     if run.get("conclusion") not in NOT_FAILED})
    findings: list[str] = []
    if failed:
        findings.append(f"'{REQUIRED_CHECK}' concluded {', '.join(failed)} on {sha}")
    if not any(run.get("conclusion") == "success" for run in completed):
        states = sorted({str(run.get("conclusion") or run.get("status")) for run in relevant})
        findings.append(f"'{REQUIRED_CHECK}' has not concluded success on {sha} "
                        f"(found: {', '.join(states)})")
    return findings


def check_run_findings(api: Api, repository: str, sha: str) -> list[str]:
    """Require a successful run of the required check on exactly this commit."""
    return run_findings(required_check_runs(api, repository, sha), sha)


def verify(root: Path, tag: str, main_ref: str, api: Api | None,
           repository: str | None) -> tuple[list[str], str | None]:
    """Return every finding, and the tagged commit SHA when the tag exists."""
    findings, sha = local_findings(root, tag, main_ref)
    if sha is not None and api is not None and repository is not None:
        findings += check_run_findings(api, repository, sha)
    return findings, sha


# --------------------------------------------------------------------------
# bundle


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def render_sums(hashes: dict[str, str]) -> str:
    """Return SHA256SUMS text in the format sha256sum --check reads."""
    return "".join(f"{digest}  {name}\n" for name, digest in sorted(hashes.items()))


def parse_sums(text: str) -> dict[str, str]:
    """Return {file name: SHA-256} from SHA256SUMS text, or raise ReleaseError."""
    hashes: dict[str, str] = {}
    for n, line in enumerate(text.splitlines(), 1):
        match = SUM_LINE_RE.match(line)
        if not match:
            raise ReleaseError(f"{SUMS}:{n}: malformed line {line!r}")
        if match.group("name") in hashes or match.group("name") == SUMS:
            raise ReleaseError(f"{SUMS}:{n}: {match.group('name')} is listed more than once or "
                               "lists the sums file itself")
        hashes[match.group("name")] = match.group("hash")
    if not hashes:
        raise ReleaseError(f"{SUMS} lists no file")
    return hashes


def archive_files(path: Path) -> set[str]:
    """Return the file members of a .zip or .tar.gz archive, without directories."""
    if path.name.endswith(".zip"):
        with zipfile.ZipFile(path) as archive:
            return {name for name in archive.namelist() if not name.endswith("/")}
    with tarfile.open(path, "r:gz") as archive:
        return {member.name for member in archive.getmembers() if not member.isdir()}


def archive_findings(name: str, members: Iterable[str], prefix: str) -> list[str]:
    """Return problems with an archive's member list."""
    findings: list[str] = []
    files = sorted(members)
    outside = [member for member in files if not member.startswith(prefix)]
    if outside:
        findings.append(f"{name}: {len(outside)} member(s) outside {prefix}, such as {outside[0]}")
    inside = {member[len(prefix):] for member in files if member.startswith(prefix)}
    for excluded in EXCLUDED_FROM_ARCHIVE:
        hits = sorted(member for member in inside
                      if member == excluded or (excluded.endswith("/") and member.startswith(excluded)))
        if hits:
            findings.append(f"{name}: contains {hits[0]}, which .gitattributes marks export-ignore")
    if "VERSION" not in inside:
        findings.append(f"{name}: does not contain VERSION")
    return findings


def bundle(root: Path, tag: str, out: Path) -> list[Path]:
    """Write the source archives and SHA256SUMS for a tag and return their paths."""
    version = tag_version(tag)
    if tag_commit(root, tag) is None:
        raise ReleaseError(f"tag {tag} does not exist")
    # git archive runs in root, so a relative path would be read from there
    # while the directory is created here. Resolve it against the caller.
    out = out.resolve()
    if out.exists() and any(out.iterdir()):
        raise ReleaseError(f"{out} is not empty; bundle into a new directory")
    out.mkdir(parents=True, exist_ok=True)

    stem = f"{PROJECT}-{version}"
    prefix = f"{stem}/"
    written: list[Path] = []
    for fmt, suffix in (("zip", ".zip"), ("tar.gz", ".tar.gz")):
        target = out / f"{stem}{suffix}"
        git_text(root, "archive", f"--format={fmt}", f"--prefix={prefix}",
                 f"--output={target}", f"refs/tags/{tag}")
        written.append(target)

    contents = [archive_files(path) for path in written]
    findings = [finding for path, files in zip(written, contents, strict=True)
                for finding in archive_findings(path.name, files, prefix)]
    if contents[0] != contents[1]:
        findings.append(f"{written[0].name} and {written[1].name} hold different files")
    if findings:
        raise ReleaseError("; ".join(findings))

    sums = out / SUMS
    sums.write_text(render_sums({path.name: sha256_bytes(path.read_bytes()) for path in written}),
                    encoding="utf-8", newline="\n")
    return [*written, sums]


def archive_listing(root: Path, revision: str, folder: Path) -> tuple[set[str], int]:
    """Return the files and the .zip size of git archive output for a revision."""
    target = folder / f"{len(list(folder.iterdir()))}.zip"
    git_text(root, "archive", "--format=zip", "--prefix=x/", f"--output={target.resolve()}", revision)
    return {name[2:] for name in archive_files(target)}, target.stat().st_size


def bundle_diff(root: Path, previous: str, revision: str) -> str:
    """Report the paths added and removed, and the .zip size change, since a release tag."""
    if tag_commit(root, previous) is None:
        raise ReleaseError(f"tag {previous} does not exist")
    sha = git_text(root, "rev-parse", "--verify", f"{revision}^{{commit}}").strip()
    with tempfile.TemporaryDirectory() as folder:
        before, before_size = archive_listing(root, f"refs/tags/{previous}", Path(folder))
        after, after_size = archive_listing(root, sha, Path(folder))
    added, removed = sorted(after - before), sorted(before - after)
    change = (after_size - before_size) / before_size * 100 if before_size else 0.0
    lines = [f"Bundle diff {previous} -> {revision} ({sha[:12]})",
             f"  files: {len(before)} -> {len(after)}",
             f"  zip size: {before_size:,} -> {after_size:,} bytes ({change:+.1f}%)",
             f"  added ({len(added)}):", *[f"    + {path}" for path in added],
             f"  removed ({len(removed)}):", *[f"    - {path}" for path in removed]]
    return "\n".join(lines) + "\n"


# --------------------------------------------------------------------------
# verify-published


def release_state_findings(release: dict[str, Any], tag: str, notes: str, draft: bool = False) -> list[str]:
    """Return problems with a release's state, flags and body."""
    findings: list[str] = []
    if release.get("draft") and not draft:
        findings.append(f"the release for {tag} is still a draft")
    if draft and not release.get("draft"):
        findings.append(f"the release for {tag} is not a draft")
    if release.get("tag_name") != tag:
        findings.append(f"the release names tag {release.get('tag_name')!r}, not {tag}")
    expected_prerelease = is_prerelease(tag_version(tag))
    if bool(release.get("prerelease")) != expected_prerelease:
        findings.append(f"the release for {tag} is marked "
                        f"{'a pre-release' if release.get('prerelease') else 'a stable release'}, "
                        f"but its version is {'a pre-release' if expected_prerelease else 'stable'}")
    if normalized_notes(str(release.get("body") or "")) != normalized_notes(notes):
        findings.append(f"the release body differs from the CHANGELOG.md section for {tag}")
    return findings


def draft_release(api: Api, repository: str, tag: str) -> tuple[dict[str, Any] | None, list[str]]:
    """Find the one draft release that names the tag.

    A draft has no tag endpoint until it is published, so the drafts are read
    from the release list, newest first.
    """
    listed = api.get_json(f"/repos/{repository}/releases?per_page=100")
    if not isinstance(listed, list):
        raise ReleaseError("the release list endpoint did not return a list")
    drafts = [r for r in listed if isinstance(r, dict) and r.get("draft") and r.get("tag_name") == tag]
    if not drafts:
        return None, [f"no draft GitHub release exists for {tag}"]
    if len(drafts) > 1:
        return None, [f"{len(drafts)} draft GitHub releases exist for {tag}; delete all but one"]
    return drafts[0], []


def published_findings(api: Api, repository: str, tag: str, notes: str,
                       sums_text: str, extras: dict[str, str] | None = None,
                       draft: bool = False) -> list[str]:
    """Compare the GitHub release with the notes, SHA256SUMS and extras.

    extras maps each additional expected asset, such as a hand-built workbook,
    to the SHA-256 recorded for it in the evidence record. The release must
    hold exactly the bundle, SHA256SUMS and those assets. With draft, the
    release checked is the draft for the tag, before it is published.
    """
    expected = parse_sums(sums_text)
    declared = dict(extras or {})
    clashes = sorted(name for name in declared if name in expected or name == SUMS)
    if clashes:
        raise ReleaseError(f"--asset {clashes[0]} is already part of the bundle")
    if draft:
        found, missing = draft_release(api, repository, tag)
        if found is None:
            return missing
        release: Any = found
    else:
        try:
            release = api.get_json(f"/repos/{repository}/releases/tags/{urllib.parse.quote(tag, safe='')}")
        except NotFound:
            return [f"no published GitHub release exists for {tag}"]
    if not isinstance(release, dict):
        raise ReleaseError("the release endpoint did not return an object")

    findings = release_state_findings(release, tag, notes, draft)
    assets: dict[str, dict[str, Any]] = {str(asset.get("name")): asset
                                         for asset in release.get("assets") or []}
    wanted = set(expected) | {SUMS} | set(declared)
    for name in sorted(wanted - set(assets)):
        findings.append(f"asset {name} is missing from the release")
    for name in sorted(set(assets) - wanted):
        findings.append(f"asset {name} is neither listed in {SUMS} nor declared with --asset")

    for name in sorted(wanted & set(assets)):
        asset = assets[name]
        if asset.get("state", "uploaded") != "uploaded":
            findings.append(f"asset {name} is in state {asset.get('state')!r}, not uploaded")
            continue
        actual = sha256_bytes(api.download(str(asset["url"])))
        if name == SUMS:
            want, source = sha256_bytes(sums_text.encode("utf-8")), f"the local {SUMS}"
        elif name in declared:
            want, source = declared[name], "--asset"
        else:
            want, source = expected[name], SUMS
        if actual != want:
            findings.append(f"asset {name} has SHA-256 {actual}; {source} expects {want}")
        digest = asset.get("digest")
        if isinstance(digest, str) and digest.startswith("sha256:") and digest[7:] != actual:
            findings.append(f"asset {name}: GitHub reports {digest}, but the download hashes to {actual}")
    return findings


# --------------------------------------------------------------------------
# ready


def paged(api: Api, path: str) -> list[dict[str, Any]]:
    """Every item of a paginated REST list."""
    items: list[dict[str, Any]] = []
    page = 1
    joiner = "&" if "?" in path else "?"
    while True:
        batch = api.get_json(f"{path}{joiner}per_page={PAGE}&page={page}")
        if not isinstance(batch, list):
            raise ReleaseError(f"{path.split('?', 1)[0]} did not return a list")
        items += batch
        if len(batch) < PAGE:
            return items
        page += 1


def merged_pull(api: Api, repository: str, sha: str) -> tuple[dict[str, Any] | None, list[str]]:
    """The pull request into main whose merge commit is the tagged commit."""
    pulls = api.get_json(f"/repos/{repository}/commits/{sha}/pulls")
    if not isinstance(pulls, list):
        raise ReleaseError("the commit pulls endpoint did not return a list")
    merged = [p for p in pulls if isinstance(p, dict) and p.get("merge_commit_sha") == sha
              and p.get("merged_at") and (p.get("base") or {}).get("ref") == "main"]
    if len(merged) != 1:
        return None, [f"{sha} is not the merge commit of a pull request into main; "
                      "tag the merge commit of the last pull request"]
    return merged[0], []


def codex_findings(comments: list[dict[str, Any]], head: str, number: Any) -> list[str]:
    """The latest Codex review state must have completed on exactly the head, with nothing unresolved."""
    states: list[tuple[str, dict[str, Any]]] = []
    for comment in comments:
        if (comment.get("user") or {}).get("login") != CODEX_LOGIN:
            continue
        match = CODEX_STATE_RE.search(str(comment.get("body") or ""))
        try:
            state = json.loads(match.group(1)) if match else None
        except json.JSONDecodeError:
            state = None
        if isinstance(state, dict):
            states.append((str(comment.get("updated_at") or ""), state.get("code_review") or {}))
    if not states:
        return [f"pull request #{number} has no Codex review state; no review of {head} has completed"]
    review = sorted(states, key=lambda item: item[0])[-1][1]
    findings: list[str] = []
    if review.get("status") != "completed":
        findings.append(f"the Codex review of #{number} has not completed (status: {review.get('status')})")
    if review.get("commit_sha") != head:
        findings.append(f"the Codex review of #{number} is stale: it reviewed {review.get('commit_sha')}, "
                        f"the head is {head}")
    if review.get("has_unresolved_findings") is not False:
        findings.append(f"the Codex review of #{number} reports unresolved findings")
    return findings


def pull_findings(root: Path, api: Api, repository: str, sha: str) -> tuple[list[str], str | None]:
    """The tagged commit must merge a reviewed pull request and carry exactly its head's tree."""
    pull, findings = merged_pull(api, repository, sha)
    if pull is None:
        return findings, None
    number, head = pull.get("number"), str((pull.get("head") or {}).get("sha") or "")
    if git(root, "cat-file", "-e", f"{head}^{{commit}}").returncode != 0:
        return [f"the head {head} of #{number} is not in the local clone; fetch it"], head
    if git_text(root, "rev-parse", f"{head}^{{tree}}") != git_text(root, "rev-parse", f"{sha}^{{tree}}"):
        findings.append(f"{sha} does not carry the tree of the head {head} of #{number}")
    comments = paged(api, f"/repos/{repository}/issues/{number}/comments")
    findings += codex_findings(comments, head, number)
    return findings, f"#{number} at {head}"


def rule_findings(rules: list[dict[str, Any]]) -> list[str]:
    """main must keep the review and check rules a release relies on."""
    findings: list[str] = []
    pull_rules = [rule.get("parameters") or {} for rule in rules if rule.get("type") == "pull_request"]
    if not any(params.get("dismiss_stale_reviews_on_push") is True for params in pull_rules):
        findings.append("the rules on main do not dismiss stale approvals on push")
    if not any(params.get("required_review_thread_resolution") is True for params in pull_rules):
        findings.append("the rules on main do not require resolved review threads")
    strict = [rule.get("parameters") or {} for rule in rules
              if rule.get("type") == "required_status_checks"
              and (rule.get("parameters") or {}).get("strict_required_status_checks_policy") is True]
    if not any(check.get("context") == REQUIRED_CHECK
               for params in strict for check in params.get("required_status_checks") or []):
        findings.append(f"the rules on main do not require '{REQUIRED_CHECK}' as a strict status check")
    return findings


def issue_findings(api: Api, repository: str, version: str, allowed: set[int]) -> list[str]:
    """An open item in the version's milestone, or an open P1 issue anywhere."""
    findings: list[str] = []
    milestones = [m for m in paged(api, f"/repos/{repository}/milestones?state=open")
                  if str(m.get("title") or "") == f"v{version}"
                  or str(m.get("title") or "").startswith(f"v{version} ")]
    if not milestones:
        findings.append(f"no open milestone is titled v{version}")
    elif len(milestones) > 1:
        titles = ", ".join(repr(m.get("title")) for m in milestones)
        findings.append(f"{len(milestones)} open milestones match v{version}: {titles}")
    else:
        title = milestones[0].get("title")
        for item in paged(api, f"/repos/{repository}/issues?milestone={milestones[0].get('number')}&state=open"):
            if item.get("number") not in allowed:
                kind = "pull request" if "pull_request" in item else "issue"
                findings.append(f"{kind} #{item.get('number')} is still open in milestone {title!r}: "
                                f"{item.get('title')}")
    for item in paged(api, f"/repos/{repository}/issues?labels=P1&state=open"):
        if "pull_request" not in item:
            findings.append(f"P1 issue #{item.get('number')} is open: {item.get('title')}")
    return findings


def alert_blocks(source: str, alert: dict[str, Any]) -> tuple[bool, str]:
    """Whether an open alert blocks a release, and how to name it."""
    rule = alert.get("rule") or {}
    advisory = alert.get("security_advisory") or {}
    if source == "code scanning":
        severity = str(rule.get("security_severity_level") or rule.get("severity") or "").lower()
        blocking = (severity in BLOCKING_SEVERITIES if rule.get("security_severity_level")
                    else severity == "error")
        subject = f"{(alert.get('tool') or {}).get('name')} {rule.get('id')}"
    elif source == "Dependabot":
        severity = str(advisory.get("severity") or "").lower()
        blocking = severity in BLOCKING_SEVERITIES
        subject = f"{((alert.get('dependency') or {}).get('package') or {}).get('name')} {advisory.get('ghsa_id')}"
    else:
        severity, blocking = "secret", True
        subject = str(alert.get("secret_type_display_name") or alert.get("secret_type"))
    return blocking, f"#{alert.get('number')} ({severity}): {subject} {alert.get('html_url') or ''}".rstrip()


def alert_findings(api: Api, repository: str) -> list[str]:
    """An unreadable alert list, or an open alert severe enough to block.

    A dismissed alert is a recorded decision and does not block.
    """
    findings: list[str] = []
    for source, path in ALERT_SOURCES.items():
        try:
            if source == "Dependabot":
                # This list pages by cursor only and refuses a page parameter,
                # so it is read in one request; a full page is refused.
                alerts = api.get_json(f"/repos/{repository}/{path}/alerts?state=open&per_page={PAGE}")
                if not isinstance(alerts, list):
                    raise ReleaseError(f"{path} alerts did not return a list")
                if len(alerts) >= PAGE:
                    findings.append(f"{PAGE} or more open {source} alerts; read them on GitHub")
                    continue
            else:
                alerts = paged(api, f"/repos/{repository}/{path}/alerts?state=open")
        except (NotFound, urllib.error.HTTPError) as error:
            findings.append(f"the {source} alerts cannot be read (HTTP {getattr(error, 'code', 404)}); "
                            "use a token with access to them and make sure the feature is on")
            continue
        for alert in alerts:
            blocking, named = alert_blocks(source, alert)
            if blocking:
                findings.append(f"open {source} alert {named}")
    return findings


def check_findings(api: Api, repository: str, sha: str) -> list[str]:
    """A check run on the tagged commit, or a latest run on main, that did not pass."""
    data = api.get_json(f"/repos/{repository}/commits/{sha}/check-runs?filter=latest&per_page={PAGE}")
    if not isinstance(data, dict) or not isinstance(data.get("check_runs"), list):
        raise ReleaseError("the check-runs endpoint did not return a check_runs list")
    runs: list[dict[str, Any]] = data["check_runs"]
    if int(data.get("total_count", len(runs))) > len(runs):
        raise ReleaseError(f"{data.get('total_count')} check runs; refusing to judge a partial list")
    findings: list[str] = []
    for run in runs:
        name = run.get("name")
        if name == REQUIRED_CHECK and (run.get("app") or {}).get("slug") == CHECK_APP:
            continue  # judged by the required-check rule
        if run.get("status") != "completed":
            findings.append(f"check run {name!r} on {sha} is still {run.get('status')}")
        elif run.get("conclusion") not in PASSING_CONCLUSIONS:
            findings.append(f"check run {name!r} concluded {run.get('conclusion')} on {sha} "
                            f"{run.get('html_url') or ''}".rstrip())
    for workflow in MAIN_WORKFLOWS:
        data = api.get_json(f"/repos/{repository}/actions/workflows/{workflow}/runs"
                            f"?branch=main&status=completed&per_page={PAGE}")
        listed = data.get("workflow_runs") if isinstance(data, dict) else None
        if not isinstance(listed, list):
            raise ReleaseError(f"the runs endpoint of {workflow} did not return a list")
        # The branch filter matches a name only, so a fork's pull request from
        # a branch called main would match too; only this repository's runs
        # that no pull request started count. The runs are newest first.
        own = [run for run in listed
               if not str(run.get("event") or "").startswith("pull_request")
               and str((run.get("head_repository") or {}).get("full_name") or "").lower() == repository.lower()]
        if not own:
            findings.append(f"{workflow} has no completed run on main")
        elif own[0].get("conclusion") not in PASSING_CONCLUSIONS:
            findings.append(f"the latest run of {workflow} on main ({own[0].get('event')}, "
                            f"{own[0].get('created_at')}) concluded {own[0].get('conclusion')} "
                            f"{own[0].get('html_url') or ''}".rstrip())
    return findings


def author_findings(root: Path, tag: str, sha: str) -> tuple[list[str], str | None]:
    """Author and co-author findings for the commits since the previous release tag.

    An author address is named only when it is a GitHub noreply address, so a
    private address never reaches the report. A shallow clone hides commits
    and tags, so it is refused rather than judged.
    """
    if git_text(root, "rev-parse", "--is-shallow-repository").strip() == "true":
        return ["the clone is shallow, so the commits since the previous tag cannot all be read; "
                "run git fetch --unshallow --tags origin"], None
    described = git(root, "describe", "--tags", "--abbrev=0", "--match", "v[0-9]*", "--exclude", tag, sha)
    previous = described.stdout.decode("utf-8", "replace").strip() if described.returncode == 0 else None
    span = f"{previous}..{sha}" if previous else sha
    log = git_text(root, "log", "--no-merges", "--format=%H%x00%an%x00%ae%x00%B%x1e", span)
    findings: list[str] = []
    for record in log.split("\x1e"):
        if not record.strip():
            continue
        commit, name, email, body = record.strip("\n").split("\x00", 3)
        if email != OWNER_EMAIL and not BOT_EMAIL_RE.match(email):
            shown = email if NOREPLY_RE.search(email) else "an address that is not a GitHub noreply address"
            findings.append(f"commit {commit[:12]} is authored by {name} with {shown}")
        if any(ASSISTANT_EMAIL_RE.search(address.strip()) for address in CO_AUTHOR_RE.findall(body)):
            findings.append(f"commit {commit[:12]} has a Co-Authored-By trailer that credits an assistant")
    return findings, previous


def wiki_findings(wiki: Path, version: str) -> tuple[list[str], str | None]:
    """The Wiki clone must be clean, at a readable commit, and track the version."""
    if not wiki.is_dir():
        return [f"the Wiki clone {wiki} does not exist"], None
    findings = [f"Wiki: {finding.strip()}" for finding in wiki_badges.check_wiki(str(wiki), "v" + version)]
    revision = wiki_badges.wiki_revision(str(wiki))
    if revision is None:
        findings.append(f"the Wiki revision of {wiki} cannot be read; a Wiki result without its commit "
                        "is not release evidence")
    status = git(wiki, "status", "--porcelain", "--untracked-files=all")
    if status.returncode != 0 or status.stdout.strip():
        findings.append(f"the Wiki clone {wiki} has uncommitted changes")
    return findings, revision


def ready(root: Path, tag: str, main_ref: str, api: Api, repository: str, wiki: Path,
          allowed: set[int]) -> tuple[list[str], dict[str, str | None]]:
    """Return every finding against pushing the tag, and the identities the report names."""
    findings, sha = verify(root, tag, main_ref, api, repository)
    names: dict[str, str | None] = {"tagged": sha, "pull request": None, "previous tag": None, "Wiki": None}
    if sha is None:
        return findings, names
    reviewed, names["pull request"] = pull_findings(root, api, repository, sha)
    findings += reviewed
    rules = api.get_json(f"/repos/{repository}/rules/branches/main")
    findings += rule_findings(rules if isinstance(rules, list) else [])
    version = tag_version(tag)
    findings += issue_findings(api, repository, version, allowed)
    findings += alert_findings(api, repository)
    findings += check_findings(api, repository, sha)
    authored, names["previous tag"] = author_findings(root, tag, sha)
    findings += authored
    wiki_found, names["Wiki"] = wiki_findings(wiki, version)
    findings += wiki_found
    return findings, names


# --------------------------------------------------------------------------
# evidence


def static_check(api: Api, repository: str, sha: str) -> tuple[dict[str, Any] | None, list[str]]:
    """The successful run of the required check on the commit, or the findings against it."""
    runs = required_check_runs(api, repository, sha)
    findings = run_findings(runs, sha)
    if findings:
        return None, findings
    run = next(run for run in runs if run.get("status") == "completed" and run.get("conclusion") == "success")
    return {"name": REQUIRED_CHECK, "id": run.get("id"), "url": run.get("html_url"), "headSha": sha,
            "conclusion": "success"}, []


def release_tag(root: Path, tag: str) -> tuple[str, str]:
    """The version and the commit of an annotated tag that names no branch."""
    version = tag_version(tag)
    resolved = tag_commit(root, tag)
    if resolved is None:
        raise ReleaseError(f"tag {tag} does not exist")
    kind, sha = resolved
    if kind != "tag":
        raise ReleaseError(f"tag {tag} is a lightweight tag; a release tag must be annotated (git tag -a)")
    if git(root, "show-ref", "--verify", "--quiet", f"refs/heads/{tag}").returncode == 0:
        raise ReleaseError(f"{tag} names both a tag and a branch; refusing an ambiguous source")
    return version, sha


def evidence(root: Path, tag: str, folder: Path, out: Path, api: Api,
             repository: str) -> tuple[list[Path], list[str]]:
    """Write the release evidence of a tag, or return the findings that refuse it."""
    version, sha = release_tag(root, tag)
    out = out.resolve()
    if out.exists() and any(out.iterdir()):
        raise ReleaseError(f"{out} is not empty; write the evidence into a new directory")
    if not folder.is_dir():
        raise ReleaseError(f"{folder} is not a folder")
    check, findings = static_check(api, repository, sha)
    stem = f"{PROJECT}-{version}"
    try:
        policy = release_evidence.tagged_policy(root, sha)
        published = {name: f"{stem}-{name}" for name in policy.evidence_files}
        manifest, refused = release_evidence.build(root, tag, version, sha, folder, check or {}, published)
    except check_excel_evidence.EvidenceError as error:
        manifest, refused = None, [str(error)]
    except check_excel_evidence.SetupError as error:
        raise ReleaseError(str(error)) from error
    findings += refused
    if findings or manifest is None:
        return [], findings

    out.mkdir(parents=True, exist_ok=True)
    written: list[Path] = []
    for name, target in published.items():
        written.append(out / target)
        written[-1].write_bytes((folder / name).read_bytes())
    for suffix, text in ((".json", json.dumps(manifest, indent=2) + "\n"),
                         (".txt", release_evidence.render_text(manifest))):
        written.append(out / f"{stem}-evidence{suffix}")
        written[-1].write_text(text, encoding="utf-8", newline="\n")
    sums = out / f"{stem}-evidence-{SUMS}.txt"
    sums.write_text(render_sums({path.name: sha256_bytes(path.read_bytes()) for path in written}),
                    encoding="utf-8", newline="\n")
    return [*written, sums], []


# --------------------------------------------------------------------------
# Command line


def extra_asset(value: str) -> tuple[str, str]:
    match = EXTRA_ASSET_RE.match(value)
    if not match:
        raise argparse.ArgumentTypeError("an asset must have the form NAME=SHA256")
    return match.group("name"), match.group("hash").lower()


def declared_assets(assets: list[tuple[str, str]], files: list[Path],
                    evidence_dir: Path | None) -> list[tuple[str, str]]:
    """Every declared asset: --asset pairs, --asset-file files and an evidence folder."""
    declared = list(assets)
    declared += [(path.name, sha256_bytes(path.read_bytes())) for path in files]
    if evidence_dir is not None:
        sums = sorted(evidence_dir.glob(f"*-evidence-{SUMS}.txt"))
        if len(sums) != 1:
            raise ReleaseError(f"{evidence_dir} holds {len(sums)} evidence checksum files; expected one")
        text = sums[0].read_text(encoding="utf-8")
        declared.append((sums[0].name, sha256_bytes(sums[0].read_bytes())))
        declared += sorted(parse_sums(text).items())
    return declared


def repository_name(value: str) -> str:
    if not re.fullmatch(r"[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+", value):
        raise argparse.ArgumentTypeError("repository must have the form owner/name")
    return value


def parser() -> argparse.ArgumentParser:
    root = argparse.ArgumentParser(description=__doc__.splitlines()[0] if __doc__ else None)
    root.add_argument("--root", type=Path, default=ROOT, help="the Git repository (default: this one)")
    commands = root.add_subparsers(dest="command", required=True)

    check = commands.add_parser("verify", help="check a tag before it is published")
    check.add_argument("tag")
    check.add_argument("--repository", type=repository_name,
                       help="owner/name; also check the required check run (reads GITHUB_TOKEN)")
    check.add_argument("--main-ref", default="origin/main",
                       help="the ref the tagged commit must be reachable from (default: origin/main)")

    prepared = commands.add_parser("ready", help="check a local tag before it is pushed")
    prepared.add_argument("tag")
    prepared.add_argument("--repository", type=repository_name, required=True,
                          help="owner/name (reads GITHUB_TOKEN)")
    prepared.add_argument("--wiki", type=Path, required=True, help="a clean clone of the Wiki")
    prepared.add_argument("--allow-open", type=int, action="append", default=[], metavar="ISSUE",
                          help="an issue of the milestone that may stay open, such as one only the "
                               "published release can close; repeat for each one")
    prepared.add_argument("--main-ref", default="origin/main",
                          help="the ref the tagged commit must be reachable from (default: origin/main)")

    notes = commands.add_parser("notes", help="print the changelog section of a tag")
    notes.add_argument("tag")

    pre = commands.add_parser("is-prerelease",
                              help="print true when the tag's version has a pre-release suffix")
    pre.add_argument("tag")

    build = commands.add_parser("bundle", help="write the source archives and SHA256SUMS")
    build.add_argument("tag")
    build.add_argument("--out", type=Path, required=True, help="a new or empty directory")

    diff = commands.add_parser("bundle-diff",
                               help="list the archive paths added and removed since a release tag")
    diff.add_argument("tag", help="the previous release tag, such as v1.1.3")
    diff.add_argument("--to", default="HEAD", help="the revision to compare (default: HEAD)")

    published = commands.add_parser("verify-published", help="check a published GitHub release")
    published.add_argument("tag")
    published.add_argument("--repository", type=repository_name, required=True,
                           help="owner/name (reads GITHUB_TOKEN)")
    published.add_argument("--dir", type=Path, required=True,
                           help="the directory that holds the bundle's SHA256SUMS")
    published.add_argument("--asset", type=extra_asset, action="append", default=[],
                           metavar="NAME=SHA256",
                           help="an additional expected asset and its SHA-256; repeat for each one")
    published.add_argument("--asset-file", type=Path, action="append", default=[], metavar="PATH",
                           help="a local file attached to the release, such as a workbook, declared "
                                "by its name and SHA-256; repeat for each one")
    published.add_argument("--evidence", type=Path, metavar="DIR",
                           help="the folder release.py evidence wrote: declares its checksum file and "
                                "every file it lists")
    published.add_argument("--draft", action="store_true",
                           help="check the draft release for the tag, before it is published")

    bound = commands.add_parser("evidence", help="bind an Excel certification bundle to the tag")
    bound.add_argument("tag")
    bound.add_argument("--bundle", type=Path, required=True,
                       help="the bundle folder tools/Certify-EXCEL_UI.ps1 wrote")
    bound.add_argument("--repository", type=repository_name, required=True,
                       help="owner/name; the required check must have passed on the tag (reads GITHUB_TOKEN)")
    bound.add_argument("--out", type=Path, required=True, help="a new or empty directory")
    return root


def run_evidence(args: argparse.Namespace, root: Path, api: Api) -> int:
    """release.py evidence: write the evidence, or print the findings that refuse it."""
    written, findings = evidence(root, args.tag, args.bundle, args.out, api, args.repository)
    print(f"Release evidence for {args.tag}")
    for finding in findings:
        print(f"  - {finding}")
    for path in written:
        print(f"  {path}")
    print("RESULT: " + ("FAIL" if findings else "PASS"))
    return 1 if findings else 0


def run_ready(args: argparse.Namespace, root: Path, api: Api) -> int:
    """release.py ready: print the identities and findings, and READY or NOT READY."""
    found, names = ready(root, args.tag, args.main_ref, api, args.repository, args.wiki,
                         set(args.allow_open))
    print(f"Release readiness for {args.tag}")
    for label, value in names.items():
        print(f"  {label + ':':<14}{value or '-'}")
    if args.allow_open:
        print(f"  {'allowed open:':<14}{', '.join(f'#{n}' for n in sorted(set(args.allow_open)))}")
    for finding in found:
        print(f"  - {finding}")
    print("RESULT: " + ("NOT READY" if found else "READY"))
    return 1 if found else 0


def run_published(args: argparse.Namespace, root: Path, api: Api) -> int:
    """release.py verify-published: compare the release with the bundle and every declared asset."""
    extras: dict[str, str] = {}
    for name, digest in declared_assets(args.asset, args.asset_file, args.evidence):
        if name in extras:
            raise ReleaseError(f"asset {name} is declared more than once")
        extras[name] = digest
    sums_text = (args.dir / SUMS).read_text(encoding="utf-8")
    findings = published_findings(api, args.repository, args.tag, tag_notes(root, args.tag), sums_text,
                                  extras, args.draft)
    print(f"{'Draft' if args.draft else 'Published'} release check for {args.tag}")
    for finding in findings:
        print(f"  - {finding}")
    print("RESULT: " + ("FAIL" if findings else "PASS"))
    return 1 if findings else 0


def run(args: argparse.Namespace, api: Api | None) -> int:
    """Run one subcommand; api is None only when no --repository was given."""
    root: Path = args.root.resolve()
    tag: str = args.tag

    if args.command == "verify":
        findings, sha = verify(root, tag, args.main_ref, api, args.repository)
        print(f"Release verification for {tag}" + (f" at {sha}" if sha else ""))
        for finding in findings:
            print(f"  - {finding}")
        if findings:
            print("RESULT: FAIL")
            return 1
        if api is None or args.repository is None:
            print(f"  '{REQUIRED_CHECK}' was not checked; pass --repository to check it")
            print("RESULT: INCOMPLETE")
            return 0
        print("RESULT: PASS")
        return 0

    if args.command == "notes":
        sys.stdout.write(tag_notes(root, tag))
        return 0

    if args.command == "is-prerelease":
        print("true" if is_prerelease(tag_version(tag)) else "false")
        return 0

    if args.command == "bundle":
        for path in bundle(root, tag, args.out):
            print(path)
        return 0

    if args.command == "bundle-diff":
        sys.stdout.write(bundle_diff(root, tag, args.to))
        return 0

    if api is None:
        raise ReleaseError(f"{args.command} needs --repository")
    if args.command == "evidence":
        return run_evidence(args, root, api)
    if args.command == "ready":
        return run_ready(args, root, api)
    return run_published(args, root, api)


def main(argv: list[str] | None = None, api: Api | None = None) -> int:
    args = parser().parse_args(argv)
    if api is None and getattr(args, "repository", None):
        api = GitHubApi(os.environ.get("GITHUB_TOKEN", ""))
    try:
        return run(args, api)
    except (ReleaseError, OSError, urllib.error.URLError, ValueError, KeyError, TypeError) as error:
        print(f"ERROR: {error}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
