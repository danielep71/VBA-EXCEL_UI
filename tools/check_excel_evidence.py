#!/usr/bin/env python3
"""Validate an Excel certification bundle against one commit.

tools/Certify-EXCEL_UI.ps1 builds a development workbook from a commit, runs
the certification runner in Excel and collects the result in a bundle folder
(docs/EXCEL.md, section Certification). This check reads that folder and the
commit, never Excel, and reports one PASS or FAIL line per check:

- every file the bundle needs is present;
- the session record names the commit, a clean working tree and a run in which
  every step passed, and the digests it recorded for the collected evidence
  match; under evidence schema 2 it also names the run with a GUID and the
  root tree of the commit;
- the source digests equal the SHA-256 of each module of the commit's
  certified configuration, with CRLF line endings as a checkout writes them,
  and the workbook held exactly those modules;
- when the policy names a workbook export, the VBA exported from the workbook
  that ran equals the commit's source (letter case of code aside, as
  tools/compare_vba_export.py compares it), its export-manifest.json binds it
  to that workbook, and the workbook still has the SHA-256 the build step
  recorded;
- the certification document reports PASS and COMPLETE with no failed or
  skipped unit, cleanup OK, certification recording OK, and the units the
  commit's certification runner runs; when it itemizes cleanup, a cleanup OK
  comes with no finding and at least one comparison made, and every
  unverified surface is listed;
- when the policy names a case manifest, the document carries the case
  inventory: the manifest's cases as expectedCases, every one of them as a case
  that started and passed exactly once and in order, and no inventory finding.
  Unit counters and the case inventory are separate parts of the verdict, so a
  document that passes the first and lacks the second is rejected;
- when the commit's manifest has an achieved_state section (#28), the document
  carries the achieved state: every observation the manifest lists as a verified
  write, a verified no-op and a verified restoration (a Ribbon that could not be
  addressed or read may be not-verifiable, with its reason), and no failed
  observation. A write that was not read back at the requested state fails the
  bundle, whatever the unit counters say;
- the RESULT line, the unit lines, any RECORDING line, the case inventory lines,
  the achieved-state lines and, when cleanup is itemized, the CLEANUP and
  UNVERIFIED lines of the text report agree with the certification document;
- the host record names Windows and the Excel version, build and bitness,
  agrees with the host the certification document reports, and records how
  the macros were enabled (msoAutomationSecurityByUI, or
  "msoAutomationSecurityLow (-Unattended)"), and no other value;
- the certification document was written during the recorded session; under
  evidence schema 2 it names the session's run and gives the time it was
  written with its UTC offset.

The evidence contract (the file names, the steps, the configuration, the
runner, the schema and the host fields) is read from
.github/excel-evidence-policy.json, or from the file --policy names; the
policy is validated before any bundle is read.

With --inventory it prints the source digests a bundle needs for the commit.

The check binds the files to each other and to the commit. It cannot prove
that Excel produced them; reviewing the report remains the operator's job.

Exit codes: 0 every check passed, 1 a check failed, 2 the check could not run
(no Git, an unknown commit, no bundle folder, or an unusable policy).
"""

from __future__ import annotations

import argparse
import functools
import hashlib
import json
import re
import subprocess
import sys
from collections.abc import Callable
from dataclasses import dataclass
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, NoReturn

import certification_manifest as manifests
import compare_vba_export as exports

ROOT = Path(__file__).resolve().parents[1]
POLICY = ROOT / ".github" / "excel-evidence-policy.json"
POLICY_SCHEMA = 1

# VBComponent.Type: standard module, class module, UserForm, document module.
STANDARD_MODULE = 1
DOCUMENT_MODULE = 100

SHA = re.compile(r"[0-9a-f]{40}")
# The run identifier tools/Certify-EXCEL_UI.ps1 writes: a GUID in its canonical lower-case form.
RUN_ID = re.compile(r"[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}")
# The first evidence schema whose bundle names its run and the commit's tree, and whose
# certification document carries the run identifier and a timestamp with its UTC offset (#46).
RUN_SCHEMA = 2
DIGEST = re.compile(r"[0-9a-f]{64}")
VB_NAME = re.compile(rb'^Attribute VB_Name = "([A-Za-z]\w*)"\r?$', re.MULTILINE)
UNIT_CALL = re.compile(r'^[ \t]*TST_CertRunUnit[ \t]+"([^"]+)"[ \t]*(?:\'.*)?$', re.MULTILINE)
RESULT_LINE = re.compile(r"^RESULT: .*$", re.MULTILINE)
UNIT_LINE = re.compile(r"^  (PASS|FAIL)  (\S+)", re.MULTILINE)
RECORDING_LINE = re.compile(r"^  RECORDING  (.*)$", re.MULTILINE)
CLEANUP_LINE = re.compile(r"^  CLEANUP  (.*)$", re.MULTILINE)
UNVERIFIED_LINE = re.compile(r"^  UNVERIFIED  (.*)$", re.MULTILINE)
EXPECTED_LINE = re.compile(r"^  EXPECTED  (\S+)  (\S+)[ \t]*$", re.MULTILINE)
CASE_LINE = re.compile(r"^  CASE  (PASS|FAIL|NO-RESULT|NO-START)  (\S+)  (\S+)(?: \| (.*))?$", re.MULTILINE)
CASES_LINE = re.compile(r"^  CASES  (.*)$", re.MULTILINE)
INVENTORY_LINE = re.compile(r"^  INVENTORY  (.*)$", re.MULTILINE)
OBSERVATIONS_LINE = re.compile(r"^  OBSERVATIONS  (.*)$", re.MULTILINE)
MISMATCH_LINE = re.compile(r"^  MISMATCH  (.*)$", re.MULTILINE)
UNVERIFIABLE_LINE = re.compile(r"^  UNVERIFIABLE  (.*)$", re.MULTILINE)
# The fields that itemize cleanup. A runner that reports one reports all three.
CLEANUP_FIELDS = ("cleanupFindings", "cleanupUnverified", "cleanupChecked")
# The fields that carry the case inventory. A runner that reports one reports all.
INVENTORY_FIELDS = ("manifestVersion", "inventory", "inventoryDetail", "expectedCases", "caseResults",
                    "inventoryFindings")
CASE_STATUSES = ("PASS", "FAIL", "NO-RESULT", "NO-START")
# The fields that carry the achieved state (#28). A runner that reports one reports all.
ACHIEVED_FIELDS = ("achieved", "achievedDetail", "achievedChecked", "achievedState", "achievedMismatches",
                   "achievedUnverifiable")
# The outcomes of one observation: confirmed by readback, failed, or not verifiable.
VERIFIED_OUTCOMES = ("verified-no-op", "verified-write")
FAILED_OUTCOMES = ("write-failed", "readback-failed", "state-mismatch", "restore-failed")
UNVERIFIABLE_OUTCOME = "not-verifiable"
CHANGE_OPERATIONS = ("hide", "show")
RESTORE_OPERATION = "restore"
ENTRY_OPERATION = "entry"
LONE_LF = re.compile(rb"(?<!\r)\n")


class EvidenceError(ValueError):
    """A bundle or commit that does not satisfy a check."""


class SetupError(RuntimeError):
    """A condition that stops the check from running at all."""


class PolicyError(SetupError):
    """An evidence policy the check cannot use."""


def require(condition: object, message: str) -> None:
    if not condition:
        raise EvidenceError(message)


# ----------------------------------------------------------------------------
# The policy
# ----------------------------------------------------------------------------
# The roles of the bundle files; the policy names the file for each.
ROLES = ("session", "host", "source_digests", "certification_json", "certification_report")
# The roles whose file is a JSON document, whatever the policy names it.
JSON_ROLES = ("session", "host", "source_digests", "certification_json")
HOST_SECTIONS = ("windows", "excel")
# How the macros of the workbook were enabled: the instance followed the Trust
# Center, or the run was unattended and set msoAutomationSecurityLow on the
# instance it started. The scripts write exactly these two values.
AUTOMATION_SECURITY = ("msoAutomationSecurityByUI", "msoAutomationSecurityLow (-Unattended)")
# The host fields the PASS line of the host check prints.
REPORTED_HOST_FIELDS = {"windows": ("caption", "version", "build"), "excel": ("version", "build", "bitness")}
POLICY_KEYS = ("description", "schema_version", "evidence_schema", "component", "manifest", "configuration",
               "certification_module", "certification_runner", "required_files", "evidence_files", "steps",
               "host_fields", "excel_matches_certification", "bitness")
# Keys a policy may leave out. A policy without case_manifest describes the contract that had no case inventory;
# one without workbook_export, the contract that did not export the workbook that ran.
OPTIONAL_POLICY_KEYS = ("case_manifest", "workbook_export")
ALL_POLICY_KEYS = POLICY_KEYS + OPTIONAL_POLICY_KEYS

STEP_NAME = re.compile(r"[a-z][a-z0-9]*(?:-[a-z0-9]+)*")
FILE_NAME = re.compile(r"[A-Za-z0-9][A-Za-z0-9._-]*")
REPOSITORY_PATH = re.compile(r"[A-Za-z0-9._-]+(?:/[A-Za-z0-9._-]+)*")
IDENTIFIER = re.compile(r"[A-Za-z][A-Za-z0-9_]*")


@dataclass(frozen=True)
class Policy:
    """The evidence contract that .github/excel-evidence-policy.json records."""

    path: Path
    schema: int
    component: str
    manifest: str
    configuration: str
    certification_module: str
    certification_runner: str
    files: dict[str, str]
    evidence_files: tuple[str, ...]
    steps: tuple[str, ...]
    host_fields: dict[str, tuple[str, ...]]
    excel_matches_certification: dict[str, str]
    bitness: tuple[str, ...]
    case_manifest: str | None = None
    workbook_export: str | None = None

    @property
    def required_files(self) -> tuple[str, ...]:
        return tuple(self.files[role] for role in ROLES)

    @property
    def json_files(self) -> tuple[str, ...]:
        return tuple(self.files[role] for role in JSON_ROLES)

    @property
    def session(self) -> str:
        return self.files["session"]

    @property
    def host(self) -> str:
        return self.files["host"]

    @property
    def digests(self) -> str:
        return self.files["source_digests"]

    @property
    def certification_json(self) -> str:
        return self.files["certification_json"]

    @property
    def certification_report(self) -> str:
        return self.files["certification_report"]


class PolicyReader:
    """Typed reads of a policy document that raise PolicyError on a fault."""

    def __init__(self, path: Path) -> None:
        self.path = path

    def fail(self, message: str) -> NoReturn:
        raise PolicyError(f"{self.path}: {message}")

    def text(self, value: object, key: str, pattern: re.Pattern[str] | None = None) -> str:
        if not isinstance(value, str) or not value.strip():
            self.fail(f"{key} must be non-empty text")
        if pattern is not None and not pattern.fullmatch(value):
            self.fail(f"{key} {value!r} is not a valid name")
        return value

    def number(self, value: object, key: str) -> int:
        if type(value) is not int or value < 1:
            self.fail(f"{key} must be a positive integer")
        return value

    def names(self, value: object, key: str, pattern: re.Pattern[str]) -> tuple[str, ...]:
        if not isinstance(value, list) or not value:
            self.fail(f"{key} must be a non-empty list")
        items = tuple(self.text(item, f"{key}[{index}]", pattern) for index, item in enumerate(value))
        duplicates = sorted({item for item in items if items.count(item) > 1})
        if duplicates:
            self.fail(f"{key} lists {', '.join(duplicates)} more than once")
        return items

    def table(self, value: object, key: str) -> dict[str, Any]:
        if not isinstance(value, dict) or not value:
            self.fail(f"{key} must be a non-empty object")
        return dict(value)

    def repository_path(self, value: object, key: str) -> str:
        result = self.text(value, key, REPOSITORY_PATH)
        if any(part in (".", "..") for part in result.split("/")):
            self.fail(f"{key} {result!r} must not contain . or .. segments")
        return result


def policy_document(read: PolicyReader, document: object) -> dict[str, Any]:
    """The policy's top-level object, with exactly the known keys."""
    if not isinstance(document, dict):
        read.fail("the policy is not a JSON object")
    missing = [key for key in POLICY_KEYS if key not in document]
    unknown = sorted(key for key in document if key not in ALL_POLICY_KEYS)
    if missing or unknown:
        read.fail("; ".join(([f"missing {', '.join(missing)}"] if missing else [])
                            + ([f"unknown {', '.join(unknown)}"] if unknown else [])))
    read.text(document["description"], "description")
    if read.number(document["schema_version"], "schema_version") != POLICY_SCHEMA:
        read.fail(f"schema_version {document['schema_version']} is not supported (expected {POLICY_SCHEMA})")
    return dict(document)


def policy_files(read: PolicyReader, document: dict[str, Any]) -> tuple[dict[str, str], tuple[str, ...]]:
    """The file of each role, and the evidence files among them."""
    files = read.table(document["required_files"], "required_files")
    if sorted(files) != sorted(ROLES):
        read.fail(f"required_files must name exactly the roles {', '.join(ROLES)}")
    named = {role: read.text(files[role], f"required_files.{role}", FILE_NAME) for role in ROLES}
    # Windows file names ignore case, so two roles must differ in more than case.
    if len({name.lower() for name in named.values()}) != len(named):
        read.fail("required_files names the same file for two roles")
    evidence_files = read.names(document["evidence_files"], "evidence_files", FILE_NAME)
    outside = [name for name in evidence_files if name not in named.values()]
    if outside:
        read.fail(f"evidence_files {', '.join(outside)} are not required files")
    if named["session"] in evidence_files:
        read.fail("evidence_files must not include the session record, which holds their digests")
    return named, evidence_files


def policy_host(read: PolicyReader, document: dict[str, Any]) -> tuple[dict[str, tuple[str, ...]], dict[str, str]]:
    """The host fields of each section, and the Excel fields paired with the certification document."""
    host = read.table(document["host_fields"], "host_fields")
    if sorted(host) != sorted(HOST_SECTIONS):
        read.fail(f"host_fields must have exactly the sections {', '.join(HOST_SECTIONS)}")
    fields = {section: read.names(host[section], f"host_fields.{section}", IDENTIFIER) for section in HOST_SECTIONS}
    for section, reported in REPORTED_HOST_FIELDS.items():
        absent = [key for key in reported if key not in fields[section]]
        if absent:
            read.fail(f"host_fields.{section} must include {', '.join(absent)}, which the host check reports")
    matches = read.table(document["excel_matches_certification"], "excel_matches_certification")
    for key in matches:
        if key not in fields["excel"]:
            read.fail(f"excel_matches_certification: {key!r} is not in host_fields.excel")
    pairs = {key: read.text(theirs, f"excel_matches_certification.{key}", IDENTIFIER)
             for key, theirs in matches.items()}
    return fields, pairs


def policy_export(read: PolicyReader, document: dict[str, Any], files: dict[str, str]) -> str | None:
    """The bundle folder that holds the export of the workbook, or None when the policy names none."""
    if "workbook_export" not in document:
        return None
    folder = read.text(document["workbook_export"], "workbook_export", FILE_NAME)
    if folder.lower() in {name.lower() for name in files.values()}:
        read.fail(f"workbook_export {folder!r} is also the name of a required file")
    return folder


def parse_policy(document: object, path: Path) -> Policy:
    """Validate a decoded policy document; raise PolicyError on the first fault."""
    read = PolicyReader(path)
    checked = policy_document(read, document)
    files, evidence_files = policy_files(read, checked)
    host_fields, matches = policy_host(read, checked)
    return Policy(
        path=path,
        schema=read.number(checked["evidence_schema"], "evidence_schema"),
        component=read.text(checked["component"], "component"),
        manifest=read.repository_path(checked["manifest"], "manifest"),
        configuration=read.text(checked["configuration"], "configuration", IDENTIFIER),
        certification_module=read.repository_path(checked["certification_module"], "certification_module"),
        certification_runner=read.text(checked["certification_runner"], "certification_runner", IDENTIFIER),
        files=files,
        evidence_files=evidence_files,
        steps=read.names(checked["steps"], "steps", STEP_NAME),
        host_fields=host_fields,
        excel_matches_certification=matches,
        bitness=read.names(checked["bitness"], "bitness", IDENTIFIER),
        case_manifest=(read.repository_path(checked["case_manifest"], "case_manifest")
                       if "case_manifest" in checked else None),
        workbook_export=policy_export(read, checked, files),
    )


def load_policy(path: Path) -> Policy:
    """Read and validate the policy at ``path``; raise PolicyError if it is unusable."""

    def unique(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
        result: dict[str, Any] = {}
        for key, value in pairs:
            if key in result:
                raise PolicyError(f"{path}: duplicate key {key!r}")
            result[key] = value
        return result

    try:
        document = json.loads(path.read_bytes().decode("utf-8-sig"), object_pairs_hook=unique)
    except OSError as error:
        raise PolicyError(f"cannot read the evidence policy {path}: {error.strerror or error}") from error
    except (UnicodeDecodeError, json.JSONDecodeError) as error:
        raise PolicyError(f"{path} is not valid UTF-8 JSON: {error}") from error
    return parse_policy(document, path)


@functools.cache
def default_policy() -> Policy:
    """The policy of the repository this tool belongs to."""
    return load_policy(POLICY)


# ----------------------------------------------------------------------------
# The commit
# ----------------------------------------------------------------------------
def git(root: Path, *args: str) -> subprocess.CompletedProcess[bytes]:
    try:
        return subprocess.run(["git", "-C", str(root), *args], capture_output=True, check=False)
    except OSError as error:
        raise SetupError(f"cannot run git: {error}") from error


def resolve_commit(root: Path, revision: str) -> str:
    """Return the full SHA of ``revision``, or raise SetupError."""
    result = git(root, "rev-parse", "--verify", "--quiet", f"{revision}^{{commit}}")
    sha = result.stdout.decode("ascii", errors="replace").strip()
    if result.returncode or not SHA.fullmatch(sha):
        raise SetupError(f"{revision!r} is not a commit of the repository at {root}")
    return sha


def commit_tree(root: Path, sha: str) -> str:
    """The SHA of the root tree of commit ``sha``."""
    completed = git(root, "rev-parse", "--verify", f"{sha}^{{tree}}")
    if completed.returncode != 0:
        raise SetupError(f"cannot read the tree of {sha}: {completed.stderr.decode('utf-8', 'replace').strip()}")
    return completed.stdout.decode("ascii").strip()


def committed(root: Path, sha: str, path: str) -> bytes:
    """The bytes Git stores for ``path`` at ``sha``."""
    result = git(root, "show", f"{sha}:{path}")
    require(result.returncode == 0, f"commit {sha[:12]} has no {path}")
    return result.stdout


def checked_out(blob: bytes) -> bytes:
    """A module as a checkout writes it: .gitattributes gives *.bas eol=crlf.

    Git adds a carriage return before every line feed that lacks one, so a
    stored CRLF is left alone; this does the same.
    """
    return LONE_LF.sub(b"\r\n", blob)


def sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def configuration_modules(root: Path, sha: str, policy: Policy) -> list[str]:
    """The module paths of the policy's configuration at ``sha``."""
    manifest_path, configuration = policy.manifest, policy.configuration
    try:
        manifest = json.loads(committed(root, sha, manifest_path).decode("utf-8-sig"))
        modules = manifest["configurations"][configuration]["modules"]
    except (UnicodeDecodeError, json.JSONDecodeError, KeyError, TypeError) as error:
        raise EvidenceError(f"{manifest_path} at {sha[:12]} has no {configuration} module list: {error}") from error
    require(isinstance(modules, list) and modules and all(isinstance(path, str) and path for path in modules),
            f"{manifest_path} at {sha[:12]}: the {configuration} module list is empty or invalid")
    return list(modules)


def module_name(path: str, source: bytes) -> str:
    names = VB_NAME.findall(source)
    require(len(names) == 1, f"{path}: expected one Attribute VB_Name line, found {len(names)}")
    return str(names[0].decode("ascii"))


def source_inventory(root: Path, sha: str, policy: Policy | None = None) -> dict[str, Any]:
    """The source digests a bundle for ``sha`` must record."""
    policy = policy or default_policy()
    modules = []
    for path in configuration_modules(root, sha, policy):
        blob = committed(root, sha, path)
        modules.append({"path": path, "name": module_name(path, blob), "sha256": sha256(checked_out(blob))})
    return {"schema": policy.schema, "commit": sha, "configuration": policy.configuration, "line_endings": "CRLF",
            "modules": modules}


def certification_units(root: Path, sha: str, policy: Policy | None = None) -> list[str]:
    """The units the certification runner at ``sha`` runs, in order."""
    policy = policy or default_policy()
    module, runner = policy.certification_module, policy.certification_runner
    text = committed(root, sha, module).decode("cp1252", errors="replace")
    body = re.search(rf"^Public Sub {re.escape(runner)}\(\)(.*?)^End Sub", text, re.MULTILINE | re.DOTALL)
    if body is None:
        raise EvidenceError(f"{module} at {sha[:12]} has no {runner}")
    units = UNIT_CALL.findall(body.group(1))
    require(units, f"{runner} at {sha[:12]} runs no TST_CertRunUnit unit")
    return list(units)


def case_manifest(root: Path, sha: str, policy: Policy) -> manifests.Manifest:
    """The mandatory-case manifest of the commit; EvidenceError when it is missing or unusable."""
    path = policy.case_manifest
    require(path is not None, "the evidence policy names no case manifest")
    assert path is not None
    try:
        return manifests.parse_manifest(committed(root, sha, path).decode("utf-8-sig"))
    except (UnicodeDecodeError, manifests.ManifestError) as error:
        raise EvidenceError(f"{path} at {sha[:12]}: {error}") from error


# ----------------------------------------------------------------------------
# The bundle
# ----------------------------------------------------------------------------
def decode_text(raw: bytes) -> str:
    """Text the tools wrote as UTF-8, or the workbook wrote in the ANSI code page."""
    try:
        return raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        return raw.decode("cp1252", errors="replace")


def parse_json(raw: bytes, label: str) -> dict[str, Any]:
    def unique(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
        result: dict[str, Any] = {}
        for key, value in pairs:
            require(key not in result, f"{label}: duplicate key {key!r}")
            result[key] = value
        return result

    try:
        value = json.loads(decode_text(raw), object_pairs_hook=unique)
    except json.JSONDecodeError as error:
        raise EvidenceError(f"{label} is not valid JSON: {error}") from error
    require(isinstance(value, dict), f"{label} is not a JSON object")
    return dict(value)


def field(document: dict[str, Any], key: str, label: str) -> Any:
    require(key in document, f"{label} has no {key!r}")
    return document[key]


def text_field(document: dict[str, Any], key: str, label: str) -> str:
    value = field(document, key, label)
    require(isinstance(value, str) and value.strip(), f"{label}: {key!r} must be non-empty text")
    return str(value)


def count_field(document: dict[str, Any], key: str, label: str) -> int:
    value = field(document, key, label)
    require(type(value) is int and value >= 0, f"{label}: {key!r} must be a count")
    return int(value)


def timestamp(value: str, label: str) -> datetime:
    try:
        stamp = datetime.fromisoformat(value)
    except ValueError as error:
        raise EvidenceError(f"{label} is not an ISO 8601 time: {value!r}") from error
    require(stamp.utcoffset() is not None, f"{label} has no UTC offset: {value!r}")
    return stamp


@dataclass
class Bundle:
    folder: Path
    sha: str
    root: Path
    policy: Policy
    raw: dict[str, bytes]
    documents: dict[str, dict[str, Any] | None]
    errors: dict[str, str]

    def document(self, name: str) -> dict[str, Any]:
        value = self.documents.get(name)
        if value is None:
            raise EvidenceError(f"cannot check: {self.errors.get(name, name + ' is missing')}")
        return value

    def text(self, name: str) -> str:
        require(name in self.raw, f"cannot check: {name} is missing")
        return decode_text(self.raw[name]).replace("\r\n", "\n")


def load_bundle(folder: Path, sha: str, root: Path, policy: Policy) -> Bundle:
    raw: dict[str, bytes] = {}
    documents: dict[str, dict[str, Any] | None] = {}
    errors: dict[str, str] = {}
    for name in policy.required_files:
        path = folder / name
        if path.is_symlink() or not path.is_file():
            errors[name] = f"{name} is missing"
            continue
        raw[name] = path.read_bytes()
        if name in policy.json_files:
            try:
                documents[name] = parse_json(raw[name], name)
            except EvidenceError as error:
                errors[name] = str(error)
    return Bundle(folder, sha, root, policy, raw, documents, errors)


# ----------------------------------------------------------------------------
# Checks: each returns a detail for its PASS line or raises EvidenceError
# ----------------------------------------------------------------------------
def check_files(bundle: Bundle) -> str:
    required = bundle.policy.required_files
    missing = [name for name in required if name not in bundle.raw]
    require(not missing, "missing: " + ", ".join(missing))
    return ", ".join(required)


def check_session(bundle: Bundle) -> str:
    policy = bundle.policy
    label = policy.session
    session = bundle.document(label)
    require(field(session, "schema", label) == policy.schema, f"{label}: unsupported schema")
    commit = field(session, "commit", label)
    require(commit == bundle.sha, f"{label} records commit {commit!r}, not {bundle.sha}")
    require(field(session, "dirty", label) is False,
            f"{label}: the run was made from a working tree with changes (-AllowDirty)")
    steps = field(session, "steps", label)
    require(isinstance(steps, list) and all(isinstance(step, dict) for step in steps),
            f"{label}: steps must be a list of objects")
    names = [step.get("name") for step in steps]
    require(names == list(policy.steps), f"{label}: steps are {names}, not {list(policy.steps)}")
    failed = [f"{step['name']}={step.get('status')} ({step.get('detail', '')})"
              for step in steps if step.get("status") != "PASS"]
    require(not failed, f"{label}: steps not passed: " + "; ".join(failed))
    result = field(session, "result", label)
    exit_code = field(session, "exit_code", label)
    require(result == "PASS" and exit_code == 0,
            f"{label}: the run ended {result!r} with exit code {exit_code!r}")
    started = timestamp(text_field(session, "started_utc", label), "started_utc")
    finished = timestamp(text_field(session, "finished_utc", label), "finished_utc")
    require(started <= finished, f"{label}: finished_utc precedes started_utc")
    if policy.schema < RUN_SCHEMA:
        return f"commit {bundle.sha[:12]}, clean tree, {len(policy.steps)} steps PASS"
    run_id = text_field(session, "run_id", label)
    require(RUN_ID.fullmatch(run_id), f"{label}: run_id {run_id!r} is not a lower-case GUID")
    tree = text_field(session, "tree", label)
    expected_tree = commit_tree(bundle.root, bundle.sha)
    require(tree == expected_tree, f"{label} records tree {tree!r}, not the commit's tree {expected_tree}")
    return f"commit {bundle.sha[:12]}, tree {tree[:12]}, clean tree, {len(policy.steps)} steps PASS"


def check_evidence_digests(bundle: Bundle) -> str:
    policy = bundle.policy
    label = policy.session
    session = bundle.document(label)
    entries = field(session, "evidence", label)
    require(isinstance(entries, list) and all(isinstance(item, dict) for item in entries),
            f"{label}: evidence must be a list of objects")
    recorded = {item.get("file"): item.get("sha256") for item in entries}
    wanted = policy.evidence_files
    require(sorted(recorded) == sorted(wanted) and len(entries) == len(wanted),
            f"{label}: evidence lists {sorted(map(str, recorded))}, not {sorted(wanted)}")
    for name in wanted:
        require(name in bundle.raw, f"cannot check: {name} is missing")
        require(recorded[name] == sha256(bundle.raw[name]),
                f"{name} differs from the copy the run collected (SHA-256 mismatch)")
    return " and ".join(wanted) + " as collected"


def check_sources(bundle: Bundle) -> str:
    policy = bundle.policy
    label = policy.digests
    digests = bundle.document(label)
    expected = source_inventory(bundle.root, bundle.sha, policy)
    for key in ("schema", "commit", "configuration", "line_endings"):
        require(digests.get(key) == expected[key],
                f"{label}: {key} is {digests.get(key)!r}, not {expected[key]!r}")
    modules = field(digests, "modules", label)
    require(isinstance(modules, list) and all(isinstance(item, dict) for item in modules),
            f"{label}: modules must be a list of objects")
    recorded = [(item.get("path"), item.get("name"), item.get("sha256")) for item in modules]
    wanted = [(item["path"], item["name"], item["sha256"]) for item in expected["modules"]]
    require([item[0] for item in recorded] == [item[0] for item in wanted],
            f"{label}: modules {[item[0] for item in recorded]} are not the commit's "
            f"{policy.configuration} modules {[item[0] for item in wanted]}")
    for (path, name, digest), (_, want_name, want_digest) in zip(recorded, wanted, strict=True):
        require(name == want_name, f"{label}: {path} is named {name!r}, not {want_name!r}")
        require(digest == want_digest, f"{label}: {path} digest differs from the commit's source")
    for item in modules:
        require(item.get("checked_out_sha256") == item.get("sha256"),
                f"{label}: the checked-out {item.get('path')} differs from the commit's source")
    return f"{len(wanted)} {policy.configuration} modules match commit {bundle.sha[:12]}"


def check_components(bundle: Bundle) -> str:
    policy = bundle.policy
    session = bundle.document(policy.session)
    components = field(session, "components", policy.session)
    require(isinstance(components, list) and all(isinstance(item, dict) for item in components),
            f"{policy.session}: components must be a list of objects")
    expected = sorted(item["name"] for item in source_inventory(bundle.root, bundle.sha, policy)["modules"])
    standard = sorted(str(item.get("name")) for item in components if item.get("type") == STANDARD_MODULE)
    others = sorted(f"{item.get('name')} (type {item.get('type')})" for item in components
                    if item.get("type") not in (STANDARD_MODULE, DOCUMENT_MODULE))
    require(standard == expected, f"the workbook held standard modules {standard}, not {expected}")
    require(not others, "the workbook held other components: " + ", ".join(others))
    return f"the workbook held exactly the {len(expected)} {policy.configuration} modules"


def certification_line(result: dict[str, Any], label: str) -> str:
    """The RESULT line the certification runner prints for ``result``."""
    passed = field(result, "passed", label)
    complete = field(result, "complete", label)
    require(isinstance(passed, bool) and isinstance(complete, bool),
            f"{label}: passed and complete must be true or false")
    cleanup = field(result, "cleanup", label)
    require(cleanup in ("OK", "FAILED"), f"{label}: cleanup must be OK or FAILED")
    return (f"RESULT: {'PASS' if passed else 'FAIL'} | {'COMPLETE' if complete else 'INCOMPLETE'}"
            f" | units={count_field(result, 'units', label)} failed={count_field(result, 'unitsFailed', label)}"
            f" skipped={count_field(result, 'skipped', label)} cleanup={cleanup}")


def recording_state(result: dict[str, Any], label: str) -> tuple[str, str]:
    """Whether the runner stored every unit and skip: ("OK", "") or ("FAILED", detail).

    A document without a "recording" field was written by a runner that did
    not report recording; it is read as ("OK", "").
    """
    if "recording" not in result:
        require("recordingDetail" not in result, f"{label}: recordingDetail without recording")
        return "OK", ""
    recording = result["recording"]
    require(recording in ("OK", "FAILED"), f"{label}: recording must be OK or FAILED")
    detail = field(result, "recordingDetail", label)
    require(isinstance(detail, str), f"{label}: recordingDetail must be text")
    if recording == "OK":
        require(detail == "", f"{label}: recording is OK but recordingDetail is not empty")
    else:
        require(detail.strip() != "", f"{label}: recording FAILED without a recordingDetail")
    return str(recording), str(detail)


@dataclass(frozen=True)
class CleanupState:
    """What an itemizing runner reports about cleanup, as (code, detail) pairs."""

    findings: tuple[tuple[str, str], ...]
    unverified: tuple[tuple[str, str], ...]
    checked: int

    @staticmethod
    def lines(items: tuple[tuple[str, str], ...]) -> list[str]:
        """The report lines (without their keyword) that list ``items``."""
        return [f"{code} | {detail}".rstrip() for code, detail in items]


def cleanup_items(result: dict[str, Any], key: str, label: str) -> tuple[tuple[str, str], ...]:
    """The numbered {seq, code, detail} objects of a cleanup list."""
    items = field(result, key, label)
    require(isinstance(items, list) and all(isinstance(item, dict) for item in items),
            f"{label}: {key} must be a list of objects")
    pairs = []
    for position, item in enumerate(items, start=1):
        where = f"{label}: {key}[{position - 1}]"
        require(type(item.get("seq")) is int and item["seq"] == position, f"{where} must have seq {position}")
        code, detail = item.get("code"), item.get("detail")
        require(isinstance(code, str) and code.strip(), f"{where} has no code")
        require(isinstance(detail, str) and detail.strip(), f"{where} has no detail")
        pairs.append((str(code), str(detail)))
    return tuple(pairs)


def cleanup_state(result: dict[str, Any], label: str) -> CleanupState | None:
    """The itemized cleanup of a document, or None when its runner did not itemize it.

    A document without any of the cleanup fields was written by a runner that
    reported only the cleanup verdict and its detail, and stays valid. A
    document with some of them is malformed. When cleanup is OK it must hold no
    finding, and must have compared something: a clean verdict that checked
    nothing proves nothing.
    """
    present = [key for key in CLEANUP_FIELDS if key in result]
    if not present:
        return None
    missing = [key for key in CLEANUP_FIELDS if key not in result]
    require(not missing, f"{label}: cleanup is itemized but has no {', '.join(missing)}")
    state = CleanupState(cleanup_items(result, "cleanupFindings", label),
                         cleanup_items(result, "cleanupUnverified", label),
                         count_field(result, "cleanupChecked", label))
    if result.get("cleanup") == "OK":
        require(not state.findings, f"{label}: cleanup is OK but cleanupFindings is not empty")
        require(state.checked > 0, f"{label}: cleanup is OK but compared nothing (cleanupChecked is 0)")
    else:
        detail = result.get("cleanupDetail")
        require(state.findings or (isinstance(detail, str) and detail.strip()),
                f"{label}: cleanup FAILED without a finding or a cleanupDetail")
    return state


@dataclass(frozen=True)
class CaseRow:
    """One entry of caseResults: a case that started, or a status that had no start."""

    unit: str
    case: str
    started: bool
    status: str
    detail: str


@dataclass(frozen=True)
class InventoryState:
    """What a document reports about the case inventory."""

    version: int
    status: str
    detail: str
    expected: tuple[tuple[str, str], ...]
    results: tuple[CaseRow, ...]
    findings: tuple[tuple[str, str], ...]


def inventory_rows(result: dict[str, Any], key: str, label: str) -> list[dict[str, Any]]:
    rows = field(result, key, label)
    require(isinstance(rows, list) and all(isinstance(item, dict) for item in rows),
            f"{label}: {key} must be a list of objects")
    for position, item in enumerate(rows, start=1):
        require(type(item.get("seq")) is int and item["seq"] == position,
                f"{label}: {key}[{position - 1}] must have seq {position}")
    return list(rows)


def inventory_state(result: dict[str, Any], label: str) -> InventoryState | None:
    """The case inventory of a document, or None when its runner did not report one.

    A document without any of the inventory fields was written by a runner that
    predates the manifest. A document with some of them is malformed.
    """
    present = [key for key in INVENTORY_FIELDS if key in result]
    if not present:
        return None
    missing = [key for key in INVENTORY_FIELDS if key not in result]
    require(not missing, f"{label}: the case inventory is itemized but has no {', '.join(missing)}")
    version = result["manifestVersion"]
    require(type(version) is int and version >= 1, f"{label}: manifestVersion must be a positive integer")
    status = result["inventory"]
    require(status in ("OK", "FAILED"), f"{label}: inventory must be OK or FAILED")
    detail = result["inventoryDetail"]
    require(isinstance(detail, str), f"{label}: inventoryDetail must be text")
    expected = []
    for position, item in enumerate(inventory_rows(result, "expectedCases", label)):
        unit, case = item.get("unit"), item.get("case")
        require(isinstance(unit, str) and unit.strip() and isinstance(case, str) and case.strip(),
                f"{label}: expectedCases[{position}] must name a unit and a case")
        expected.append((str(unit), str(case)))
    results = []
    for position, item in enumerate(inventory_rows(result, "caseResults", label)):
        unit, case, started = item.get("unit"), item.get("case"), item.get("started")
        outcome, note = item.get("status"), item.get("detail")
        where = f"{label}: caseResults[{position}]"
        require(isinstance(unit, str), f"{where} must have a unit (empty for a case the manifest does not list)")
        require(isinstance(case, str) and case.strip(), f"{where} must name a case")
        require(isinstance(started, bool), f"{where}: started must be true or false")
        require(outcome in CASE_STATUSES, f"{where}: status must be one of {', '.join(CASE_STATUSES)}")
        require(isinstance(note, str), f"{where}: detail must be text")
        results.append(CaseRow(str(unit), str(case), bool(started), str(outcome), str(note)))
    findings = cleanup_items(result, "inventoryFindings", label)
    if status == "OK":
        require(detail == "", f"{label}: inventory is OK but inventoryDetail is not empty")
        require(not findings, f"{label}: inventory is OK but inventoryFindings is not empty")
    else:
        require(findings or detail.strip(), f"{label}: inventory FAILED without a finding or an inventoryDetail")
    return InventoryState(int(version), str(status), detail, tuple(expected), tuple(results), findings)


@dataclass(frozen=True)
class ObservationRow:
    """One entry of achievedState: what was requested, what was observed and how the two compared."""

    element: str
    scope: str
    operation: str
    requested: str
    observed: str
    outcome: str
    reason: str

    @property
    def code(self) -> str:
        return f"{self.element}.{self.scope}.{self.operation}"

    @property
    def text(self) -> str:
        """The detail of a MISMATCH or UNVERIFIABLE entry: the outcome, the two states and the reason."""
        return (f"{self.outcome}: requested={self.requested} observed={self.observed}"
                + (f" | {self.reason}" if self.reason else ""))


@dataclass(frozen=True)
class AchievedDocument:
    """What a document reports about the state its writes achieved."""

    status: str
    detail: str
    checked: int
    rows: tuple[ObservationRow, ...]
    mismatches: tuple[tuple[str, str], ...]
    unverifiable: tuple[tuple[str, str], ...]

    @property
    def failed(self) -> tuple[ObservationRow, ...]:
        return tuple(row for row in self.rows if row.outcome not in VERIFIED_OUTCOMES + (UNVERIFIABLE_OUTCOME,))

    @property
    def unverified(self) -> tuple[ObservationRow, ...]:
        return tuple(row for row in self.rows if row.outcome == UNVERIFIABLE_OUTCOME)


def achieved_rows(result: dict[str, Any], label: str) -> tuple[ObservationRow, ...]:
    rows = inventory_rows(result, "achievedState", label)
    parsed = []
    for position, item in enumerate(rows):
        where = f"{label}: achievedState[{position}]"
        for key in ("element", "scope", "operation", "requested", "observed", "outcome", "reason"):
            require(isinstance(item.get(key), str), f"{where} must have {key} as text")
        for key in ("element", "scope", "operation", "requested", "observed"):
            require(item[key].strip() != "", f"{where} has an empty {key}")
        outcome = item["outcome"]
        require(outcome in VERIFIED_OUTCOMES + FAILED_OUTCOMES + (UNVERIFIABLE_OUTCOME,),
                f"{where}: outcome {outcome!r} is not one the evidence defines")
        if outcome not in VERIFIED_OUTCOMES:
            require(item["reason"].strip() != "", f"{where}: outcome {outcome} has no reason")
        parsed.append(ObservationRow(item["element"], item["scope"], item["operation"], item["requested"],
                                     item["observed"], outcome, item["reason"]))
    return tuple(parsed)


def achieved_state(result: dict[str, Any], label: str) -> AchievedDocument | None:
    """The achieved state of a document, or None when its runner did not report one.

    A document without any of the achieved fields was written by a runner that
    predates the unit and stays valid. A document with some of them is
    malformed. The status, the count, the mismatches and the unverifiable
    surfaces must all follow from the observations, so that no field can say
    OK over an observation that failed.
    """
    present = [key for key in ACHIEVED_FIELDS if key in result]
    if not present:
        return None
    missing = [key for key in ACHIEVED_FIELDS if key not in result]
    require(not missing, f"{label}: the achieved state is itemized but has no {', '.join(missing)}")
    status = result["achieved"]
    require(status in ("OK", "FAILED"), f"{label}: achieved must be OK or FAILED")
    detail = result["achievedDetail"]
    require(isinstance(detail, str), f"{label}: achievedDetail must be text")
    rows = achieved_rows(result, label)
    checked = count_field(result, "achievedChecked", label)
    require(checked == len(rows), f"{label}: achievedChecked is {checked}, but achievedState has {len(rows)} entries")
    document = AchievedDocument(str(status), detail, checked, rows,
                                cleanup_items(result, "achievedMismatches", label),
                                cleanup_items(result, "achievedUnverifiable", label))
    require(list(document.mismatches) == [(row.code, row.text) for row in document.failed],
            f"{label}: achievedMismatches are not the failed observations of achievedState")
    require(list(document.unverifiable) == [(row.code, row.text) for row in document.unverified],
            f"{label}: achievedUnverifiable is not the not-verifiable observations of achievedState")
    if status == "OK":
        require(not document.failed, f"{label}: achieved is OK but an observation failed")
        require(detail == "", f"{label}: achieved is OK but achievedDetail is not empty")
    else:
        require(document.failed or detail.strip(), f"{label}: achieved FAILED without a failed observation")
    return document


def achieved_requirements(manifest: manifests.Manifest, document: AchievedDocument, label: str) -> str:
    """Hold a document's observations to the manifest's achieved_state section.

    Every element and scope it lists needs, among its hide and show observations,
    one that changed the state and one that found it already correct, and a
    restoration that read back, each verified. not-verifiable is accepted in two
    places only, the ones the manifest marks and the live verdict allows: an
    observation that may be unverifiable (the Ribbon) is unverifiable for all of
    its observations, each at the entry operation, or for none; and an observation
    that may skip unreadable windows (a window element) may add entry observations
    for windows that could not be read on entry. Anywhere else it fails, so a
    Ribbon that was readable and then is not, or a title bar that could not be
    verified, cannot pass here after failing live, or the reverse.
    """
    section = manifest.achieved
    require(section is not None, "the commit's manifest has no achieved_state section")
    assert section is not None
    unverified = 0
    for observation in section.observations:
        name = f"{observation.element}.{observation.scope}"
        rows = [row for row in document.rows if (row.element, row.scope) == (observation.element, observation.scope)]
        require(rows, f"{label}: no observation of {name}, which the manifest requires")
        bad = [row for row in rows if row.outcome in FAILED_OUTCOMES]
        require(not bad, f"{label}: {name} failed: " + "; ".join(f"{row.operation} {row.text}" for row in bad))
        operations = CHANGE_OPERATIONS + (RESTORE_OPERATION, ENTRY_OPERATION)
        strange = [row for row in rows if row.operation not in operations]
        for row in strange:
            raise EvidenceError(f"{label}: {name} has an observation at the operation {row.operation!r}, "
                                f"which is not one of {', '.join(operations)}")
        changing = [row for row in rows if row.operation in CHANGE_OPERATIONS]
        restoring = [row for row in rows if row.operation == RESTORE_OPERATION]
        unreadable = [row for row in rows if row.outcome == UNVERIFIABLE_OUTCOME]
        entry_rows = [row for row in rows if row.operation == ENTRY_OPERATION]
        if unreadable:
            if observation.may_be_unverifiable:
                require(len(unreadable) == len(rows) and all(row.operation == ENTRY_OPERATION for row in rows),
                        f"{label}: {name} was verified and then was not: not-verifiable is allowed only when "
                        "every observation of it is not-verifiable, at the entry operation")
                unverified += 1
                continue
            for row in unreadable:
                require(observation.may_skip_unreadable_windows and row.operation == ENTRY_OPERATION,
                        f"{label}: {name} has a not-verifiable observation, which the manifest does not allow "
                        f"there ({row.operation}: {row.reason})")
        require(all(row.outcome == UNVERIFIABLE_OUTCOME for row in entry_rows),
                f"{label}: {name} has an entry observation that is not an unverifiable one")
        for outcome, meaning in (("verified-write", "changed the state"), ("verified-no-op", "found it correct")):
            require(any(row.outcome == outcome for row in changing),
                    f"{label}: {name} has no hide or show observation that {meaning} and read back ({outcome})")
        require(restoring and all(row.outcome in VERIFIED_OUTCOMES for row in restoring),
                f"{label}: {name} has no restoration that read back as the entry state")
    return (f"{len(section.observations)} elements and scopes, {document.checked} observations read back"
            + (f", {unverified} not verifiable" if unverified else ""))


def unit_results(result: dict[str, Any], label: str) -> list[tuple[str, bool]]:
    units = field(result, "unitResults", label)
    require(isinstance(units, list) and all(isinstance(item, dict) for item in units),
            f"{label}: unitResults must be a list of objects")
    return [(str(item.get("name")), item.get("passed") is True) for item in units]


def check_verdict(bundle: Bundle) -> str:
    policy = bundle.policy
    label = policy.certification_json
    result = bundle.document(label)
    require(result.get("component") == policy.component and result.get("schema") == policy.schema,
            f"{label}: not a schema {policy.schema} {policy.component} certification document")
    line = certification_line(result, label)
    recording, recording_detail = recording_state(result, label)
    require(recording == "OK", f"{label}: {recording_detail}")
    cleanup_state(result, label)
    inventory = inventory_state(result, label)
    achieved = achieved_state(result, label)
    # A failed cleanup, an inexact inventory or an observation that did not read back fails the verdict too;
    # say what it found, not only that it failed.
    why = "" if result["cleanup"] == "OK" else f"; cleanup FAILED: {result.get('cleanupDetail', '')}"
    if inventory is not None and inventory.status != "OK":
        why += f"; case inventory FAILED: {inventory.detail}"
    if achieved is not None and achieved.status != "OK":
        why += f"; achieved state FAILED: {achieved.detail}"
    require(result["passed"] is True and result["complete"] is True,
            f"{label}: the verdict is {line.removeprefix('RESULT: ')}{why}")
    require(result["unitsFailed"] == 0, f"{label}: {result['unitsFailed']} unit(s) failed")
    require(result["skipped"] == 0, f"{label}: {result['skipped']} unit(s) skipped")
    require(result["cleanup"] == "OK", f"{label}: cleanup FAILED: {result.get('cleanupDetail', '')}")
    require(achieved is None or achieved.status == "OK",
            f"{label}: achieved state FAILED: {achieved.detail if achieved else ''}")
    require(field(result, "skipDetail", label) == [], f"{label}: skipDetail is not empty")
    units = unit_results(result, label)
    if policy.case_manifest is None:
        expected = certification_units(bundle.root, bundle.sha, policy)
    else:
        expected = [unit.name for unit in case_manifest(bundle.root, bundle.sha, policy).units]
    require([name for name, _ in units] == expected,
            f"{label}: units {[name for name, _ in units]} are not the commit's {expected}")
    require(result["units"] == len(expected), f"{label}: units={result['units']}, not {len(expected)}")
    failed = [name for name, passed in units if not passed]
    require(not failed, f"{label}: failed units: " + ", ".join(failed))
    return line


def check_inventory(bundle: Bundle) -> str:
    """The document's case inventory is the manifest's: every case started and passed once, in order."""
    policy = bundle.policy
    label = policy.certification_json
    result = bundle.document(label)
    if policy.case_manifest is None:
        return "not required by this policy, which predates the case inventory"
    state = inventory_state(result, label)
    require(state is not None, f"{label}: no case inventory (manifestVersion, expectedCases, caseResults and "
                               "inventoryFindings); a run without one proves only its unit counters")
    assert state is not None
    manifest = case_manifest(bundle.root, bundle.sha, policy)
    require(state.version == manifest.version,
            f"{label}: manifestVersion is {state.version}, the commit's manifest is {manifest.version}")
    wanted = list(manifest.pairs)
    require(list(state.expected) == wanted,
            f"{label}: expectedCases are not the commit's manifest: "
            f"missing {sorted(set(wanted) - set(state.expected))}, "
            f"unexpected {sorted(set(state.expected) - set(wanted))}")
    require(state.status == "OK" and not state.findings,
            f"{label}: the case inventory is {state.status}: "
            + "; ".join(f"{code} | {detail}" for code, detail in state.findings or ((state.detail, ""),)))
    observed = [(row.unit, row.case) for row in state.results]
    counts = {pair: observed.count(pair) for pair in set(observed)}
    missing = [pair for pair in wanted if pair not in counts]
    repeated = sorted(pair for pair, count in counts.items() if count > 1)
    unexpected = sorted(pair for pair in counts if pair not in wanted)
    require(not (missing or repeated or unexpected),
            f"{label}: caseResults differ from the manifest: missing {missing}, repeated {repeated}, "
            f"unexpected {unexpected}")
    failed = [row.case for row in state.results if not (row.started and row.status == "PASS")]
    require(not failed, f"{label}: cases that did not start and pass: {', '.join(failed)}")
    require(observed == wanted, f"{label}: the cases ran in another order than the manifest's")
    return (f"{len(wanted)} cases of {len(manifest.units)} units, manifest version {manifest.version}, "
            "each started once and passed")


def check_achieved(bundle: Bundle) -> str:
    """The document read back what every write of the achieved-state unit asked for (#28)."""
    policy = bundle.policy
    label = policy.certification_json
    result = bundle.document(label)
    if policy.case_manifest is None:
        return "not required by this policy, which predates the achieved state"
    manifest = case_manifest(bundle.root, bundle.sha, policy)
    if manifest.achieved is None:
        return "not required by the commit's manifest, which has no achieved_state section"
    document = achieved_state(result, label)
    require(document is not None, f"{label}: no achieved state (achieved, achievedState, achievedMismatches and "
                                  "achievedUnverifiable); a run without one proves only that the setters returned")
    assert document is not None
    require(document.status == "OK", f"{label}: the achieved state is {document.status}: {document.detail}")
    return achieved_requirements(manifest, document, label)


def achieved_report_lines(report: str, report_label: str, label: str, document: AchievedDocument | None) -> None:
    """The OBSERVATIONS, MISMATCH and UNVERIFIABLE lines of the report list what the document itemizes."""
    summary = [str(item).rstrip() for item in OBSERVATIONS_LINE.findall(report)]
    mismatches = [str(item).rstrip() for item in MISMATCH_LINE.findall(report)]
    unverifiable = [str(item).rstrip() for item in UNVERIFIABLE_LINE.findall(report)]
    if document is None:
        require(not (summary or mismatches or unverifiable),
                f"{report_label}: achieved-state lines, which {label} does not itemize")
        return
    failed, unverified = len(document.failed), len(document.unverified)
    wanted = (f"checked={document.checked} verified={document.checked - failed - unverified} "
              f"failed={failed} unverifiable={unverified} achieved={document.status}")
    require(summary == [wanted],
            f"{report_label}: OBSERVATIONS lines {summary} differ from {label}, which says {wanted!r}")
    require(mismatches == CleanupState.lines(document.mismatches),
            f"{report_label}: MISMATCH lines {mismatches} differ from {label}")
    require(unverifiable == CleanupState.lines(document.unverifiable),
            f"{report_label}: UNVERIFIABLE lines {unverifiable} differ from {label}")


def inventory_report_lines(report: str, report_label: str, label: str, state: InventoryState | None) -> None:
    """The EXPECTED, CASE, CASES and INVENTORY lines of the report list what the document itemizes."""
    expected = [(unit, case) for unit, case in EXPECTED_LINE.findall(report)]
    cases = [(status, unit, case, str(note).rstrip()) for status, unit, case, note in CASE_LINE.findall(report)]
    counts = [str(item).rstrip() for item in CASES_LINE.findall(report)]
    findings = [str(item).rstrip() for item in INVENTORY_LINE.findall(report)]
    if state is None:
        require(not (expected or cases or counts or findings),
                f"{report_label}: case inventory lines, which {label} does not itemize")
        return
    require(expected == list(state.expected), f"{report_label}: EXPECTED lines {expected} differ from {label}")
    rows = [(row.status, row.unit or "-", row.case, row.detail) for row in state.results]
    require(cases == rows, f"{report_label}: CASE lines {cases} differ from {label}")
    started = sum(1 for row in state.results if row.started)
    resulted = sum(1 for row in state.results if row.status != "NO-RESULT")
    wanted = (f"expected={len(state.expected)} started={started} results={resulted} "
              f"manifest={state.version} inventory={state.status}")
    require(counts == [wanted], f"{report_label}: CASES lines {counts} differ from {label}, which says {wanted!r}")
    require(findings == CleanupState.lines(state.findings),
            f"{report_label}: INVENTORY lines {findings} differ from {label}")


def check_cleanup_lines(report: str, report_label: str, label: str, result: dict[str, Any],
                        state: CleanupState) -> None:
    """The CLEANUP and UNVERIFIED lines of the report list what the document itemizes."""
    cleanup_lines = [str(item).rstrip() for item in CLEANUP_LINE.findall(report)]
    wanted = CleanupState.lines(state.findings)
    if result["cleanup"] == "OK":
        require(cleanup_lines == wanted, f"{report_label}: CLEANUP lines {cleanup_lines} differ from {label}")
    else:
        # A failed cleanup may add a line for detail the runner kept outside the findings.
        require(cleanup_lines[:len(wanted)] == wanted,
                f"{report_label}: CLEANUP lines {cleanup_lines} do not begin with the findings of {label}")
    unverified_lines = [str(item).rstrip() for item in UNVERIFIED_LINE.findall(report)]
    require(unverified_lines == CleanupState.lines(state.unverified),
            f"{report_label}: UNVERIFIED lines {unverified_lines} differ from {label}")


def check_report(bundle: Bundle) -> str:
    policy = bundle.policy
    label, report_label = policy.certification_json, policy.certification_report
    result = bundle.document(label)
    report = bundle.text(report_label)
    lines = [str(line).rstrip() for line in RESULT_LINE.findall(report)]
    require(len(lines) == 1, f"{report_label}: expected one RESULT line, found {len(lines)}")
    expected = certification_line(result, label)
    require(lines[0] == expected, f"{report_label} says {lines[0]!r}; {label} says {expected!r}")
    listed = [(name, verdict == "PASS") for verdict, name in UNIT_LINE.findall(report)]
    require(listed == unit_results(result, label),
            f"{report_label}: unit lines {listed} differ from {label}")
    recording, recording_detail = recording_state(result, label)
    noted = [str(item).rstrip() for item in RECORDING_LINE.findall(report)]
    expected_noted = [recording_detail] if recording == "FAILED" else []
    require(noted == expected_noted,
            f"{report_label}: RECORDING lines {noted} differ from {label}")
    state = cleanup_state(result, label)
    if state is not None:
        check_cleanup_lines(report, report_label, label, result, state)
    inventory_report_lines(report, report_label, label, inventory_state(result, label))
    achieved_report_lines(report, report_label, label, achieved_state(result, label))
    return lines[0]


def check_host(bundle: Bundle) -> str:
    policy = bundle.policy
    label = policy.host
    host = bundle.document(label)
    require(host.get("schema") == policy.schema, f"{label}: unsupported schema")
    windows = field(host, "windows", label)
    excel = field(host, "excel", label)
    require(isinstance(windows, dict) and isinstance(excel, dict), f"{label}: windows and excel must be objects")
    for key in policy.host_fields["windows"]:
        text_field(windows, key, f"{label} windows")
    for key in policy.host_fields["excel"]:
        text_field(excel, key, f"{label} excel")
    require(excel["bitness"] in policy.bitness, f"{label}: Excel bitness must be one of {policy.bitness}")
    trust_center = field(host, "trust_center", label)
    require(isinstance(trust_center, dict), f"{label}: trust_center must be an object")
    automation = trust_center.get("automation_security")
    require(automation in AUTOMATION_SECURITY,
            f"{label}: trust_center automation_security {automation!r} must be one of "
            f"{', '.join(repr(value) for value in AUTOMATION_SECURITY)}")
    result = bundle.document(policy.certification_json)
    for key, theirs in policy.excel_matches_certification.items():
        require(excel[key] == result.get(theirs),
                f"{label} excel {key} {excel[key]!r} differs from {policy.certification_json} "
                f"{theirs} {result.get(theirs)!r}")
    return (f"Excel {excel['version']} build {excel['build']} {excel['bitness']}, "
            f"{windows['caption']} {windows['version']} build {windows['build']}")


def check_timing(bundle: Bundle) -> str:
    policy = bundle.policy
    label = policy.certification_json
    session = bundle.document(policy.session)
    result = bundle.document(label)
    written = text_field(result, "timestampLocal", label)
    try:
        stamp = datetime.strptime(written, "%Y-%m-%d %H:%M:%S")
    except ValueError as error:
        raise EvidenceError(f"{label}: timestampLocal {written!r} is not a local time") from error
    # The workbook writes local wall-clock time without an offset.
    started = timestamp(text_field(session, "started_local", policy.session), "started_local").replace(tzinfo=None)
    finished = timestamp(text_field(session, "finished_local", policy.session), "finished_local").replace(tzinfo=None)
    margin = timedelta(seconds=1)
    require(started.replace(microsecond=0) - margin <= stamp <= finished + margin,
            f"{label} was written at {written}, outside the session "
            f"{started:%Y-%m-%d %H:%M:%S} to {finished:%Y-%m-%d %H:%M:%S}")
    return f"written at {written}, during the session"


def check_run(bundle: Bundle) -> str:
    """The certification document names the run of the session and when, with its UTC offset, it was written."""
    policy = bundle.policy
    if policy.schema < RUN_SCHEMA:
        return f"not recorded under evidence schema {policy.schema}"
    label = policy.certification_json
    session = bundle.document(policy.session)
    result = bundle.document(label)
    run_id = text_field(result, "runId", label)
    recorded = text_field(session, "run_id", policy.session)
    require(run_id == recorded, f"{label} names run {run_id!r}, not the session's run {recorded!r}")
    written = text_field(result, "timestamp", label)
    stamp = timestamp(written, f"{label} timestamp")
    local = text_field(result, "timestampLocal", label)
    require(stamp.replace(tzinfo=None).strftime("%Y-%m-%d %H:%M:%S") == local,
            f"{label}: timestamp {written} and timestampLocal {local} are not the same local time")
    started = timestamp(text_field(session, "started_utc", policy.session), "started_utc")
    finished = timestamp(text_field(session, "finished_utc", policy.session), "finished_utc")
    margin = timedelta(seconds=1)
    require(started.replace(microsecond=0) - margin <= stamp <= finished + margin,
            f"{label} was written at {written}, outside the session {started.isoformat()} to {finished.isoformat()}")
    return f"run {run_id}, written at {written}"


def check_export(bundle: Bundle) -> str:
    """The VBA exported from the workbook that ran is the commit's source, and the export is bound to it."""
    policy = bundle.policy
    if policy.workbook_export is None:
        return "not required by the policy"
    label = policy.session
    workbook = field(bundle.document(label), "workbook", label)
    require(isinstance(workbook, dict), f"{label}: workbook must be an object")
    name = text_field(workbook, "file", f"{label} workbook")
    require(FILE_NAME.fullmatch(name), f"{label}: workbook file {name!r} is not a file name")
    path = bundle.folder / name
    require(not path.is_symlink() and path.is_file(), f"the workbook {name} that ran is missing")
    require(sha256(path.read_bytes()) == workbook.get("sha256"),
            f"{name} differs from the workbook the build step recorded (SHA-256 mismatch)")
    folder = bundle.folder / policy.workbook_export
    require(not folder.is_symlink() and folder.is_dir(), f"the export folder {policy.workbook_export} is missing")
    try:
        expected: dict[str, tuple[str, exports.Component]] = {}
        for module_path in configuration_modules(bundle.root, bundle.sha, policy):
            component = exports.parse(committed(bundle.root, bundle.sha, module_path), module_path)
            expected[component.name.lower()] = (module_path, component)
        exported = exports.exported_components(folder)
    except (ValueError, OSError) as error:
        raise EvidenceError(f"{policy.workbook_export}: {error}") from error
    findings, _ = exports.compare(expected, exported)
    binding, binding_findings, _ = exports.check_binding(folder, path)
    findings += binding_findings
    require(binding == "VERIFIED" or binding_findings,
            f"{policy.workbook_export} has no {exports.EXPORT_MANIFEST} binding it to {name}")
    require(not findings, f"{policy.workbook_export}: " + "; ".join(findings))
    return (f"{len(expected)} {policy.configuration} modules exported from {name} match commit "
            f"{bundle.sha[:12]}; export bound to the workbook")


CHECKS: tuple[tuple[str, Callable[[Bundle], str]], ...] = (
    ("files", check_files),
    ("session", check_session),
    ("evidence digests", check_evidence_digests),
    ("source digests", check_sources),
    ("workbook modules", check_components),
    ("workbook export", check_export),
    ("verdict", check_verdict),
    ("case inventory", check_inventory),
    ("achieved state", check_achieved),
    ("report", check_report),
    ("host", check_host),
    ("timing", check_timing),
    ("run", check_run),
)


def evaluate(folder: Path, sha: str, root: Path, policy: Policy | None = None) -> list[tuple[str, bool, str]]:
    """Run every check; return (name, passed, detail) for each."""
    bundle = load_bundle(folder, sha, root, policy or default_policy())
    outcomes = []
    for name, check in CHECKS:
        try:
            outcomes.append((name, True, check(bundle)))
        except EvidenceError as error:
            outcomes.append((name, False, str(error)))
    return outcomes


def main(arguments: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Validate an Excel certification bundle against one commit.")
    parser.add_argument("bundle", nargs="?", type=Path, help="the bundle folder Certify-EXCEL_UI.ps1 wrote")
    parser.add_argument("--commit", default="HEAD", help="the commit the bundle must certify (default: HEAD)")
    parser.add_argument("--root", type=Path, default=ROOT, help="the repository (default: this checkout)")
    parser.add_argument("--policy", type=Path, default=POLICY,
                        help="the evidence policy (default: .github/excel-evidence-policy.json of this checkout)")
    parser.add_argument("--inventory", action="store_true",
                        help="print the source digests a bundle needs for the commit, and exit")
    options = parser.parse_args(arguments)
    if options.inventory == (options.bundle is not None):
        parser.error("give a bundle folder, or --inventory")
    try:
        policy = load_policy(options.policy)
        sha = resolve_commit(options.root, options.commit)
        if options.inventory:
            print(json.dumps(source_inventory(options.root, sha, policy), indent=2))
            return 0
        if not options.bundle.is_dir():
            raise SetupError(f"{options.bundle} is not a folder")
        outcomes = evaluate(options.bundle, sha, options.root, policy)
    except (SetupError, EvidenceError) as error:
        print(f"ERROR: {error}", file=sys.stderr)
        return 2
    print(f"Excel certification bundle: {options.bundle}")
    print(f"Commit: {sha}")
    for name, passed, detail in outcomes:
        print(f"  {'PASS' if passed else 'FAIL'}  {name}: {detail}")
    passed = all(ok for _, ok, _ in outcomes)
    print(f"RESULT: {'PASS' if passed else 'FAIL'}")
    return 0 if passed else 1


if __name__ == "__main__":
    raise SystemExit(main())
