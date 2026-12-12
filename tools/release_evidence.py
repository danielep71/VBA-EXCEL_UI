"""Bind an Excel certification bundle to a release tag.

tools/release.py evidence calls build() with the commit a release tag names.
build() validates the bundle tools/Certify-EXCEL_UI.ps1 wrote, checks that the
tagged source is the source the bundle certified, and returns the release
evidence manifest:

- the bundle passes every check of tools/check_excel_evidence.py against the
  commit it certified, under the evidence policy of the tagged commit;
- session.json, host.json and certification.json carry exactly the fields the
  evidence schema defines: an unknown or missing field refuses the manifest,
  as a duplicate or malformed one already fails the bundle checks;
- the certified commit is the tagged commit or one of its ancestors, and every
  path that differs between the two trees is documentation (DOCUMENTATION_RULE).
  Any other change, a module or a tool, needs a new certification run;
- the SHA-256 of every module of the certified configuration, computed from the
  tagged commit as a checkout writes it, equals the digest the bundle recorded.

The manifest records the tag, the tagged commit and its tree, the certified
commit and its tree, the changed documentation paths, the module digests, the
run, the verdict and its inventory, the host and the session times, the
required static check on the tagged commit and the digests of the runtime
evidence files. It reads Git objects only, so the working tree cannot change
what it records.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import check_excel_evidence as evidence

FORMAT = "vba-excel-ui-release-evidence-1"
POLICY_PATH = ".github/excel-evidence-policy.json"
DOCUMENTATION_RULE = "a path that ends in .md or lies under docs/"

# The fields each document of evidence schema 2 carries: the workbook writes
# certification.json, tools/Certify-EXCEL_UI.ps1 writes the other two.
CERTIFICATION_FIELDS = frozenset({
    "component", "schema", "runId", "timestamp", "timestampLocal", "excelVersion", "excelBuild",
    "operatingSystem", "bitness", "vbaGeneration", "units", "unitsFailed", "skipped", "cleanup",
    "cleanupDetail", "cleanupFindings", "cleanupUnverified", "cleanupChecked", "manifestVersion",
    "inventory", "inventoryDetail", "expectedCases", "caseResults", "inventoryFindings", "recording",
    "recordingDetail", "complete", "passed", "unitResults", "skipDetail", "achievedState", "achievedChecked",
    "achievedMismatches", "achievedUnverifiable", "achieved", "achievedDetail",
})
SESSION_FIELDS = frozenset({
    "schema", "tool", "run_id", "commit", "tree", "dirty", "allow_dirty", "dirty_paths", "started_utc",
    "started_local", "finished_utc", "finished_local", "steps", "workbook", "components", "evidence",
    "result", "exit_code", "message",
})
HOST_FIELDS = frozenset({"schema", "windows", "excel", "trust_center"})


def is_documentation(path: str) -> bool:
    """True for a path DOCUMENTATION_RULE allows to change after certification."""
    return path.endswith(".md") or path.startswith("docs/")


def tagged_policy(root: Path, sha: str) -> evidence.Policy:
    """The evidence policy of the tagged commit."""
    raw = evidence.committed(root, sha, POLICY_PATH)
    try:
        document = json.loads(raw.decode("utf-8-sig"))
    except (UnicodeDecodeError, json.JSONDecodeError) as error:
        raise evidence.EvidenceError(f"{POLICY_PATH} at {sha[:12]} is not valid JSON: {error}") from error
    return evidence.parse_policy(document, Path(POLICY_PATH))


def read_document(folder: Path, name: str) -> dict[str, Any]:
    path = folder / name
    evidence.require(path.is_file() and not path.is_symlink(), f"{name} is missing from the bundle")
    return evidence.parse_json(path.read_bytes(), name)


def field_findings(document: dict[str, Any], expected: frozenset[str], label: str) -> list[str]:
    """An unknown or a missing field of a document whose fields the schema fixes."""
    findings = [f"{label} has an unknown field {key!r}" for key in sorted(set(document) - expected)]
    findings += [f"{label} has no {key!r}" for key in sorted(expected - set(document))]
    return findings


def changed_paths(root: Path, certified: str, tagged: str) -> list[str]:
    """Every path whose content differs between the two commits' trees."""
    completed = evidence.git(root, "diff", "--name-only", "--no-renames", "-z", certified, tagged, "--")
    if completed.returncode != 0:
        raise evidence.SetupError(f"cannot compare {certified[:12]} with {tagged[:12]}: "
                                  f"{completed.stderr.decode('utf-8', 'replace').strip()}")
    return sorted(path for path in completed.stdout.decode("utf-8").split("\0") if path)


def source_findings(root: Path, tagged: str, policy: evidence.Policy,
                    recorded: dict[str, Any]) -> tuple[dict[str, str], list[str]]:
    """The module digests of the tagged commit, and each one the bundle does not record."""
    inventory = evidence.source_inventory(root, tagged, policy)
    digests = {module["path"]: module["sha256"] for module in inventory["modules"]}
    modules = recorded.get("modules")
    if not isinstance(modules, list) or not all(isinstance(module, dict) for module in modules):
        raise evidence.EvidenceError(f"{policy.digests}: modules must be a list of objects")
    bundle = {module.get("path"): module.get("sha256") for module in modules}
    findings = [f"{path} at the tag has SHA-256 {digest}; the bundle recorded {bundle.get(path)!r}"
                for path, digest in digests.items() if bundle.get(path) != digest]
    findings += [f"the bundle recorded {path!r}, which is not a module of the tagged configuration"
                 for path in sorted(set(bundle) - set(digests), key=str)]
    return digests, findings


def lineage_findings(root: Path, certified: str, tagged: str) -> tuple[list[str], list[str]]:
    """The documentation paths changed since certification, and what refuses the manifest."""
    if evidence.git(root, "merge-base", "--is-ancestor", certified, tagged).returncode != 0:
        return [], [f"the certified commit {certified[:12]} is not the tagged commit {tagged[:12]} "
                    "or one of its ancestors"]
    paths = changed_paths(root, certified, tagged)
    refused = [f"{path} changed after the certified commit {certified[:12]}; only {DOCUMENTATION_RULE} may "
               f"change, so certify {tagged[:12]} again" for path in paths if not is_documentation(path)]
    return paths, refused


def runtime_summary(certification: dict[str, Any], label: str) -> dict[str, Any]:
    cases = evidence.field(certification, "caseResults", label)
    findings = evidence.field(certification, "cleanupFindings", label)
    return {
        "runId": certification["runId"],
        "timestamp": certification["timestamp"],
        "timestampLocal": certification["timestampLocal"],
        "result": evidence.certification_line(certification, label),
        "units": certification["units"],
        "unitsFailed": certification["unitsFailed"],
        "skipped": certification["skipped"],
        "manifestVersion": certification["manifestVersion"],
        "inventory": certification["inventory"],
        "cases": len(cases) if isinstance(cases, list) else None,
        "cleanup": certification["cleanup"],
        "cleanupChecked": certification["cleanupChecked"],
        "cleanupFindings": len(findings) if isinstance(findings, list) else None,
        "achieved": certification["achieved"],
        "achievedChecked": certification["achievedChecked"],
    }


def host_summary(host: dict[str, Any], certification: dict[str, Any]) -> dict[str, Any]:
    windows, excel, trust = host["windows"], host["excel"], host["trust_center"]
    return {
        "excelVersion": excel.get("version"),
        "excelBuild": excel.get("build"),
        "bitness": excel.get("bitness"),
        "vbaGeneration": certification["vbaGeneration"],
        "operatingSystem": excel.get("operating_system"),
        "windows": {key: windows.get(key) for key in ("caption", "version", "build")},
        "automationSecurity": trust.get("automation_security") if isinstance(trust, dict) else None,
    }


def build(root: Path, tag: str, version: str, tagged: str, folder: Path,
          static_check: dict[str, Any], published: dict[str, str]) -> tuple[dict[str, Any] | None, list[str]]:
    """The manifest for ``tag`` at commit ``tagged`` and every finding that refuses it.

    published maps each evidence file of the bundle to the name it is
    published under. The manifest is None whenever a finding exists.
    """
    policy = tagged_policy(root, tagged)
    session = read_document(folder, policy.session)
    certified = session.get("commit")
    evidence.require(isinstance(certified, str) and evidence.SHA.fullmatch(certified) is not None,
                     f"{policy.session}: commit {certified!r} is not a full commit SHA")
    assert isinstance(certified, str)
    certified = evidence.resolve_commit(root, certified)

    findings = [f"evidence check {name}: {detail}"
                for name, passed, detail in evidence.evaluate(folder, certified, root, policy) if not passed]
    documents: dict[str, dict[str, Any]] = {policy.session: session}
    for name in (policy.host, policy.certification_json, policy.digests):
        try:
            documents[name] = read_document(folder, name)
        except evidence.EvidenceError as error:
            findings.append(str(error))
    for name, expected in ((policy.session, SESSION_FIELDS), (policy.host, HOST_FIELDS),
                           (policy.certification_json, CERTIFICATION_FIELDS)):
        if name in documents:
            findings += field_findings(documents[name], expected, name)
    paths, refused = lineage_findings(root, certified, tagged)
    findings += refused
    digests: dict[str, str] = {}
    if policy.digests in documents:
        try:
            digests, mismatched = source_findings(root, tagged, policy, documents[policy.digests])
            findings += mismatched
        except evidence.EvidenceError as error:
            findings.append(str(error))
    if findings:
        return None, findings
    host, certification = documents[policy.host], documents[policy.certification_json]

    files = {published[name]: evidence.sha256((folder / name).read_bytes()) for name in policy.evidence_files}
    manifest = {
        "format": FORMAT,
        "tag": tag,
        "version": version,
        "commit": tagged,
        "tree": evidence.commit_tree(root, tagged),
        "certified": {
            "commit": certified,
            "tree": session["tree"],
            "runId": session["run_id"],
            "evidenceSchema": policy.schema,
            "checks": [name for name, _ in evidence.CHECKS],
        },
        "postCertification": {"rule": DOCUMENTATION_RULE, "changedPaths": paths},
        "configuration": policy.configuration,
        "lineEndings": "CRLF",
        "sourceSha256": digests,
        "runtime": runtime_summary(certification, policy.certification_json),
        "host": host_summary(host, certification),
        "session": {key: session[key] for key in ("started_utc", "started_local", "finished_utc", "finished_local")},
        "staticCheck": static_check,
        "evidenceFiles": files,
        "passed": True,
    }
    return manifest, []


def render_text(manifest: dict[str, Any]) -> str:
    """The manifest as the plain-text record published beside it."""
    certified, runtime, host = manifest["certified"], manifest["runtime"], manifest["host"]
    check, lineage = manifest["staticCheck"], manifest["postCertification"]
    changed = lineage["changedPaths"]
    lines = [
        f"Release evidence for {manifest['tag']} (version {manifest['version']})",
        "",
        f"Tagged commit:    {manifest['commit']}",
        f"Tagged tree:      {manifest['tree']}",
        f"Certified commit: {certified['commit']}",
        f"Certified tree:   {certified['tree']}",
        "Changed since certification: " + (", ".join(changed) if changed else "nothing"),
        f"  (allowed: {lineage['rule']})",
        "",
        f"Run:     {runtime['runId']} at {runtime['timestamp']}",
        f"Verdict: {runtime['result']}",
        f"Cases:   {runtime['cases']} (manifest version {runtime['manifestVersion']}, "
        f"inventory {runtime['inventory']})",
        f"Cleanup: {runtime['cleanup']} ({runtime['cleanupChecked']} comparisons, "
        f"{runtime['cleanupFindings']} findings)",
        f"Achieved state: {runtime['achieved']} ({runtime['achievedChecked']} observations)",
        f"Evidence checks passed: {', '.join(certified['checks'])}",
        "",
        f"Excel:   {host['excelVersion']} build {host['excelBuild']} {host['bitness']}, {host['vbaGeneration']}",
        f"Windows: {host['windows']['caption']} {host['windows']['version']} build {host['windows']['build']}",
        f"Macros:  {host['automationSecurity']}",
        f"Session: {manifest['session']['started_utc']} to {manifest['session']['finished_utc']}",
        "",
        f"Static check: {check['name']} {check['conclusion']} on {check['headSha']}",
        f"  {check['url']}",
        "",
        f"Module SHA-256 ({manifest['configuration']}, {manifest['lineEndings']} line endings):",
        *[f"  {digest}  {path}" for path, digest in manifest["sourceSha256"].items()],
        "",
        "Runtime evidence SHA-256:",
        *[f"  {digest}  {name}" for name, digest in manifest["evidenceFiles"].items()],
        "",
        "RESULT: PASS",
    ]
    return "\n".join(lines) + "\n"
