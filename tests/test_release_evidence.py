"""Tests for the release evidence manifest (tools/release_evidence.py and release.py evidence).

Each test builds a small Git repository and a passing certification bundle for
one of its commits with the fixtures of tests/test_excel_evidence.py, then tags
that commit or a later one. Every GitHub response is injected, so no test needs
the network, Excel or Windows.
"""

from __future__ import annotations

import contextlib
import copy
import hashlib
import io
import json
import sys
import tempfile
import unittest
from collections.abc import Callable
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))
sys.path.insert(0, str(ROOT / "tests"))

import release  # noqa: E402
import release_evidence  # noqa: E402
import test_excel_evidence as fixture  # noqa: E402
from test_release import FakeApi  # noqa: E402

REPOSITORY = "example-org/sample-project"
TAG = "v1.2.0"
STEM = "VBA-EXCEL_UI-1.2.0"
RUN_URL = "https://github.com/example-org/sample-project/actions/runs/7/job/11"
POLICY = (ROOT / release_evidence.POLICY_PATH).read_text(encoding="utf-8")


class EvidenceRepository(unittest.TestCase):
    """A repository with the evidence policy, and a passing bundle for that commit."""

    def setUp(self) -> None:
        self.directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        base = Path(self.directory.name)
        self.root = base / "repository"
        self.root.mkdir()
        fixture.make_repository(self.root)
        self.certified = self.commit({release_evidence.POLICY_PATH: POLICY, "README.md": "# Sample\n"})
        self.documents = fixture.documents(self.root, self.certified)
        self.bundle = base / "bundle"
        self.out = base / "out"

    def commit(self, files: dict[str, str]) -> str:
        for path, text in files.items():
            target = self.root / path
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(text.encode("utf-8"))
        fixture.git(self.root, "add", "-A")
        fixture.git(self.root, "commit", "-q", "-m", "change")
        return fixture.git(self.root, "rev-parse", "HEAD")

    def tag(self, target: str | None = None, name: str = TAG, annotated: bool = True) -> str:
        args = ["tag", "-a", name, "-m", f"Release {name}"] if annotated else ["tag", name]
        fixture.git(self.root, *args, target or self.certified)
        return fixture.git(self.root, "rev-parse", f"{name}^{{commit}}")

    def write(self, change: Callable[[dict[str, Any]], None] | None = None) -> None:
        documents = copy.deepcopy(self.documents)
        if change is not None:
            change(documents)
        fixture.write_bundle(self.bundle, documents)

    def api(self, sha: str, conclusion: str = "success") -> FakeApi:
        run = {"id": 11, "name": release.REQUIRED_CHECK, "head_sha": sha, "status": "completed",
               "conclusion": conclusion, "html_url": RUN_URL, "app": {"slug": release.CHECK_APP}}
        return FakeApi({f"/repos/{REPOSITORY}/commits/{sha}/check-runs": {"total_count": 1, "check_runs": [run]}})

    def evidence(self, sha: str, conclusion: str = "success") -> tuple[list[Path], list[str]]:
        return release.evidence(self.root, TAG, self.bundle, self.out, self.api(sha, conclusion), REPOSITORY)

    def manifest(self) -> dict[str, Any]:
        loaded: dict[str, Any] = json.loads((self.out / f"{STEM}-evidence.json").read_text(encoding="utf-8"))
        return loaded

    def cli(self, sha: str) -> tuple[int, str, str]:
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            status = release.main(["--root", str(self.root), "evidence", TAG, "--bundle", str(self.bundle),
                                   "--repository", REPOSITORY, "--out", str(self.out)], api=self.api(sha))
        return status, out.getvalue(), err.getvalue()


class Manifest(EvidenceRepository):
    def test_a_certified_tag_writes_the_manifest_the_record_and_their_checksums(self) -> None:
        self.write()
        sha = self.tag()
        written, findings = self.evidence(sha)
        self.assertEqual(findings, [])
        names = [path.name for path in written]
        self.assertEqual(names, [f"{STEM}-certification.json", f"{STEM}-certification.txt",
                                 f"{STEM}-evidence.json", f"{STEM}-evidence.txt", f"{STEM}-evidence-SHA256SUMS.txt"])
        manifest = self.manifest()
        self.assertEqual(manifest["format"], release_evidence.FORMAT)
        self.assertEqual((manifest["tag"], manifest["version"], manifest["commit"]), (TAG, "1.2.0", sha))
        self.assertEqual(manifest["tree"], fixture.git(self.root, "rev-parse", f"{sha}^{{tree}}"))
        self.assertEqual(manifest["certified"]["commit"], self.certified)
        self.assertEqual(manifest["certified"]["runId"], fixture.RUN_ID)
        self.assertEqual(manifest["postCertification"]["changedPaths"], [])
        modules = self.documents["source-digests.json"]["modules"]
        self.assertEqual(manifest["sourceSha256"], {module["path"]: module["sha256"] for module in modules})
        self.assertEqual(manifest["runtime"]["runId"], fixture.RUN_ID)
        self.assertEqual(manifest["runtime"]["timestamp"], "2026-11-06T10:03:00+01:00")
        self.assertTrue(manifest["runtime"]["result"].startswith("RESULT: PASS | COMPLETE"))
        self.assertEqual(manifest["host"]["vbaGeneration"], "VBA7")
        self.assertEqual(manifest["staticCheck"], {"name": release.REQUIRED_CHECK, "id": 11, "url": RUN_URL,
                                                   "headSha": sha, "conclusion": "success"})
        self.assertIs(manifest["passed"], True)

    def test_the_copies_and_the_checksums_match_the_bundle(self) -> None:
        self.write()
        written, _ = self.evidence(self.tag())
        for name in ("certification.json", "certification.txt"):
            self.assertEqual((self.out / f"{STEM}-{name}").read_bytes(), (self.bundle / name).read_bytes())
        manifest = self.manifest()
        for name, digest in manifest["evidenceFiles"].items():
            self.assertEqual(hashlib.sha256((self.out / name).read_bytes()).hexdigest(), digest)
        sums = release.parse_sums(written[-1].read_text(encoding="utf-8"))
        self.assertEqual(sums, {path.name: hashlib.sha256(path.read_bytes()).hexdigest() for path in written[:-1]})
        self.assertTrue((self.out / f"{STEM}-evidence.txt").read_text(encoding="utf-8").endswith("RESULT: PASS\n"))

    def test_a_documentation_change_after_certification_is_recorded_not_exempted(self) -> None:
        self.write()
        later = self.commit({"CHANGELOG.md": "# Changelog\n", "docs/guide.txt": "A guide.\n"})
        _, findings = self.evidence(self.tag(later))
        self.assertEqual(findings, [])
        lineage = self.manifest()["postCertification"]
        self.assertEqual(lineage, {"rule": release_evidence.DOCUMENTATION_RULE,
                                   "changedPaths": ["CHANGELOG.md", "docs/guide.txt"]})

    def test_the_command_line_reports_pass(self) -> None:
        self.write()
        status, out, err = self.cli(self.tag())
        self.assertEqual((status, err), (0, ""))
        self.assertTrue(out.rstrip().endswith("RESULT: PASS"))


class Refusals(EvidenceRepository):
    def assert_refused(self, sha: str, expected: str, conclusion: str = "success") -> list[str]:
        written, findings = self.evidence(sha, conclusion)
        self.assertEqual(written, [])
        self.assertFalse(self.out.exists())
        self.assertTrue(any(expected in finding for finding in findings), findings)
        return findings

    def test_a_module_change_after_certification_needs_a_new_run(self) -> None:
        self.write()
        later = self.commit({"src/M_EXCEL_UI.bas": "Attribute VB_Name = \"M_EXCEL_UI\"\nOption Explicit\n"})
        findings = self.assert_refused(self.tag(later), "src/M_EXCEL_UI.bas changed after the certified commit")
        self.assertTrue(any("src/M_EXCEL_UI.bas at the tag has SHA-256" in finding for finding in findings))

    def test_a_tool_change_after_certification_needs_a_new_run(self) -> None:
        self.write()
        later = self.commit({"tools/helper.py": "print('changed')\n"})
        self.assert_refused(self.tag(later), "tools/helper.py changed after the certified commit")

    def test_a_tag_that_does_not_descend_from_the_certified_commit_is_refused(self) -> None:
        self.write()
        fixture.git(self.root, "checkout", "-q", "--detach", f"{self.certified}~1")
        other = self.commit({release_evidence.POLICY_PATH: POLICY, "NOTES.md": "Another line.\n"})
        self.assert_refused(self.tag(other), "is not the tagged commit")

    def test_a_missing_module_hash_is_refused(self) -> None:
        self.write(lambda documents: documents["source-digests.json"]["modules"][0].pop("sha256"))
        self.assert_refused(self.tag(), "evidence check source digests")

    def test_malformed_runtime_evidence_is_refused(self) -> None:
        self.write()
        (self.bundle / "certification.json").write_bytes(b"{\"schema\": 2,")
        self.assert_refused(self.tag(), "certification.json is not valid JSON")

    def test_a_duplicate_field_is_refused(self) -> None:
        self.write()
        path = self.bundle / "host.json"
        path.write_text("{\"schema\": 2, " + path.read_text(encoding="utf-8").lstrip()[1:], encoding="utf-8")
        self.assert_refused(self.tag(), "duplicate key 'schema'")

    def test_an_unknown_field_is_refused(self) -> None:
        self.write(lambda documents: documents["certification.json"].update(note="added by hand"))
        _, findings = self.evidence(self.tag())
        self.assertEqual(findings, ["certification.json has an unknown field 'note'"])

    def test_a_missing_field_is_refused(self) -> None:
        self.write(lambda documents: documents["certification.json"].pop("vbaGeneration"))
        self.assert_refused(self.tag(), "certification.json has no 'vbaGeneration'")

    def test_a_bundle_from_a_working_tree_with_changes_is_refused(self) -> None:
        self.write(lambda documents: documents["session.json"].update(dirty=True))
        self.assert_refused(self.tag(), "working tree with changes")

    def test_a_failed_static_check_on_the_tag_is_refused(self) -> None:
        self.write()
        self.assert_refused(self.tag(), "has not concluded success", conclusion="failure")

    def test_the_command_line_reports_fail(self) -> None:
        self.write(lambda documents: documents["certification.json"].update(note="added by hand"))
        status, out, _ = self.cli(self.tag())
        self.assertEqual(status, 1)
        self.assertIn("unknown field 'note'", out)
        self.assertTrue(out.rstrip().endswith("RESULT: FAIL"))


class TagRules(EvidenceRepository):
    def assert_error(self, expected: str) -> None:
        with self.assertRaisesRegex(release.ReleaseError, expected):
            self.evidence(self.certified)

    def test_a_missing_tag_is_an_error(self) -> None:
        self.write()
        self.assert_error("does not exist")

    def test_a_lightweight_tag_is_an_error(self) -> None:
        self.write()
        self.tag(annotated=False)
        self.assert_error("lightweight")

    def test_a_tag_that_also_names_a_branch_is_ambiguous(self) -> None:
        self.write()
        self.tag()
        fixture.git(self.root, "branch", TAG, self.certified)
        self.assert_error("ambiguous")

    def test_a_directory_that_is_not_empty_is_an_error(self) -> None:
        self.write()
        self.tag()
        self.out.mkdir()
        (self.out / "old.txt").write_text("old\n", encoding="utf-8")
        self.assert_error("not empty")


class DocumentationRule(unittest.TestCase):
    def test_markdown_and_the_docs_folder_are_documentation(self) -> None:
        for path in ("CHANGELOG.md", "docs/RELEASING.md", "docs/images/flow.svg", "tools/README.md"):
            self.assertTrue(release_evidence.is_documentation(path), path)

    def test_code_modules_and_configuration_are_not(self) -> None:
        for path in ("src/M_EXCEL_UI.bas", "tools/release.py", ".github/excel-evidence-policy.json",
                     "VERSION", "documentation.txt", "md"):
            self.assertFalse(release_evidence.is_documentation(path), path)


if __name__ == "__main__":
    unittest.main()
