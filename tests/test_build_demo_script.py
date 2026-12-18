"""Offline tests for tools/Build-EXCEL_UI-Demo.ps1 and its launcher.

The contract tests read the script, the scripts it takes helpers from and the
demo module as text. The run tests start the whole script in PowerShell 7
(pwsh) where its preflight fails before anything starts Excel; they are
skipped where pwsh is not installed and on Windows.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "tools" / "Build-EXCEL_UI-Demo.ps1"
LAUNCHER = ROOT / "tools" / "Build-EXCEL_UI-Demo.cmd"
CERTIFY = ROOT / "tools" / "Certify-EXCEL_UI.ps1"
CHECK = ROOT / "tools" / "Check-EXCEL_UI.ps1"
DEMO = ROOT / "demo" / "M_EXCEL_UI_DEMO.bas"
DEMO_TESTS = ROOT / "demo" / "M_DEMO_CLEANUP_TESTS.bas"
PWSH = shutil.which("pwsh")


def read(path: Path) -> str:
    return path.read_bytes().decode("cp1252").replace("\r\n", "\n")


def script_list(name: str) -> list[str]:
    match = re.search(rf"^\${name} = @\((.*?)\)$", read(SCRIPT), re.MULTILINE | re.DOTALL)
    assert match, name
    return re.findall(r"'([^']+)'", match.group(1))


def script_value(name: str) -> str:
    match = re.search(rf"^\${name} = '([^']*)'$", read(SCRIPT), re.MULTILINE)
    assert match, name
    return match.group(1)


def functions(path: Path) -> set[str]:
    return set(re.findall(r"^function ([A-Za-z-]+)", read(path), re.MULTILINE))


def git(repo: Path, *args: str) -> None:
    subprocess.run(["git", "-C", str(repo), *args], check=True, capture_output=True)


class ContractTests(unittest.TestCase):
    def test_every_imported_name_is_defined_where_it_is_taken_from(self) -> None:
        self.assertLessEqual(set(script_list("CertifyFunctions")), functions(CERTIFY))
        self.assertLessEqual(set(script_list("CheckFunctions")) | {"Import-CertifyDefinitions"}, functions(CHECK))
        certify = read(CERTIFY)
        for name in script_list("CertifyValues"):
            self.assertRegex(certify, rf"(?m)^\${name} = ", name)

    def test_the_demo_names_are_the_demo_constants(self) -> None:
        demo = read(DEMO)
        self.assertIn(f'DEMO_SHEET_NAME   As String = "{script_value("DemoSheetName")}"', demo)
        self.assertIn(f'RESULT_CELL   As String = "{script_value("ResultCell")}"', demo)
        tests = read(DEMO_TESTS)
        self.assertIn(f"Public Function {script_value('DemoLoggedMacro')}(", tests)
        self.assertIn(f'Case "{script_value("DemoBuildMacro")}"', tests)

    def test_the_build_is_unattended_and_compares_with_macros(self) -> None:
        text = read(SCRIPT)
        self.assertIn("$Unattended = $true", text)
        self.assertNotIn("Read-Host", text)
        self.assertIn("'--mode', 'demo', '--commit', $sha", text)
        self.assertIn("'--workbook', $workbookPath, '--macros'", text)

    def test_the_launcher_passes_its_arguments_and_never_pauses(self) -> None:
        raw = LAUNCHER.read_bytes()
        self.assertNotIn(b"\n", raw.replace(b"\r\n", b""), "the launcher needs CRLF line endings")
        text = raw.decode("ascii")
        self.assertIn('set "SCRIPT=%~dp0Build-EXCEL_UI-Demo.ps1"', text)
        self.assertIn('-File "%SCRIPT%" %*', text)
        self.assertNotRegex(text.lower(), r"(?m)^\s*pause")


@unittest.skipUnless(PWSH, "PowerShell 7 (pwsh) is not installed")
@unittest.skipIf(os.name == "nt", "on Windows the preflight could reach a real Excel installation")
class ScriptRunTests(unittest.TestCase):
    """The whole script, run where its preflight fails before anything starts Excel."""

    def setUp(self) -> None:
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.repo = Path(temp.name) / "repo"
        self.out = Path(temp.name) / "out"
        self.repo.mkdir()
        (self.repo / "a.txt").write_text("a\n", encoding="utf-8")
        git(self.repo, "init", "-q")
        git(self.repo, "config", "user.name", "Test")
        git(self.repo, "config", "user.email", "test@example.invalid")
        git(self.repo, "add", "-A")
        git(self.repo, "commit", "-q", "-m", "fixture")
        self.sha = subprocess.run(["git", "-C", str(self.repo), "rev-parse", "HEAD"], capture_output=True,
                                  text=True, check=True).stdout.strip()

    def run_script(self, out: Path | None = None) -> subprocess.CompletedProcess[str]:
        return subprocess.run(
            [str(PWSH), "-NoProfile", "-NonInteractive", "-File", str(SCRIPT), "-RepoRoot", str(self.repo),
             "-OutDir", str(out or self.out)],
            capture_output=True, text=True, timeout=120, check=False)

    def record(self) -> dict[str, object]:
        result: dict[str, object] = json.loads((self.out / "build.json").read_text(encoding="utf-8-sig"))
        return result

    def test_a_tagged_commit_names_a_release_workbook(self) -> None:
        git(self.repo, "tag", "v9.9.9")
        completed = self.run_script()
        self.assertEqual(completed.returncode, 1, completed.stdout + completed.stderr)
        self.assertIn("RESULT: FAIL - see build.log. Do not publish this workbook.", completed.stdout)
        record = self.record()
        self.assertEqual((record["commit"], record["tag"], record["release_build"], record["workbook"]),
                         (self.sha, "v9.9.9", True, "EXCEL_UI_DEMO_v9.9.9.xlsm"))
        self.assertEqual(record["result"], "FAIL")
        self.assertEqual([step["name"] for step in record["steps"]], ["preflight"])  # type: ignore[attr-defined]
        self.assertTrue((self.out / "build.log").exists())

    def test_an_untagged_commit_is_not_a_release_build(self) -> None:
        git(self.repo, "tag", "not-a-release")
        completed = self.run_script()
        self.assertEqual(completed.returncode, 1, completed.stdout + completed.stderr)
        self.assertIn("this is not a release build", completed.stdout)
        record = self.record()
        self.assertEqual((record["tag"], record["release_build"], record["workbook"]),
                         (None, False, f"EXCEL_UI_DEMO_{self.sha[:12]}.xlsm"))

    def test_the_script_stops_before_the_output_folder_on_a_bad_start(self) -> None:
        with self.subTest("output inside the checkout"):
            completed = self.run_script(self.repo / "out")
            self.assertEqual(completed.returncode, 1)
            self.assertIn("ERROR: the output folder must be outside the checkout", completed.stdout)
            self.assertFalse((self.repo / "out").exists())
        with self.subTest("output not empty"):
            self.out.mkdir()
            (self.out / "x.txt").write_text("x", encoding="utf-8")
            completed = self.run_script()
            self.assertEqual(completed.returncode, 1)
            self.assertIn("ERROR: the output folder is not empty", completed.stdout)
            shutil.rmtree(self.out)
        with self.subTest("changed working tree"):
            (self.repo / "a.txt").write_text("b\n", encoding="utf-8")
            completed = self.run_script()
            self.assertEqual(completed.returncode, 1)
            self.assertIn("ERROR: the working tree has changes.", completed.stdout)
            self.assertFalse(self.out.exists())
        with self.subTest("two release tags"):
            git(self.repo, "checkout", "-q", "--", "a.txt")
            git(self.repo, "tag", "v1.0.0")
            git(self.repo, "tag", "v1.0.1")
            completed = self.run_script()
            self.assertEqual(completed.returncode, 1)
            self.assertIn("More than one release tag points at", completed.stdout)
            self.assertFalse(self.out.exists())


if __name__ == "__main__":
    unittest.main()
