"""Offline tests for tools/Build-EXCEL_UI-AddIn.ps1 and its launcher.

The contract tests read the script, the scripts it takes helpers from and the
add-in module as text. The run test starts the whole script in PowerShell 7
(pwsh) where its preflight fails before anything starts Excel; it is skipped
where pwsh is not installed and on Windows.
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
SCRIPT = ROOT / "tools" / "Build-EXCEL_UI-AddIn.ps1"
LAUNCHER = ROOT / "tools" / "Build-EXCEL_UI-AddIn.cmd"
CERTIFY = ROOT / "tools" / "Certify-EXCEL_UI.ps1"
CHECK = ROOT / "tools" / "Check-EXCEL_UI.ps1"
ADDIN = ROOT / "addin" / "M_EXCEL_UI_ADDIN.bas"
RIBBON = ROOT / "addin" / "customUI14.xml"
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

    def test_the_add_in_names_are_those_of_the_module_and_the_ribbon(self) -> None:
        module = read(ADDIN)
        ribbon = RIBBON.read_text(encoding="utf-8")
        for macro in ("ReadElementMacro", "RunActionMacro"):
            self.assertIn(f"Public Function {script_value(macro)}(", module)
        for control in ("GridlinesControl", "RefreshControl"):
            self.assertIn(f'id="{script_value(control)}"', ribbon)

    def test_the_build_is_unattended_saves_an_add_in_and_compares_it(self) -> None:
        text = read(SCRIPT)
        self.assertIn("$Unattended = $true", text)
        self.assertNotIn("Read-Host", text)
        self.assertIn("$XlOpenXmlAddIn = 55", text)
        self.assertIn("-Mode 'AddIn'", text)
        self.assertIn("'tools\\addin_ribbon.py'), 'add', $addinPath", text)
        self.assertIn("'--mode', 'addin', '--commit', $sha", text)

    def test_the_launcher_passes_its_arguments_and_never_pauses(self) -> None:
        raw = LAUNCHER.read_bytes()
        self.assertNotIn(b"\n", raw.replace(b"\r\n", b""), "the launcher needs CRLF line endings")
        text = raw.decode("ascii")
        self.assertIn('set "SCRIPT=%~dp0Build-EXCEL_UI-AddIn.ps1"', text)
        self.assertIn('-File "%SCRIPT%" %*', text)
        self.assertNotRegex(text.lower(), r"(?m)^\s*pause")


@unittest.skipUnless(PWSH, "PowerShell 7 (pwsh) is not installed")
@unittest.skipIf(os.name == "nt", "on Windows the preflight could reach a real Excel installation")
class ScriptRunTests(unittest.TestCase):
    """The whole script, run where its preflight fails before anything starts Excel."""

    def test_a_tagged_commit_names_a_release_add_in(self) -> None:
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        repo = Path(temp.name) / "repo"
        out = Path(temp.name) / "out"
        repo.mkdir()
        (repo / "a.txt").write_text("a\n", encoding="utf-8")
        git(repo, "init", "-q")
        git(repo, "config", "user.name", "Test")
        git(repo, "config", "user.email", "test@example.invalid")
        git(repo, "add", "-A")
        git(repo, "commit", "-q", "-m", "fixture")
        git(repo, "tag", "v9.9.9")
        completed = subprocess.run(
            [str(PWSH), "-NoProfile", "-NonInteractive", "-File", str(SCRIPT), "-RepoRoot", str(repo),
             "-OutDir", str(out)],
            capture_output=True, text=True, timeout=120, check=False)
        self.assertEqual(completed.returncode, 1, completed.stdout + completed.stderr)
        self.assertIn("RESULT: FAIL - see build.log. Do not publish this add-in.", completed.stdout)
        record = json.loads((out / "build.json").read_text(encoding="utf-8-sig"))
        self.assertEqual((record["tag"], record["release_build"], record["addin"]),
                         ("v9.9.9", True, "EXCEL_UI_v9.9.9.xlam"))
        self.assertEqual([step["name"] for step in record["steps"]], ["preflight"])


if __name__ == "__main__":
    unittest.main()
