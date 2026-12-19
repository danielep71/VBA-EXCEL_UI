"""Tests for the single verification command (tools/verify.py).

No check really runs here: the runner, the PATH lookup and the clock are
injected, so the tests see which commands would run, in which order, and what
the script reports for each outcome.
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
from collections.abc import Sequence
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))

import verify  # noqa: E402

ORDER = ["check-repo", "reformat", "render-docs", "labels", "check-issues", "unittest", "ruff", "mypy"]
TREE = "unchanged-tree"


class FakeRunner:
    """Record each command and return the exit status chosen for it."""

    def __init__(self, failing: Sequence[str] = ()) -> None:
        self.failing = failing
        self.commands: list[list[str]] = []

    def __call__(self, command: Sequence[str], cwd: Path, log: Path | None = None) -> int:
        self.commands.append(list(command))
        joined = " ".join(command)
        if log is not None:
            with log.open("a", encoding="utf-8") as handle:
                handle.write(f"ran {joined}\n")
        return 1 if any(word in joined for word in self.failing) else 0


class FakeTree:
    """Return a fixed tree state, or a changed one after a chosen number of readings."""

    def __init__(self, change_after: int | None = None, state: str | None = "clean\n") -> None:
        self.readings = 0
        self.change_after = change_after
        self.state = state

    def __call__(self, root: Path, logs: Path | None) -> str | None:
        self.readings += 1
        if self.change_after is not None and self.readings > self.change_after:
            return " M src/M_EXCEL_UI.bas\nclean\n"
        return self.state


def which_without(*missing: str) -> verify.Which:
    def which(tool: str) -> str | None:
        return None if tool in missing else f"/usr/bin/{tool}"
    return which


class Clock:
    """A clock that advances one second per reading."""

    def __init__(self) -> None:
        self.now = 0.0

    def __call__(self) -> float:
        self.now += 1.0
        return self.now


def run(argv: Sequence[str], runner: FakeRunner, missing: Sequence[str] = (),
        tree: FakeTree | None = None) -> tuple[int, str]:
    out = io.StringIO()
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(io.StringIO()):
        code = verify.main(list(argv), runner=runner, which=which_without(*missing), clock=Clock(),
                           tree=tree or FakeTree())
    return code, out.getvalue()


def result_lines(output: str) -> dict[str, str]:
    """Return {check name: status} from the recap at the end of the output."""
    recap = output.split("\n\n")[-1]
    found: dict[str, str] = {}
    for line in recap.splitlines():
        words = line.split()
        if len(words) >= 2 and words[0] in ("PASS", "FAIL", "SKIPPED"):
            found[words[1]] = words[0]
    return found


class DeclaredChecks(unittest.TestCase):
    def test_declares_the_eight_checks_in_order(self) -> None:
        self.assertEqual([c.name for c in verify.declared_checks(ROOT)], ORDER)

    def test_python_checks_use_the_running_interpreter(self) -> None:
        commands = [c for check in verify.declared_checks(ROOT, python="/opt/python") for c in check.commands]
        python = [c for c in commands if c[0] not in ("node", "ruff", "mypy")]
        self.assertEqual(len(python), 5)
        self.assertEqual({c[0] for c in python}, {"/opt/python"})

    def test_expands_the_module_globs_itself(self) -> None:
        reformat = verify.declared_checks(ROOT)[1].commands[0]
        modules = reformat[3:]
        self.assertTrue(modules)
        self.assertFalse([m for m in modules if "*" in m])
        for prefix in ("src/", "test/", "demo/"):
            self.assertTrue([m for m in modules if m.startswith(prefix) and m.endswith(".bas")], prefix)


class RunOrder(unittest.TestCase):
    def test_runs_every_command_in_the_declared_order(self) -> None:
        runner = FakeRunner()
        code, _ = run([], runner)
        self.assertEqual(code, 0)
        programs = [" ".join(c[1:3]) if c[0] == sys.executable else " ".join(c[:3]) for c in runner.commands]
        self.assertEqual(programs, [
            "tools/check_repo.py",
            "tools/reformat.py --check",
            "tools/render_docs.py --check",
            "node .github/scripts/labels-sync.mjs --self-test",
            "node .github/scripts/labels-drift.mjs --self-test",
            "tools/check_issues.py --check-config",
            "tools/run_tests.py",
            "ruff check tools",
            "mypy --strict tools",
            "mypy --strict tests",
        ])

    def test_keeps_running_after_a_failure(self) -> None:
        runner = FakeRunner(failing=["check_repo.py"])
        code, output = run([], runner)
        self.assertEqual(code, 1)
        self.assertEqual(len(runner.commands), 10)
        self.assertEqual(result_lines(output)["check-repo"], "FAIL")
        self.assertEqual(result_lines(output)["mypy"], "PASS")

    def test_runs_both_commands_of_a_check_and_fails_it_on_either(self) -> None:
        runner = FakeRunner(failing=["--strict tools"])
        code, output = run(["--only", "mypy"], runner)
        self.assertEqual(code, 1)
        self.assertEqual([c[-1] for c in runner.commands], ["tools", "tests"])
        self.assertIn("mypy --strict tools exited 1", output)

    def test_only_and_skip_select_checks(self) -> None:
        runner = FakeRunner()
        code, output = run(["--skip", "ruff,mypy"], runner)
        self.assertEqual(code, 0)
        self.assertEqual(list(result_lines(output)), [*ORDER[:6], TREE])
        self.assertIn("not selected: ruff, mypy", output)

        runner = FakeRunner()
        run(["--only", "labels", "--only", "ruff"], runner)
        self.assertEqual([c[0] for c in runner.commands], ["node", "node", "ruff"])

    def test_rejects_an_unknown_check(self) -> None:
        runner = FakeRunner()
        code, _ = run(["--only", "lint"], runner)
        self.assertEqual(code, 2)
        self.assertEqual(runner.commands, [])

    def test_list_runs_nothing(self) -> None:
        runner = FakeRunner()
        code, output = run(["--list"], runner)
        self.assertEqual(code, 0)
        self.assertEqual(runner.commands, [])
        self.assertIn("mypy --strict tests", output)


class MissingTools(unittest.TestCase):
    def test_skips_a_missing_tool_locally(self) -> None:
        runner = FakeRunner()
        code, output = run([], runner, missing=["node", "ruff"])
        self.assertEqual(code, 0)
        statuses = result_lines(output)
        self.assertEqual(statuses["labels"], "SKIPPED")
        self.assertEqual(statuses["check-issues"], "SKIPPED")
        self.assertEqual(statuses["ruff"], "SKIPPED")
        self.assertEqual(statuses["mypy"], "PASS")
        self.assertIn("node not found on PATH", output)
        self.assertIn("RESULT: INCOMPLETE | checks=9 passed=6 failed=0 skipped=3", output)
        self.assertFalse([c for c in runner.commands if c[0] in ("node", "ruff")])

    def test_fails_a_missing_tool_with_ci(self) -> None:
        runner = FakeRunner()
        code, output = run(["--ci"], runner, missing=["mypy"])
        self.assertEqual(code, 1)
        self.assertEqual(result_lines(output)["mypy"], "FAIL")
        self.assertIn("RESULT: FAIL | checks=9 passed=8 failed=1 skipped=0", output)

    def test_a_check_left_out_by_skip_is_not_a_failure_with_ci(self) -> None:
        code, output = run(["--ci", "--skip", "ruff,mypy"], FakeRunner(), missing=["ruff", "mypy"])
        self.assertEqual(code, 0)
        self.assertIn("RESULT: PASS | checks=7 passed=7 failed=0 skipped=0", output)


class Reporting(unittest.TestCase):
    def test_prints_one_result_line_per_check_and_a_result_line(self) -> None:
        code, output = run([], FakeRunner())
        self.assertEqual(code, 0)
        self.assertEqual(list(result_lines(output)), [*ORDER, TREE])
        self.assertTrue(output.rstrip("\n").endswith("RESULT: PASS | checks=9 passed=9 failed=0 skipped=0"))

    def test_prints_the_formatting_hint_on_drift(self) -> None:
        _, output = run([], FakeRunner(failing=["reformat.py"]))
        self.assertIn("reformat.py --write src/*.bas test/*.bas demo/*.bas", output)

    def test_prints_the_render_hint_on_drift(self) -> None:
        # The hint is plain text locally and a notice annotation under
        # GitHub Actions; pin the local form so the test runs the same in CI.
        with mock.patch.dict(os.environ, {"GITHUB_ACTIONS": ""}):
            code, output = run(["--only", "render-docs"], FakeRunner(failing=["render_docs.py"]))
        self.assertEqual(code, 1)
        self.assertIn("hint:   python3 tools/render_docs.py --write", output)

    def test_prints_the_render_hint_as_a_notice_under_actions(self) -> None:
        with mock.patch.dict(os.environ, {"GITHUB_ACTIONS": "true"}):
            _, output = run(["--only", "render-docs"], FakeRunner(failing=["render_docs.py"]))
        self.assertIn("::notice::  python3 tools/render_docs.py --write", output)

    def test_appends_a_markdown_summary(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            summary = Path(tmp) / "summary.md"
            summary.write_text("earlier step\n", encoding="utf-8")
            code, _ = run(["--summary", str(summary), "--skip", "mypy"], FakeRunner(failing=["ruff"]),
                          missing=["node"])
            text = summary.read_text(encoding="utf-8")
        self.assertEqual(code, 1)
        self.assertTrue(text.startswith("earlier step\n"))
        self.assertIn("| Check | Result | Duration |", text)
        self.assertIn("| `check-repo` | PASS | 1.0 s |", text)
        self.assertIn("| `labels` | SKIPPED (node not found on PATH) | 0.0 s |", text)
        self.assertIn("| `ruff` | FAIL (ruff check tools ... exited 1) | 1.0 s |", text)
        self.assertIn("Not selected: `mypy`.", text)
        self.assertIn("**RESULT: FAIL** | checks=8 passed=5 failed=1 skipped=2", text)


class UnchangedTree(unittest.TestCase):
    def test_fails_when_a_check_modifies_a_tracked_file(self) -> None:
        code, output = run(["--only", "reformat"], FakeRunner(), tree=FakeTree(change_after=1))
        self.assertEqual(code, 1)
        self.assertEqual(result_lines(output)[TREE], "FAIL")
        self.assertIn("changed: src/M_EXCEL_UI.bas", output)

    def test_a_tree_dirty_before_the_run_is_not_a_failure(self) -> None:
        code, output = run(["--only", "reformat"], FakeRunner(), tree=FakeTree(state=" M README.md\n"))
        self.assertEqual(code, 0)
        self.assertEqual(result_lines(output)[TREE], "PASS")

    def test_outside_a_work_tree_it_is_skipped_locally_and_fails_with_ci(self) -> None:
        _, output = run(["--only", "reformat"], FakeRunner(), tree=FakeTree(state=None))
        self.assertEqual(result_lines(output)[TREE], "SKIPPED")
        code, output = run(["--ci", "--only", "reformat"], FakeRunner(), tree=FakeTree(state=None))
        self.assertEqual(code, 1)
        self.assertEqual(result_lines(output)[TREE], "FAIL")

    def test_reads_a_real_tree_and_leaves_out_the_log_directory(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp).resolve()
            subprocess.run(["git", "init", "-q", str(root)], check=True)
            (root / "a.txt").write_text("one\n", encoding="utf-8")
            subprocess.run(["git", "-C", str(root), "add", "a.txt"], check=True)
            subprocess.run(["git", "-C", str(root), "-c", "user.name=t", "-c", "user.email=t@example.invalid",
                            "commit", "-q", "-m", "init"], check=True)
            logs = root / "verify-logs"
            logs.mkdir()
            before = verify.tree_state(root, logs)
            (logs / "x.log").write_text("log\n", encoding="utf-8")
            self.assertEqual(verify.tree_state(root, logs), before)
            (root / "a.txt").write_text("two\n", encoding="utf-8")
            result = verify.tree_result(before, verify.tree_state(root, logs), ci=True)
        self.assertEqual(result.status, "FAIL")
        self.assertEqual(result.detail, "changed: a.txt")


class Logs(unittest.TestCase):
    def test_writes_one_log_per_check_and_a_report(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            logs = Path(tmp) / "verify-logs"
            code, _ = run(["--logs", str(logs), "--only", "check-repo,mypy"], FakeRunner(failing=["tests"]))
            report = json.loads((logs / "report.json").read_text(encoding="utf-8"))
            mypy_log = (logs / "mypy.log").read_text(encoding="utf-8")
            files = sorted(p.name for p in logs.iterdir())
        self.assertEqual(code, 1)
        self.assertEqual(files, ["check-repo.log", "mypy.log", "report.json"])
        self.assertIn("ran mypy --strict tools\nran mypy --strict tests\n", mypy_log)
        self.assertEqual(report["result"], "FAIL")
        self.assertEqual(len(report["commit"]), 40)
        self.assertEqual([(c["name"], c["status"], c["log"]) for c in report["checks"]],
                         [("check-repo", "PASS", "check-repo.log"), ("mypy", "FAIL", "mypy.log"),
                          (TREE, "PASS", None)])

    def test_run_command_echoes_and_logs_the_output(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            log = Path(tmp) / "x.log"
            out = io.BytesIO()
            fake_stdout = mock.Mock(buffer=out)
            with mock.patch.object(sys, "stdout", fake_stdout):
                status = verify.run_command(
                    [sys.executable, "-c", "import sys; print('out'); print('err', file=sys.stderr); sys.exit(3)"],
                    Path(tmp), log)
            logged = log.read_bytes().replace(b"\r\n", b"\n")
        self.assertEqual(status, 3)
        self.assertEqual(sorted(logged.splitlines()), [b"err", b"out"])
        self.assertEqual(out.getvalue().replace(b"\r\n", b"\n"), logged)


if __name__ == "__main__":
    unittest.main()
