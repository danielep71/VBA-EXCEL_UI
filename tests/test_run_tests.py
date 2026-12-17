"""Tests for the parallel unit-test runner (tools/run_tests.py).

Each test writes a small test directory of its own, so the runner is checked
without running this repository's suite inside itself.
"""

from __future__ import annotations

import contextlib
import io
import sys
import tempfile
import textwrap
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools"))

import run_tests  # noqa: E402

PASSING = """
    import unittest

    class Fine(unittest.TestCase):
        def test_one(self):
            self.assertTrue(True)

        def test_two(self):
            self.assertEqual(1 + 1, 2)

    class Skipping(unittest.TestCase):
        @unittest.skip("not here")
        def test_skipped(self):
            pass
"""

FAILING = """
    import unittest

    class Broken(unittest.TestCase):
        def test_fails(self):
            self.assertEqual("left", "right")
"""


class RunTests(unittest.TestCase):
    def suite(self, modules: dict[str, str]) -> Path:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        root = Path(directory.name)
        for name, text in modules.items():
            (root / f"{name}.py").write_text(textwrap.dedent(text), encoding="utf-8")
        return root

    def main(self, root: Path, jobs: int) -> tuple[int, str]:
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            code = run_tests.main(["--tests", str(root), "--jobs", str(jobs), "--slowest", "0"])
        return code, out.getvalue()

    def test_counts_every_test_of_every_class(self) -> None:
        root = self.suite({"test_rt_counts": PASSING})
        classes, broken = run_tests.discover(root)
        self.assertEqual(classes, [("test_rt_counts.Fine", 2), ("test_rt_counts.Skipping", 1)])
        self.assertEqual(broken, [])

    def test_passes_and_reports_skips(self) -> None:
        code, out = self.main(self.suite({"test_rt_pass": PASSING}), 1)
        self.assertEqual(code, 0, out)
        self.assertIn("Ran 3 tests", out)
        self.assertIn("OK (skipped=1)", out)

    def test_a_failure_in_a_worker_fails_the_run(self) -> None:
        code, out = self.main(self.suite({"test_rt_ok": PASSING, "test_rt_bad": FAILING}), 2)
        self.assertEqual(code, 1, out)
        self.assertIn("=== test_rt_bad.Broken", out)
        self.assertIn("'left' != 'right'", out)
        self.assertIn("FAILED (failures=1, skipped=1)", out)

    def test_a_module_that_cannot_be_imported_is_an_error(self) -> None:
        code, out = self.main(self.suite({"test_rt_import": "import no_such_module_here\n"}), 1)
        self.assertEqual(code, 1, out)
        self.assertIn("no_such_module_here", out)
        self.assertIn("errors=1", out)


if __name__ == "__main__":
    unittest.main()
