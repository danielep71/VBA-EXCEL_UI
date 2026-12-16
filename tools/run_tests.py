#!/usr/bin/env python3
"""Run the unit tests under tests/ in parallel, one test class per task.

`python3 -m unittest discover -s tests` runs every test in one process. This
runner discovers the same tests, gives each test class to a pool of worker
processes and reports one combined result, so the suite takes roughly the time
of its slowest classes instead of the sum of all of them. A worker imports a
test module once and keeps it for every class it runs later, so the fixture
repository of tests/gate_fixture.py is built once per worker.

A test module that cannot be imported is reported as an error, as discover
reports it. Tests within a class run in order in one process, and setUpClass,
setUpModule and their tear-downs run as unittest runs them. Workers are
started with the spawn method on every platform, so no state leaks from the
parent into a test.

Usage: python3 tools/run_tests.py [--jobs N] [--slowest N] [--tests DIR]

--jobs defaults to the number of processors; --jobs 1 runs in this process.
Exit status: 0 when every test passed or was skipped, 1 otherwise.
"""

from __future__ import annotations

import argparse
import functools
import io
import multiprocessing
import os
import sys
import time
import unittest
from collections.abc import Iterator
from concurrent.futures import ProcessPoolExecutor
from dataclasses import dataclass
from pathlib import Path

TESTS = Path(__file__).resolve().parents[1] / "tests"


@dataclass(frozen=True)
class Outcome:
    """What one test class did."""

    name: str
    run: int
    failures: int
    errors: int
    skipped: int
    unexpected_successes: int
    seconds: float
    report: str

    @property
    def passed(self) -> bool:
        return self.failures == 0 and self.errors == 0 and self.unexpected_successes == 0


def tests_of(suite: unittest.TestSuite) -> Iterator[unittest.TestCase]:
    for item in suite:
        if isinstance(item, unittest.TestSuite):
            yield from tests_of(item)
        else:
            yield item


def discover(directory: Path) -> tuple[list[tuple[str, int]], list[unittest.TestCase]]:
    """Return each test class with its number of tests, and the import failures."""
    prepare(directory)
    suite = unittest.TestLoader().discover(str(directory), top_level_dir=str(directory))
    counts: dict[str, int] = {}
    broken: list[unittest.TestCase] = []
    for test in tests_of(suite):
        kind = type(test)
        if kind.__module__ == "unittest.loader":
            broken.append(test)
            continue
        name = f"{kind.__module__}.{kind.__qualname__}"
        counts[name] = counts.get(name, 0) + 1
    # The largest classes go first, so a long one does not start last.
    return sorted(counts.items(), key=lambda item: (-item[1], item[0])), broken


def prepare(directory: Path) -> None:
    """Make the test modules importable in a worker, as discover does."""
    if str(directory) not in sys.path:
        sys.path.insert(0, str(directory))


def run_suite(name: str, suite: unittest.TestSuite) -> Outcome:
    stream = io.StringIO()
    start = time.perf_counter()
    result = unittest.TextTestRunner(stream=stream, verbosity=0, buffer=True).run(suite)
    seconds = time.perf_counter() - start
    return Outcome(name, result.testsRun, len(result.failures), len(result.errors), len(result.skipped),
                   len(result.unexpectedSuccesses), seconds,
                   "" if result.wasSuccessful() else stream.getvalue())


def run_class(directory: Path, name: str) -> Outcome:
    """Run one test class; the task each worker receives."""
    prepare(directory)
    return run_suite(name, unittest.defaultTestLoader.loadTestsFromName(name))


def run_all(directory: Path, classes: list[tuple[str, int]], jobs: int) -> list[Outcome]:
    names = [name for name, _ in classes]
    task = functools.partial(run_class, directory)
    if jobs <= 1:
        return [task(name) for name in names]
    context = multiprocessing.get_context("spawn")
    with ProcessPoolExecutor(max_workers=jobs, mp_context=context, initializer=prepare,
                             initargs=(directory,)) as pool:
        return list(pool.map(task, names))


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0] if __doc__ else None)
    parser.add_argument("--jobs", type=int, default=os.cpu_count() or 1,
                        help="worker processes (default: the number of processors)")
    parser.add_argument("--slowest", type=int, default=5, help="list the N slowest classes (default: 5)")
    parser.add_argument("--tests", type=Path, default=TESTS, help="the test directory (default: tests/)")
    args = parser.parse_args(argv)

    start = time.perf_counter()
    directory = args.tests.resolve()
    classes, broken = discover(directory)
    outcomes = run_all(directory, classes, max(1, args.jobs))
    if broken:
        outcomes.append(run_suite("import failures", unittest.TestSuite(broken)))
    seconds = time.perf_counter() - start

    for outcome in outcomes:
        if not outcome.passed:
            print(f"=== {outcome.name}")
            print(outcome.report.rstrip())
    if args.slowest > 0:
        print("Slowest test classes:")
        for outcome in sorted(outcomes, key=lambda o: -o.seconds)[:args.slowest]:
            print(f"  {outcome.seconds:7.1f}s  {outcome.name} ({outcome.run} tests)")

    total = sum(o.run for o in outcomes)
    failed = [o for o in outcomes if not o.passed]
    counts = {"failures": sum(o.failures for o in outcomes), "errors": sum(o.errors for o in outcomes),
              "skipped": sum(o.skipped for o in outcomes),
              "unexpected successes": sum(o.unexpected_successes for o in outcomes)}
    print("-" * 70)
    print(f"Ran {total} tests in {seconds:.3f}s ({len(outcomes)} classes, {max(1, args.jobs)} jobs)")
    detail = ", ".join(f"{key}={value}" for key, value in counts.items() if value)
    print(("FAILED" if failed else "OK") + (f" ({detail})" if detail else ""))
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
