#!/usr/bin/env python3
"""
House-style reformatter for VBA .bas modules.

The normal form is the style of docs/VBA_HOUSE_STYLE.md, built by vba_house.py.
``--check`` reports every file that differs from it and ``--write`` rewrites
the files in place. Before any write, a token and statement comparison proves
that only layout and the renames declared in house_style changed. This is
bounded lexical evidence, not VBA compilation. ``--selftest`` runs the
formatter's fixtures.
"""

import os
import re
import stat
import sys
import tempfile
from collections.abc import Sequence
from pathlib import Path

import vba_house
import vba_house_rules
from vba_lex import LexicalError, executable_signature


def reformat(path: str | Path, module_name: str) -> str:
    with open(path, encoding="latin-1") as fh:
        return reformat_text(fh.read(), module_name)


def reformat_text(text: str, module_name: str) -> str:
    """The module in the house style; raises LexicalError if tokens would change."""
    return reformat_with_todos(text, module_name)[0]


def reformat_with_todos(text: str, module_name: str) -> tuple[str, list[tuple[str, str]]]:
    """Rewrite into the style, then prove the executable tokens are the same.

    Only the renames declared in house_style may differ: error-handling labels
    in a label or jump position, and PROC inside the procedures that declare it.
    The second item lists what a person still has to settle.
    """
    result, todos = vba_house.format_module(text, module_name)
    if executable_signature(vba_house.renamed_source(text, module_name)) != executable_signature(result):
        raise LexicalError("formatting would change executable tokens or statement boundaries")
    return result, todos


def atomic_write(path: str | Path, data: bytes) -> None:
    """Replace one regular file only after a complete, flushed temporary write.

    Same-directory replace is atomic; multi-file writes are not a transaction.
    Symlinks are refused. Existing permission bits are preserved.
    """
    path = Path(path)
    if path.is_symlink():
        raise OSError("refusing to replace a symbolic link")
    mode = stat.S_IMODE(path.stat().st_mode) if path.exists() else 0o644
    fd, name = tempfile.mkstemp(prefix=".reformat-", dir=path.parent)
    try:
        with os.fdopen(fd, "wb") as fh:
            fh.write(data)
            fh.flush()
            os.fsync(fh.fileno())
        os.chmod(name, mode)
        os.replace(name, path)
    finally:
        if os.path.exists(name):
            os.unlink(name)



VB_NAME_RE = re.compile(r'^Attribute\s+VB_Name\s*=\s*"([^"]+)"')


def module_name_of(path: str | Path) -> str | None:
    """Read the module name from the file's own VB_Name attribute.

    Taking the name from the file rather than the command line removes a class
    of caller error: a mismatched name silently changes the module header the
    formatter writes, and the result still looks plausible.
    """
    with open(path, encoding="latin-1") as fh:
        for line in fh:
            m = VB_NAME_RE.match(line.strip())
            if m:
                return str(m.group(1))
    return None


def hand_edits(path: str | Path, name: str) -> str:
    """One line naming the rules of the style that rewriting cannot settle."""
    found = vba_house_rules.findings(Path(path).read_text(encoding="ascii"), name)
    counts = vba_house_rules.summarise(found)
    return ", ".join(f"{rule} {count}" for rule, count in counts.items() if count)


def check(paths: Sequence[str | Path]) -> int:
    """Report which files are not already in the formatter's normal form.

    Exit status is the point: this is what makes a formatter gate possible.
    Normal form is required to be idempotent, and the self-test verifies that
    property for every named fixture. A file that differs from its formatted
    output has drifted from the normal form this tool currently defines.
    """
    failed: list[str | Path] = []
    for path in paths:
        name = module_name_of(path)
        if name is None:
            print(f"FAIL {path}: no Attribute VB_Name")
            failed.append(path)
            continue

        try:
            expected = reformat(path, name).encode("ascii")
        except (ValueError, OSError) as exc:
            print(f"FAIL {path}: {exc}")
            failed.append(path)
            continue
        with open(path, "rb") as fh:
            actual = fh.read()

        if actual == expected:
            print(f"ok   {path}")
            pending = hand_edits(path, name)
            if pending:
                print(f"note {path}: for a person to settle: {pending}")
        else:
            print(f"FAIL {path}: not in house-style normal form "
                  f"({len(actual) - len(expected):+d} bytes)")
            failed.append(path)

    return 1 if failed else 0


def write(paths: Sequence[str | Path]) -> int:
    """Preflight every input, then atomically replace each changed file."""
    prepared: list[tuple[str | Path, bytes]] = []
    try:
        for path in paths:
            name = module_name_of(path)
            if name is None:
                raise LexicalError(f"{path}: no Attribute VB_Name")
            data = reformat(path, name).encode("ascii")
            prepared.append((path, data))
        for path, data in prepared:
            if Path(path).read_bytes() != data:
                atomic_write(path, data)
            print(f"ok   {path}")
            pending = hand_edits(path, module_name_of(path) or "")
            if pending:
                print(f"note {path}: for a person to settle: {pending}")
    except (ValueError, OSError) as exc:
        print(f"FAIL {exc}")
        return 1
    return 0


def selftest() -> list[str]:
    """Return a list of failure descriptions; empty means every rule holds.

    A defect in this file cannot be caught by the VBA regression suite, and
    --check passing proves only that today's modules happen not to contain a
    construct that trips it, so the fixtures state each rule on its own.
    """
    from house_format_fixtures import house_selftest
    from reformat_fixtures import lexical_selftest
    return lexical_selftest() + house_selftest()


def run_selftest() -> int:
    failures = selftest()
    if not failures:
        print("ok   self-test: house-style, lexical and write fixtures hold")
        return 0
    print(f"FAIL self-test: {len(failures)} rule(s) broken\n")
    for f in failures:
        print(f"  - {f}")
    return 1


USAGE = """usage:
  reformat.py --selftest                       verify the rules themselves
  reformat.py --check <file.bas> ...           report drift, exit 1 if any
  reformat.py --write <file.bas> ...           normalise in place
  reformat.py <src> <dst> <module_name>        explicit form
"""


def main(argv: list[str]) -> int:
    args = list(argv)
    if args and args[0] == "--selftest":
        return run_selftest()
    if args and args[0] == "--check":
        return check(args[1:])
    if args and args[0] == "--write":
        return write(args[1:])
    if len(args) == 3:
        src, dst, name = args
        atomic_write(dst, reformat(src, name).encode("ascii"))
        print(f"wrote {dst}")
        return 0
    sys.stderr.write(USAGE)
    return 2


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
