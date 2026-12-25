"""Lexical and write fixtures of reformat.py: the token comparison and atomic_write."""
import contextlib
import io
import os
import tempfile
from pathlib import Path
from unittest.mock import patch

from vba_lex import code_only, executable_signature, regions, split_code_comment


def lexical_selftest() -> list[str]:
    import reformat as f
    failures: list[str] = []

    def require(condition: bool, name: str) -> None:
        if not condition:
            failures.append('lexical: ' + name)

    def module(fragment: str) -> str:
        return 'Attribute VB_Name = "M_PROBE"\r\nOption Explicit\r\nPrivate Sub Probe()\r\n' + fragment + '\r\nEnd Sub\r\n'

    require(''.join(code_only('x = "GoTo Missing": Rem Resume Missing').split()) == 'x=:', 'analyzer masks data/comments')
    require(regions('Rem "')[0][0] == 'comment', 'Rem owns unterminated quote')
    # Comparator negative controls: real executable/literal/options changes
    # must not be normalized away as if they were formatting.
    for before, after in [('x=1', 'x=2'), ('x="a"', 'x="b"'),
                          ('Dim x As Long', 'Dim xAs Long'),
                          ('x=1:y=2', 'x=1\ny=2')]:
        require(executable_signature(before) != executable_signature(after), 'negative control ' + before)
    require(executable_signature('Option Explicit\nx=1') != executable_signature('x=1'), 'option insertion rejected')
    require(executable_signature('#If X Then\nOption Explicit\n#End If') != executable_signature('Option Explicit\n#If X Then\n#End If'), 'conditional option movement rejected')
    # An apostrophe inside a literal is data, not the start of a comment.
    declaration = 'Const S As String = "a\'b"'
    require(declaration.split("'", 1)[0] != split_code_comment(declaration)[0], 'first-apostrophe split control')

    with tempfile.TemporaryDirectory() as directory:
        p = Path(directory) / 'probe.bas'
        original = module('Dim x As Long').encode('ascii')
        p.write_bytes(original)
        os.chmod(p, 0o640)
        with patch.object(os, 'replace', side_effect=OSError('injected replace failure')):
            try:
                f.atomic_write(p, b'new')
            except OSError:
                pass
        require(p.read_bytes() == original, 'replace failure preserves original')
        require(list(Path(directory).glob('.reformat-*')) == [], 'replace failure removes temporary')
        with patch.object(os, 'fsync', side_effect=OSError('injected flush failure')):
            try:
                f.atomic_write(p, b'new')
            except OSError:
                pass
        require(p.read_bytes() == original, 'flush failure preserves original')
        require(list(Path(directory).glob('.reformat-*')) == [], 'flush failure removes temporary')
        bad = Path(directory) / 'bad.bas'
        bad.write_bytes(module('x = "unfinished').encode('ascii'))
        with contextlib.redirect_stdout(io.StringIO()):
            require(f.write([p, bad]) == 1, 'batch validation fails')
        require(p.read_bytes() == original, 'batch preflight does not modify first file')
        f.atomic_write(p, b'complete')
        require(p.read_bytes() == b'complete', 'successful replace')
        require(p.stat().st_mode & 0o777 == 0o640, 'permission preservation')
    return failures
