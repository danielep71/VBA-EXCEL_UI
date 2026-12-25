"""Tests for tools/addin_ribbon.py: the Ribbon callbacks and the package edit."""

from __future__ import annotations

import io
import sys
import tempfile
import unittest
import zipfile
from contextlib import redirect_stdout
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))

import addin_ribbon as tool  # noqa: E402

RIBBON = tool.RIBBON.read_bytes()
SOURCE = tool.MODULE.read_text(encoding="cp1252")

CONTENT_TYPES = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
                 b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                 b'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                 b'</Types>')
RELATIONSHIPS = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
                 b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                 b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                 b'relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
WORKBOOK = b"<workbook/>"


class CallbackCheck(unittest.TestCase):
    def test_the_add_in_ribbon_matches_its_module(self) -> None:
        self.assertEqual(tool.check(RIBBON, SOURCE), [])

    def test_each_kind_of_mismatch_is_named(self) -> None:
        cases = {
            "missing": (SOURCE.replace("Public Sub AddIn_OnToggle(", "Public Sub AddIn_Toggled("),
                        "onAction=AddIn_OnToggle: the module declares no such procedure"),
            "private": (SOURCE.replace("Public Sub AddIn_OnLoad(", "Private Sub AddIn_OnLoad("),
                        "AddIn_OnLoad must be a Public Sub"),
            "signature": (SOURCE.replace("ByRef ReturnedVal As Variant", "ByVal ReturnedVal As Variant"),
                          "AddIn_GetPressed must take (byval iribboncontrol, byref variant)"),
            "auto-open": (SOURCE + "\r\nPublic Sub Auto_Open()\r\nEnd Sub\r\n",
                          "declares Auto_Open, which Excel runs when the add-in opens"),
            "id": (SOURCE.replace('"tglGridlines"', '"tglGrid"'),
                   "<toggleButton id=tglGridlines>: the module never names this id"),
            "id in a comment only": (SOURCE.replace('"tglGridlines"', '"tglGrid"')
                                     + "\r\n' Was \"tglGridlines\"\r\n",
                                     "<toggleButton id=tglGridlines>: the module never names this id"),
        }
        for name, (source, expected) in cases.items():
            with self.subTest(name):
                problems = tool.check(RIBBON, source)
                self.assertTrue(any(expected in problem for problem in problems), problems)

    def test_the_ribbon_itself_is_checked(self) -> None:
        duplicate = RIBBON.replace(b'id="btnClear"', b'id="btnCapture"')
        self.assertIn("id btnCapture is used more than once", tool.check(duplicate, SOURCE))
        unknown = RIBBON.replace(b'onAction="AddIn_OnAction"',
                                 b'onAction="AddIn_OnAction" getVisible="AddIn_OnAction"', 1)
        self.assertTrue(any("no known signature" in problem for problem in tool.check(unknown, SOURCE)))
        with self.assertRaisesRegex(tool.RibbonError, "root must be <customUI>"):
            tool.check(RIBBON.replace(b"2009/07/customui", b"2006/01/customui"), SOURCE)


class AddRibbon(unittest.TestCase):
    def setUp(self) -> None:
        self.folder = tempfile.TemporaryDirectory()
        self.addCleanup(self.folder.cleanup)
        self.workbook = Path(self.folder.name) / "EXCEL_UI.xlam"
        with zipfile.ZipFile(self.workbook, "w", zipfile.ZIP_DEFLATED) as package:
            package.writestr("[Content_Types].xml", CONTENT_TYPES)
            package.writestr("_rels/.rels", RELATIONSHIPS)
            package.writestr("xl/workbook.xml", WORKBOOK)

    def run_tool(self, *arguments: str) -> tuple[int, str]:
        out = io.StringIO()
        with redirect_stdout(out):
            code = tool.main(list(arguments))
        return code, out.getvalue()

    def test_add_writes_the_part_its_relationship_and_the_xml_content_type(self) -> None:
        code, out = self.run_tool("add", str(self.workbook))
        self.assertEqual(code, 0, out)
        with zipfile.ZipFile(self.workbook) as package:
            self.assertEqual(package.read(tool.PART), RIBBON)
            self.assertEqual(package.read("xl/workbook.xml"), WORKBOOK)
            self.assertEqual(package.namelist()[0], "[Content_Types].xml")
            rels = package.read("_rels/.rels").decode()
            types = package.read("[Content_Types].xml").decode()
        self.assertIn(f'Type="{tool.RELATIONSHIP_TYPE}" Target="{tool.PART}"', rels)
        self.assertIn('Target="xl/workbook.xml"', rels)
        self.assertIn('<Default Extension="xml" ContentType="application/xml"', types)

        code, out = self.run_tool("add", str(self.workbook))
        self.assertEqual(code, 2)
        self.assertIn("already holds a Ribbon", out)

    def test_a_failed_check_leaves_the_workbook_unchanged(self) -> None:
        before = self.workbook.read_bytes()
        module = Path(self.folder.name) / "M.bas"
        module.write_text(SOURCE.replace("AddIn_OnAction", "AddIn_Clicked"), encoding="cp1252")
        code, out = self.run_tool("add", str(self.workbook), "--module", str(module))
        self.assertEqual(code, 1)
        self.assertIn("RESULT: FAIL", out)
        self.assertEqual(self.workbook.read_bytes(), before)


if __name__ == "__main__":
    unittest.main()
