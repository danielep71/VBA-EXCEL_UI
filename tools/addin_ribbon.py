#!/usr/bin/env python3
"""Check the Ribbon of the add-in against its module, and put it into a built .xlam.

Guards the Excel certification of the add-in: Excel drops the whole tab without
a message when a callback is missing, and calls a callback with the wrong
signature only to fail when the control is used, so neither shows up until
someone clicks through the tab.

check compares addin/customUI14.xml with addin/M_EXCEL_UI_ADDIN.bas:

- the root is <customUI> in the Office 2010 namespace, and every id is unique;
- every callback the XML names is a Public Sub of the module with the
  signature Excel passes for that control and attribute (SIGNATURES); a
  callback attribute with no known signature is refused;
- every control with a callback has its id as a string literal in the module,
  where the callbacks select the element or action by Control.Id;
- the module declares no procedure that Excel runs when the add-in opens
  (Auto_Open, Auto_Activate, Auto_Deactivate, Workbook_Open). The Ribbon's
  onLoad is the only code that runs on opening.

add WORKBOOK runs the same check, then writes the XML into the workbook as
customUI/customUI14.xml, adds its relationship to _rels/.rels and, when
missing, the content type of .xml parts. It refuses a workbook that already
holds a Ribbon. Every other part is kept byte for byte.

Exit status: 0 when the check passes (and the Ribbon was added), 1 when it
finds a problem, 2 for an error in the arguments or the input.
"""

from __future__ import annotations

import argparse
import os
import re
import sys
import tempfile
import zipfile
from collections.abc import Sequence
from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree

from vba_lex import LexicalError, split_code_comment

ROOT = Path(__file__).resolve().parents[1]
RIBBON = ROOT / "addin" / "customUI14.xml"
MODULE = ROOT / "addin" / "M_EXCEL_UI_ADDIN.bas"

NAMESPACE = "http://schemas.microsoft.com/office/2009/07/customui"
PART = "customUI/customUI14.xml"
RELATIONSHIP_TYPE = "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"
RELATIONSHIP_ID = "rIdExcelUiRibbon"
RELATIONSHIPS = "_rels/.rels"
RELATIONSHIPS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CONTENT_TYPES = "[Content_Types].xml"
CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

# The parameters Excel passes, as (passing, type), by element and attribute.
CONTROL = ("byval", "iribboncontrol")
SIGNATURES: dict[tuple[str, str], list[tuple[str, str]]] = {
    ("customUI", "onLoad"): [("byval", "iribbonui")],
    ("button", "onAction"): [CONTROL],
    ("toggleButton", "onAction"): [CONTROL, ("byval", "boolean")],
    ("toggleButton", "getPressed"): [CONTROL, ("byref", "variant")],
    ("toggleButton", "getEnabled"): [CONTROL, ("byref", "variant")],
    ("button", "getEnabled"): [CONTROL, ("byref", "variant")],
}
CALLBACK_ATTRIBUTE = re.compile(r"^(on|get)[A-Z]\w*$")
OPEN_HANDLERS = {"auto_open", "auto_activate", "auto_deactivate", "workbook_open"}

DECLARATION = re.compile(
    r"^\s*(?:(?P<visibility>Public|Private|Friend)\s+)?(?:Static\s+)?(?P<kind>Sub|Function)\s+"
    r"(?P<name>[A-Za-z]\w*)\s*\((?P<parameters>[^)]*)\)", re.IGNORECASE)
PARAMETER = re.compile(
    r"^(?:Optional\s+)?(?:(?P<passing>ByVal|ByRef)\s+)?(?:ParamArray\s+)?[A-Za-z]\w*(?:\(\))?"
    r"(?:\s+As\s+(?P<type>[\w.]+))?", re.IGNORECASE)
CONTINUATION = re.compile(r" _\r?\n\s*")


class RibbonError(Exception):
    """An input that cannot be read or a workbook that cannot take the Ribbon."""


@dataclass(frozen=True)
class Procedure:
    name: str
    public: bool
    kind: str
    parameters: list[tuple[str, str]]


def procedures(source: str) -> dict[str, Procedure]:
    """The procedures a module declares, by lower-case name."""
    found: dict[str, Procedure] = {}
    for line in CONTINUATION.sub(" ", source).splitlines():
        match = DECLARATION.match(line)
        if match is None:
            continue
        parameters = []
        for text in filter(None, (part.strip() for part in match["parameters"].split(","))):
            item = PARAMETER.match(text)
            passing = (item["passing"] if item and item["passing"] else "ByRef").lower()
            kind = (item["type"] if item and item["type"] else "Variant").rsplit(".", 1)[-1].lower()
            parameters.append((passing, kind))
        visibility = (match["visibility"] or "Public").lower()
        found[match["name"].lower()] = Procedure(match["name"], visibility == "public", match["kind"].lower(),
                                                 parameters)
    return found


def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def parse_ribbon(xml: bytes) -> ElementTree.Element:
    try:
        root = ElementTree.fromstring(xml)
    except ElementTree.ParseError as error:
        raise RibbonError(f"the Ribbon is not well-formed XML: {error}") from None
    if root.tag != f"{{{NAMESPACE}}}customUI":
        raise RibbonError(f"the Ribbon's root must be <customUI> in the namespace {NAMESPACE}")
    return root


def without_comments(source: str) -> str:
    """The module source with its comments removed, string literals kept."""
    kept = []
    for line in source.splitlines():
        try:
            kept.append(split_code_comment(line)[0])
        except LexicalError:
            kept.append(line)
    return "\n".join(kept)


def check(xml: bytes, source: str) -> list[str]:
    """The problems of the Ribbon against the module source; empty when there is none."""
    root = parse_ribbon(xml)
    declared = procedures(source)
    code = without_comments(source)
    problems: list[str] = []
    seen_ids: set[str] = set()
    for element in root.iter():
        tag = local_name(element.tag)
        control_id = element.get("id")
        if control_id is not None:
            if control_id in seen_ids:
                problems.append(f"id {control_id} is used more than once")
            seen_ids.add(control_id)
        callbacks = [(attribute, value) for attribute, value in element.attrib.items()
                     if CALLBACK_ATTRIBUTE.match(attribute)]
        for attribute, name in callbacks:
            where = f"<{tag}{' id=' + control_id if control_id else ''}> {attribute}={name}"
            expected = SIGNATURES.get((tag, attribute))
            procedure = declared.get(name.lower())
            if expected is None:
                problems.append(f"{where}: no known signature for this callback; add it to SIGNATURES")
            elif procedure is None:
                problems.append(f"{where}: the module declares no such procedure")
            elif not procedure.public or procedure.kind != "sub":
                problems.append(f"{where}: {procedure.name} must be a Public Sub")
            elif procedure.parameters != expected:
                wanted = ", ".join(f"{p} {t}" for p, t in expected)
                problems.append(f"{where}: {procedure.name} must take ({wanted})")
        if callbacks and control_id is not None and f'"{control_id}"' not in code:
            problems.append(f"<{tag} id={control_id}>: the module never names this id")
    for key in sorted(OPEN_HANDLERS & set(declared)):
        problems.append(f"the module declares {declared[key].name}, which Excel runs when the add-in opens")
    return problems


def add_relationship(rels: bytes) -> bytes:
    ElementTree.register_namespace("", RELATIONSHIPS_NS)
    root = ElementTree.fromstring(rels)
    if any(item.get("Id") == RELATIONSHIP_ID for item in root):
        raise RibbonError(f"{RELATIONSHIPS} already holds the relationship {RELATIONSHIP_ID}")
    ElementTree.SubElement(root, f"{{{RELATIONSHIPS_NS}}}Relationship",
                           {"Id": RELATIONSHIP_ID, "Type": RELATIONSHIP_TYPE, "Target": PART})
    return serialize(root)


def add_xml_content_type(types: bytes) -> bytes:
    ElementTree.register_namespace("", CONTENT_TYPES_NS)
    root = ElementTree.fromstring(types)
    if any(local_name(item.tag) == "Default" and str(item.get("Extension")).lower() == "xml" for item in root):
        return types
    default = ElementTree.Element(f"{{{CONTENT_TYPES_NS}}}Default",
                                  {"Extension": "xml", "ContentType": "application/xml"})
    root.insert(0, default)
    return serialize(root)


def serialize(root: ElementTree.Element) -> bytes:
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + ElementTree.tostring(root)


def add_ribbon(workbook: Path, xml: bytes) -> None:
    """Write the Ribbon into the workbook in place, keeping every other part."""
    try:
        with zipfile.ZipFile(workbook) as package:
            parts = [(info, package.read(info.filename)) for info in package.infolist()]
    except (OSError, zipfile.BadZipFile) as error:
        raise RibbonError(f"{workbook} is not a readable Office package: {error}") from None
    names = {info.filename for info, _ in parts}
    if any(name.lower().startswith("customui/") for name in names):
        raise RibbonError(f"{workbook} already holds a Ribbon")
    for required in (RELATIONSHIPS, CONTENT_TYPES):
        if required not in names:
            raise RibbonError(f"{workbook} has no {required}")
    handle, temporary = tempfile.mkstemp(suffix=".tmp", dir=workbook.parent)
    os.close(handle)
    try:
        with zipfile.ZipFile(temporary, "w") as package:
            for info, data in parts:
                if info.filename == RELATIONSHIPS:
                    data = add_relationship(data)
                elif info.filename == CONTENT_TYPES:
                    data = add_xml_content_type(data)
                package.writestr(info, data, compress_type=info.compress_type)
            package.writestr(PART, xml, compress_type=zipfile.ZIP_DEFLATED)
        os.replace(temporary, workbook)
    finally:
        if os.path.exists(temporary):
            os.remove(temporary)


def main(arguments: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("command", choices=("check", "add"))
    parser.add_argument("workbook", nargs="?", type=Path, help="the .xlam that add writes the Ribbon into")
    parser.add_argument("--ribbon", type=Path, default=RIBBON, help="the RibbonX file (default: %(default)s)")
    parser.add_argument("--module", type=Path, default=MODULE, help="the callback module (default: %(default)s)")
    options = parser.parse_args(arguments)
    if (options.command == "add") != (options.workbook is not None):
        parser.error("add needs WORKBOOK, and check takes none")
    try:
        xml = options.ribbon.read_bytes()
        source = options.module.read_text(encoding="cp1252")
        problems = check(xml, source)
        for problem in problems:
            print(f"FAIL {problem}")
        if problems:
            print("RESULT: FAIL")
            return 1
        print(f"ok   {options.ribbon.name}: every callback is a Public Sub of {options.module.name} "
              f"with the signature Excel passes")
        if options.command == "add":
            add_ribbon(options.workbook, xml)
            print(f"ok   {PART} added to {options.workbook.name}")
    except (OSError, RibbonError) as error:
        print(f"ERROR: {error}")
        return 2
    print("RESULT: PASS")
    return 0


if __name__ == "__main__":
    sys.exit(main())
