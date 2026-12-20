"""One passing and at least one failing fixture for every check in CHECKS.

A gate check that silently stops detecting its defect still prints ``ok``.
Each class below runs one check against a copy of this repository: unchanged,
the check must report nothing; with one deliberate defect, it must report a
finding that names it. The self-test checks are proved the same way, by
breaking the rule their fixtures exercise and expecting the self-test to say so.
"""

import hashlib
import json
import os
import re
import unittest
from collections.abc import Callable
from typing import Any
from unittest.mock import patch

from gate_fixture import (
    PLANT,
    PLANT_PATH,
    REPO,
    GateTestCase,
    check_repo,
    house_rules_fixtures,
    house_style,
    planted_module,
    reformat,
    vba_api,
    vba_house_rules,
    wiki_badges,
)

RUNTIME = "src/M_EXCEL_UI_RUNTIME.bas"
UI = "src/M_EXCEL_UI.bas"
TESTS = "test/M_EXCEL_UI_TEST_HARNESS.bas"
TITLEBAR_TESTS = "test/M_EXCEL_UI_TEST_TITLEBAR.bas"
CERTIFICATION_TESTS = "test/M_EXCEL_UI_TEST_CERTIFICATION.bas"
BUILDER = "demo/M_DEMO_BUILDER.bas"
DEMO = "demo/M_EXCEL_UI_DEMO.bas"
WORKFLOW = ".github/workflows/static-checks.yml"
CURRENT = (REPO / "VERSION").read_text(encoding="utf-8").strip()
NEXT = ".".join(CURRENT.split(".")[:2] + [str(int(CURRENT.split(".")[2]) + 1)])
OTHER = "0.9.9"
RULE = "'" + "=" * 78 + "\r\n"
NEVER = re.compile(r"(?!)")


class RepositoryPolicy(GateTestCase):
    check = "repository policy"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_when_a_broad_rule_ignores_authoritative_source(self) -> None:
        self.repo.append(".gitignore", "\n*.bas\n")
        self.assertFails("Authoritative path ignored: src/mutant.bas")


class RepositoryPolicySelfTest(GateTestCase):
    check = "repository policy self-test"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_when_the_baseline_policy_is_already_broken(self) -> None:
        self.repo.replace(".gitignore", "/.mutation-scratch/\n", "")
        self.assertFails("baseline")


class ModuleInventory(GateTestCase):
    check = "module inventory"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_on_a_module_outside_the_module_directories(self) -> None:
        self.repo.write("docs/M_STRAY.bas", 'Attribute VB_Name = "M_STRAY"\r\n')
        self.assertFails("docs/M_STRAY.bas: VBA module tracked outside")

    def test_fails_on_a_module_in_a_nested_directory(self) -> None:
        self.repo.write("test/fixtures/M_NESTED.bas", 'Attribute VB_Name = "M_NESTED"\r\n')
        self.assertFails("test/fixtures/M_NESTED.bas: VBA module tracked outside")

    def test_fails_on_an_undocumented_production_module(self) -> None:
        self.repo.write("src/M_EXCEL_UI_EXTRA.bas", 'Attribute VB_Name = "M_EXCEL_UI_EXTRA"\r\n')
        self.assertFails("src/M_EXCEL_UI_EXTRA.bas: production module is not in the production configuration",
                         "src/M_EXCEL_UI_EXTRA.bas: production module in no public API section")

    def test_fails_on_a_documented_production_module_that_is_not_tracked(self) -> None:
        self.repo.remove("src/M_EXCEL_UI_SNAPSHOT.bas")
        self.assertFails("src/M_EXCEL_UI_SNAPSHOT.bas: listed in the production configuration of "
                         "tools/vba-projects.json but not tracked")

    def test_fails_when_the_installation_import_order_differs_from_the_manifest(self) -> None:
        self.repo.replace("INSTALLATION.md", "| 1 | `src/M_EXCEL_UI_RUNTIME.bas`", "| 1 | `src/M_EXCEL_UI.bas`")
        self.assertFails("INSTALLATION.md: the production import order is src/M_EXCEL_UI.bas, ")

    def test_fails_when_the_installation_import_order_is_not_generated(self) -> None:
        self.repo.replace("INSTALLATION.md", "<!-- generated:modules:production -->\n", "")
        self.assertFails("INSTALLATION.md: no generated:modules:production block")

    def test_fails_when_the_manifest_cannot_be_read(self) -> None:
        self.repo.write("tools/vba-projects.json", "{ not json\n")
        self.assertFails("tools/vba-projects.json is not valid JSON")


class VbaProjectManifest(GateTestCase):
    check = "VBA project manifest"
    MANIFEST = "tools/vba-projects.json"

    def edit(self, change: Callable[[dict[str, Any]], object]) -> None:
        manifest = json.loads(self.repo.read_text(self.MANIFEST))
        change(manifest)
        self.repo.write(self.MANIFEST, json.dumps(manifest, indent=2) + "\n")

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_when_a_module_is_missing_from_the_manifest(self) -> None:
        self.edit(lambda m: m["configurations"]["development"]["modules"].remove(TESTS))
        self.assertFails(f"development does not list {TESTS}",
                         f"{TESTS}: tracked module is in no configuration of {self.MANIFEST}")

    def test_fails_on_a_new_module_that_no_configuration_lists(self) -> None:
        self.repo.write("demo/M_DEMO_EXTRA.bas", 'Attribute VB_Name = "M_DEMO_EXTRA"\r\n')
        self.assertFails("demo does not list demo/M_DEMO_EXTRA.bas",
                         "demo/M_DEMO_EXTRA.bas: tracked module is in no configuration")

    def test_fails_on_a_listed_path_that_does_not_exist(self) -> None:
        self.edit(lambda m: m["configurations"]["production"]["modules"].append("src/M_GONE.bas"))
        self.assertFails("production lists src/M_GONE.bas, which does not exist")

    def test_fails_on_a_listed_file_that_git_does_not_track(self) -> None:
        self.repo.write("src/M_LOCAL.bas", 'Attribute VB_Name = "M_LOCAL"\r\n', track=False)
        self.edit(lambda m: m["configurations"]["production"]["modules"].append("src/M_LOCAL.bas"))
        self.assertFails("production lists src/M_LOCAL.bas, which Git does not track")

    def test_fails_on_a_module_in_the_wrong_configuration_or_listed_twice(self) -> None:
        def change(manifest: dict[str, Any]) -> None:
            manifest["configurations"]["production"]["modules"].append(TESTS)
            manifest["configurations"]["demo"]["modules"].append(BUILDER)
        self.edit(change)
        self.assertFails(f"production lists {TESTS}, which does not belong to it",
                         f"demo lists {BUILDER} more than once")

    def test_fails_on_document_modules_or_a_missing_configuration(self) -> None:
        def change(manifest: dict[str, Any]) -> None:
            manifest["document_modules"] = ["src/ThisWorkbook.cls"]
            del manifest["configurations"]["demo"]
        self.edit(change)
        self.assertFails("document_modules must be an empty list",
                         "configuration 'demo' has no list of module paths",
                         f"{BUILDER}: tracked module is in no configuration")

    def test_fails_on_a_missing_or_unusable_module_description(self) -> None:
        def change(manifest: dict[str, Any]) -> None:
            del manifest["module_descriptions"][TESTS]
            manifest["module_descriptions"][RUNTIME] = "Host | operations"
            manifest["module_descriptions"]["src/M_GONE.bas"] = "Gone"
        self.edit(change)
        self.assertFails(f"module_descriptions has no description for {TESTS}",
                         f"the description of {RUNTIME} must be one line without '|'",
                         "module_descriptions describes src/M_GONE.bas, which no configuration lists")

    def test_fails_when_module_descriptions_is_not_a_map(self) -> None:
        self.edit(lambda m: m.update(module_descriptions=[]))
        self.assertFails("module_descriptions must map each module path to its description")

    def test_fails_on_an_invalid_pattern(self) -> None:
        self.edit(lambda m: m["project_name_patterns"].append("^M_("))
        self.assertFails("project name pattern '^M_(' is invalid")

    def test_fails_on_a_manifest_that_does_not_parse_or_is_missing(self) -> None:
        self.repo.write(self.MANIFEST, "{ not json\n")
        self.assertFails(f"{self.MANIFEST} is not valid JSON")
        self.repo.remove(self.MANIFEST)
        self.assertFails(f"{self.MANIFEST} is missing")


class RequiredFiles(GateTestCase):
    check = "required files"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_on_a_missing_file(self) -> None:
        self.repo.remove("LICENSE")
        self.assertFails("missing LICENSE")

    def test_fails_on_a_directory_in_place_of_a_file(self) -> None:
        self.repo.remove("VERSION")
        self.repo.path("VERSION").mkdir()
        self.assertFails("VERSION is a directory, not a file")


class ModuleNames(GateTestCase):
    check = "module names"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_on_a_name_that_differs_from_the_file(self) -> None:
        self.repo.replace(RUNTIME, '"M_EXCEL_UI_RUNTIME"', '"M_WRONG"')
        self.assertFails(f"{RUNTIME}: declares 'M_WRONG', expected 'M_EXCEL_UI_RUNTIME'")

    def test_fails_when_line_one_is_not_the_name_attribute(self) -> None:
        self.repo.write(RUNTIME, b"' comment\r\n" + self.repo.read_bytes(RUNTIME))
        self.assertFails(f"{RUNTIME}: no Attribute VB_Name on line 1")


class OptionPolicy(GateTestCase):
    check = "option policy"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_without_option_explicit(self) -> None:
        self.repo.replace(BUILDER, "Option Explicit\r\n", "")
        self.assertFails(f"{BUILDER}: missing Option Explicit")

    def test_fails_without_option_private_module_in_a_test_module(self) -> None:
        self.repo.replace(TESTS, "Option Private Module\r\n", "")
        self.assertFails(f"{TESTS}: missing Option Private Module")


class EncodingAndLineEndings(GateTestCase):
    check = "encoding and line endings"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_on_each_defect_class(self) -> None:
        self.repo.append(RUNTIME, b"x \t\xe9\n")
        self.assertFails(f"{RUNTIME}: 1 bare LF", f"{RUNTIME}: contains tab characters",
                         f"{RUNTIME}: 1 non-ASCII bytes", "trailing whitespace")


class BannerRuleWidths(GateTestCase):
    check = "banner rule widths"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_on_a_short_rule(self) -> None:
        self.repo.replace(RUNTIME, RULE, "'" + "=" * 70 + "\r\n")
        self.assertFails("rule is 71 cols, expected 79")


class HouseLabels(GateTestCase):
    check = "house labels"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_on_a_label_outside_the_house_vocabulary(self) -> None:
        self.repo.replace(RUNTIME, "\r\nEnd Sub\r\n", "\r\nBogus_Label:\r\nEnd Sub\r\n")
        self.assertFails("non-house label 'Bogus_Label'")

    def test_fails_on_the_spelling_of_the_other_state_of_the_style(self) -> None:
        other = house_style.labels(not house_style.HOUSE_STYLE_ACTIVE)
        self.repo.replace(RUNTIME, "\r\nEnd Sub\r\n", f"\r\n{other.handler}:\r\nEnd Sub\r\n")
        self.assertFails(f"non-house label '{other.handler}'")

    def test_the_vocabulary_follows_the_switch(self) -> None:
        # The tree speaks one vocabulary; the other state of the switch must reject it.
        with patch.object(house_style, "HOUSE_STYLE_ACTIVE", not house_style.HOUSE_STYLE_ACTIVE):
            self.assertFails("non-house label")


class BreakStatements(GateTestCase):
    check = "break statements"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_on_stop_and_on_debug_assert(self) -> None:
        self.repo.replace(RUNTIME, "\r\nEnd Sub\r\n",
                          "\r\n        Stop\r\n        If True Then Debug.Assert False\r\nEnd Sub\r\n", count=1)
        self.assertFails(f"{RUNTIME}:", "Stop halts Excel in break mode",
                         "Debug.Assert halts Excel in break mode")

    def test_fails_after_a_line_number(self) -> None:
        self.repo.replace(RUNTIME, "\r\nEnd Sub\r\n",
                          "\r\n10 Stop\r\n20 Debug.Assert False\r\nEnd Sub\r\n", count=1)
        self.assertFails("Stop halts Excel in break mode", "Debug.Assert halts Excel in break mode")

    def test_comments_strings_and_debug_print_pass(self) -> None:
        self.repo.replace(RUNTIME, "\r\nEnd Sub\r\n",
                          "\r\n    'Stop here\r\n        Debug.Print \"Stop\" ' Debug.Assert\r\n"
                          "        StopCount = 0\r\nEnd Sub\r\n", count=1)
        self.assertPasses()


class VbaAnalyzer(GateTestCase):
    check = "VBA analyzer"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_on_an_unresolved_project_reference(self) -> None:
        self.repo.replace(RUNTIME, "\r\nEnd Sub\r\n", "\r\n    UI_DoesNotExist\r\nEnd Sub\r\n")
        self.assertFails("unresolved project reference UI_DoesNotExist")


class VbaAnalyzerSelfTest(GateTestCase):
    check = "VBA analyzer self-test"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_when_the_analyzer_reports_nothing(self) -> None:
        with patch("vba_analyze_fixtures.analyze", return_value=([], [])):
            self.assertFails("unresolved direct call")


class VbaSyntax(GateTestCase):
    check = "VBA syntax"
    END_SUB = "\r\nEnd Sub\r\n"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_on_a_parenthesis_that_nothing_opened(self) -> None:
        self.repo.replace(TESTS, "            FindingSummary:=FindingSummary\r\n",
                          "            FindingSummary:=FindingSummary)\r\n")
        self.assertFails(f"{TESTS}:", "TST_CertComposeEvidence: parentheses: "
                         "a closing parenthesis has no opening parenthesis",
                         "FindingSummary:=FindingSummary)")

    def test_fails_when_a_long_takes_a_longptr_expression(self) -> None:
        self.repo.replace(TITLEBAR_TESTS,
                          "    Dim FixtureOwned        As LongPtr         'Owned bits the fixture writes",
                          "    Dim FixtureOwned        As Long            'Owned bits the fixture writes")
        self.repo.replace(TITLEBAR_TESTS, "                    FixtureOwned = TST_WS_BORDER\r\n",
                          "                    FixtureOwned = EntryStyle And TST_TITLEBAR_OWNED_MASK\r\n")
        found = self.assertFails(f"{TITLEBAR_TESTS}:", "vba7-x64: TST_Case_TitleBarVisibilityRequiresCompleteCaption: ",
                                 "longptr-assignment: FixtureOwned is declared Long but the expression "
                                 "reads EntryStyle, a LongPtr")
        self.assertFalse([f for f in found if "legacy-x86" in f or "vba7-x86" in f], found)

    def test_fails_when_a_block_is_closed_twice(self) -> None:
        self.repo.replace(RUNTIME, self.END_SUB, "\r\n    End If" + self.END_SUB)
        self.assertFails(f"{RUNTIME}:", "blocks: End If has no open If")

    def test_fails_when_only_the_legacy_arm_loses_its_end_if(self) -> None:
        text = self.repo.read_bytes(RUNTIME).decode("ascii")
        arms = ("#If VBA7 Then\r\n    If True Then\r\n    End If\r\n#Else\r\n    If True Then\r\n#End If\r\n")
        end = text.index(self.END_SUB)
        self.repo.write(RUNTIME, (text[:end] + "\r\n" + arms.rstrip("\r\n") + text[end:]).encode("ascii"))
        found = self.assertFails("legacy-x86: ", "blocks: If opened at line")
        self.assertFalse([f for f in found if "vba7-" in f], found)

    def test_fails_on_too_many_line_continuations(self) -> None:
        call = "    Debug.Print 1" + " _\r\n        + 1" * 25
        self.repo.replace(RUNTIME, self.END_SUB, "\r\n" + call + self.END_SUB)
        self.assertFails(f"{RUNTIME}:", "continuations: 25 line continuations; VBA allows at most 24")

    def test_fails_on_a_procedure_whose_active_code_reaches_64_kb(self) -> None:
        self.repo.replace(RUNTIME, self.END_SUB, '\r\n    Debug.Print "' + "x" * 65536 + '"' + self.END_SUB)
        self.assertFails(f"{RUNTIME}:", "procedure-size: ", "bytes of active code; VBA limits the compiled procedure")

    def test_passes_when_the_bytes_of_a_procedure_are_comments(self) -> None:
        self.repo.replace(RUNTIME, self.END_SUB, "".join(f"\r\n    '{'c' * 140}" for _ in range(500)) + self.END_SUB)
        self.assertPasses()

    def test_fails_when_a_long_goes_to_a_byref_longptr(self) -> None:
        planted = ("\r\n    Dim Small As Integer\r\n    UI_FixtureCount Small\r\nEnd Sub\r\n"
                   "Private Sub UI_FixtureCount(ByRef Total As Long)\r\nEnd Sub\r\n")
        self.repo.replace(RUNTIME, self.END_SUB, planted)
        self.assertFails(f"{RUNTIME}:", "byref-type: Small is declared Integer but UI_FixtureCount takes Total "
                         "ByRef As Long")

    def test_fails_on_a_conditional_directive_that_cannot_be_read(self) -> None:
        self.repo.replace(RUNTIME, self.END_SUB, "\r\n#If UnknownHost Then\r\n#End If" + self.END_SUB)
        self.assertFails(f"{RUNTIME}:", "unreadable: the conditional compilation could not be read")

    def test_fails_when_the_fixtures_stop_detecting_a_stray_parenthesis(self) -> None:
        with patch("vba_syntax_fixtures.findings", return_value=([], {})):
            self.assertFails("#203 fixture a closing parenthesis nothing opened is rejected (FindingSummary)")

    def test_fails_when_no_procedure_is_read(self) -> None:
        with patch("vba_syntax.Reader.open_procedure"):
            self.assertFails("no procedure was read")


class TitleBarControlRegression(GateTestCase):
    check = "title-bar control regression"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_when_cleanup_leaves_its_handler_armed(self) -> None:
        text = self.repo.read_bytes(TITLEBAR_TESTS).decode("ascii")
        start = text.index("Sub TST_Case_TitleBarShowRejectsCaptionlessBaseline")
        cleanup = text.index(house_style.labels().safe_exit + ":", start)
        disarm = text.index("On Error GoTo 0", cleanup)
        text = text[:disarm] + "On Error Resume Next" + text[disarm + len("On Error GoTo 0"):]
        self.repo.write(TITLEBAR_TESTS, text.encode("ascii"))
        self.assertFails(f"{TITLEBAR_TESTS}: ", "cleanup re-raise must disable its handler")

    def test_fails_when_a_restore_result_is_discarded(self) -> None:
        text = self.repo.read_bytes(TITLEBAR_TESTS).decode("ascii")
        start = text.index("Sub TST_Case_TitleBarShowRejectsCaptionlessBaseline")
        checked = "        RestoreOK = TST_RestoreTitleBarStyle( _\r\n"
        call = text.index(checked, start)
        text = text[:call] + "        TST_RestoreTitleBarStyle _\r\n" + text[call + len(checked):]
        self.repo.write(TITLEBAR_TESTS, text.encode("ascii"))
        self.assertFails("TST_RestoreTitleBarStyle result discarded; check it and report a failed restoration")

    def test_fails_when_another_suite_discards_a_restore_result(self) -> None:
        # The pack in the certification module calls the helper too, so every
        # test module is checked, not only the one that holds the case.
        text = self.repo.read_bytes(CERTIFICATION_TESTS).decode("ascii")
        start = text.index("Sub TST_RunRegressionPack")
        call = text.index("TST_RestoreTitleBarStyle(", start)
        line = text.rindex("\r\n", 0, call) + 2
        text = text[:line] + "        TST_RestoreTitleBarStyle hWnd, 0, False, Msg\r\n" + text[line:]
        self.repo.write(CERTIFICATION_TESTS, text.encode("ascii"))
        self.assertFails(f"{CERTIFICATION_TESTS}: ", "TST_RestoreTitleBarStyle result discarded")

    def test_fails_when_no_test_module_holds_the_case(self) -> None:
        self.repo.replace(TITLEBAR_TESTS, "Sub TST_Case_TitleBarShowRejectsCaptionlessBaseline(",
                          "Sub TST_Case_TitleBarShowRejectsCaptionlessBaselineRenamed(")
        self.assertFails("expected TST_Case_TitleBarShowRejectsCaptionlessBaseline in exactly one test module, "
                         "found 0: none")


class WinApiErrorCapture(GateTestCase):
    check = "WinAPI error capture"
    TITLEBAR = "src/M_EXCEL_UI_TITLEBAR.bas"
    CAPTURE = "        DllError = Err.LastDllError\r\n"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_when_a_call_runs_between_the_api_and_the_capture(self) -> None:
        text = self.repo.read_bytes(self.TITLEBAR).decode("ascii")
        start = text.index("Private Function UI_TrySetWindowStyle(")
        capture = text.index(self.CAPTURE, start)
        text = (text[:capture] + "        FailMsg = UI_TitleBarBuildRuntimeErrorText\r\n"
                + text[capture:])
        self.repo.write(self.TITLEBAR, text.encode("ascii"))
        self.assertFails("UI_TrySetWindowStyle: Err.LastDllError read after an intervening statement",
                         "SetWindowLongPtr is not immediately followed by its Err.LastDllError capture")

    def test_fails_when_on_error_runs_between_the_api_and_the_capture(self) -> None:
        text = self.repo.read_bytes(TESTS).decode("ascii")
        start = text.index("Public Function TST_TryRefreshWindowFrame(")
        capture = text.index(self.CAPTURE, start)
        text = text[:capture] + "        On Error Resume Next\r\n" + text[capture:]
        self.repo.write(TESTS, text.encode("ascii"))
        self.assertFails("TST_TryRefreshWindowFrame: Err.LastDllError read after an On Error statement")

    def test_fails_when_only_the_legacy_arm_loses_its_clear(self) -> None:
        call = "        ApiResult = GetWindowLong(hWnd, GWL_STYLE)\r\n"
        self.repo.replace(self.TITLEBAR, f"\r\n#Else\r\n{call}#End If\r\n",
                          f"\r\n#Else\r\n        FaultError = 0\r\n{call}#End If\r\n")
        found = self.assertFails("legacy-x86: UI_TryGetWindowStyle: GetWindowLong is not immediately "
                                 "preceded by SetLastError 0")
        self.assertFalse([f for f in found if "vba7-" in f], found)

    def test_fails_when_get_last_error_is_declared_again(self) -> None:
        clear = '        Private Declare Sub TST_SetLastError Lib "kernel32"'
        declare = '        Private Declare Function TST_GetLastError Lib "kernel32" Alias "GetLastError" () As Long'
        self.repo.replace(TESTS, clear, declare + "\r\n" + clear)
        self.assertFails("legacy-x86: declares TST_GetLastError; capture Err.LastDllError instead")

    def test_fails_when_the_fixtures_stop_detecting_a_late_capture(self) -> None:
        with patch("winapi_capture_fixtures.procedure_findings", return_value=iter(())):
            self.assertFails("#27 fixture a helper call between the call and the capture is rejected")

    def test_fails_when_the_demo_declares_get_last_error_again(self) -> None:
        clear = '        Private Declare Sub Demo_SetLastError Lib "kernel32" Alias _'
        declare = '        Private Declare Function Demo_GetLastError Lib "kernel32" Alias "GetLastError" () As Long'
        self.repo.replace(DEMO, clear, declare + "\r\n" + clear)
        self.assertFails("legacy-x86: declares Demo_GetLastError; capture Err.LastDllError instead")

    def test_fails_when_the_demo_reads_its_error_after_another_statement(self) -> None:
        capture = "        LastErr = Err.LastDllError\r\n"
        self.repo.replace(DEMO, capture, "        FailMsg = vbNullString\r\n" + capture)
        self.assertFails("Demo_TryGetFrameCaptionVisible: Err.LastDllError read after an intervening statement",
                         "Demo_GetWindowLongPtr is not immediately followed by its Err.LastDllError capture")

    def test_fails_when_the_demo_drops_out_of_scope(self) -> None:
        with patch("winapi_capture_fixtures.SCOPE", ("src/", "test/")):
            self.assertFails("#27 scope fixture demo/: a capture defect there is not checked")


class DemoCleanupRegression(GateTestCase):
    check = "demo cleanup regression"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_when_ownership_is_never_armed(self) -> None:
        self.repo.replace(BUILDER, "DidUnprotect = True", "DidUnprotect = False")
        self.assertFails("ownership must be armed only after Unprotect returns")

    def test_fails_when_a_fast_mode_restoration_is_dropped(self) -> None:
        restore = "Application.Calculation = DEMO_FastModeValue(DEMO_FM_CALCULATION, True, State.Calculation)"
        self.repo.replace(BUILDER, restore, "Debug.Print 0")
        self.assertFails("fast mode: Calculation restoration missing")

    def test_fails_when_a_fast_mode_write_is_not_marked_first(self) -> None:
        self.repo.replace(BUILDER, "StateOut.Applied = StateOut.Applied Or DEMO_FM_CURSOR\r\n", "")
        self.assertFails("fast mode: Cursor must be marked owned immediately before its write")

    def test_fails_when_activex_shapes_are_refused_before_their_oleobject(self) -> None:
        activex = "                Case msoOLEControlObject\r\n                    Set Shp = Nothing\r\n"
        self.repo.replace(BUILDER, activex, "")
        self.assertFails("check boxes: the shape type must route Forms and ActiveX controls before refusing a shape")

    def test_fails_when_the_template_resets_before_checking_its_layout(self) -> None:
        limits = "        MaxCol = LimitSheet.Columns.Count\r\n"
        reset = "        DEMO_Sheet_Reset WS, RemovePageBreaks:=False\r\n"
        self.repo.replace(BUILDER, reset, "")
        self.repo.replace(BUILDER, limits, limits + reset)
        self.assertFails("template: every layout check must raise before the worksheet is reset")

    def test_fails_when_the_template_removes_page_breaks_again(self) -> None:
        self.repo.replace(BUILDER, "        DEMO_Sheet_Reset WS, RemovePageBreaks:=False\r\n",
                          "        DEMO_Sheet_Reset WS\r\n")
        self.assertFails("page breaks: the template must keep manual breaks and hide shown indicators after its reset")

    def test_fails_when_display_page_breaks_is_written_unconditionally(self) -> None:
        self.repo.replace(BUILDER, "            If Shown Then\r\n", "            If True Then\r\n")
        self.assertFails("page breaks: DisplayPageBreaks must be read first and written, counted, only when True")


class CertificationManifest(GateTestCase):
    """The registry, dispatch and call sites of the mandatory cases are held to the manifest (#42)."""

    check = "certification manifest"
    MANIFEST = "tools/certification-manifest.json"
    POLICY = ".github/excel-evidence-policy.json"
    CASE = "TST_Case_CertInventoryDetectsDrift"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_when_one_registry_entry_is_deleted(self) -> None:
        entry = f'                UnitName = "RegressionPack"\r\n                CaseId = "{self.CASE}"\r\n'
        self.repo.replace(CERTIFICATION_TESTS, entry, "                UnitName = \"RegressionPack\"\r\n"
                          "                CaseId = \"TST_Case_ShowAllBaseline\"\r\n")
        self.assertFails(f"does not register {self.CASE}", "registers TST_Case_ShowAllBaseline")

    def test_fails_when_one_dispatch_branch_is_deleted(self) -> None:
        branch = f'            Case "{self.CASE}"\r\n                {self.CASE}\r\n\r\n'
        self.repo.replace(CERTIFICATION_TESTS, branch, "")
        self.assertFails("[dispatch]", f"{self.CASE} has no dispatch branch")

    def test_fails_when_one_dispatch_branch_is_duplicated(self) -> None:
        branch = f'            Case "{self.CASE}"\r\n                {self.CASE}\r\n\r\n'
        self.repo.replace(CERTIFICATION_TESTS, branch, branch + branch)
        self.assertFails(f"{self.CASE} is dispatched more than once")

    def test_fails_when_a_dispatch_branch_calls_another_case(self) -> None:
        self.repo.replace(CERTIFICATION_TESTS, f'            Case "{self.CASE}"\r\n                {self.CASE}\r\n',
                          f'            Case "{self.CASE}"\r\n                TST_Case_CertRecordFailsClosed\r\n')
        self.assertFails(f"the branch for {self.CASE} calls TST_Case_CertRecordFailsClosed")

    def test_fails_when_a_case_is_no_longer_run_through_the_wrapper(self) -> None:
        call = f'        TST_CertRunCase "{self.CASE}", IncludeTitleBarTests\r\n'
        self.repo.replace(CERTIFICATION_TESTS, call, "")
        self.assertFails(f"{self.CASE} is never run through TST_CertRunCase")

    def test_fails_when_a_case_is_run_twice(self) -> None:
        call = f'        TST_CertRunCase "{self.CASE}", IncludeTitleBarTests\r\n'
        self.repo.replace(CERTIFICATION_TESTS, call, call + call)
        self.assertFails(f"{self.CASE} is run through TST_CertRunCase 2 times")

    def test_fails_when_a_title_bar_case_is_called_directly(self) -> None:
        self.repo.replace(TITLEBAR_TESTS,
                          '        TST_CertRunCase "TST_Case_TitleBarPairRefusalLeavesFrameUntouched", True\r\n',
                          "        TST_Case_TitleBarPairRefusalLeavesFrameUntouched\r\n")
        self.assertFails("TST_Case_TitleBarPairRefusalLeavesFrameUntouched is never run through TST_CertRunCase")

    def test_fails_on_an_unmanifested_mandatory_case(self) -> None:
        self.repo.append(CERTIFICATION_TESTS, "\r\nPrivate Sub TST_Case_CertUnlisted()\r\nEnd Sub\r\n")
        self.repo.replace(CERTIFICATION_TESTS,
                          '            Case Else\r\n                Err.Raise _\r\n'
                          '                    TEST_CERT_ERR_BASE + TST_CERT_ERR_UNKNOWN_CASE, _',
                          '            Case "TST_Case_CertUnlisted"\r\n                TST_Case_CertUnlisted\r\n\r\n'
                          '            Case Else\r\n                Err.Raise _\r\n'
                          '                    TEST_CERT_ERR_BASE + TST_CERT_ERR_UNKNOWN_CASE, _')
        self.repo.replace(CERTIFICATION_TESTS, f'        TST_CertRunCase "{self.CASE}", IncludeTitleBarTests\r\n',
                          f'        TST_CertRunCase "{self.CASE}", IncludeTitleBarTests\r\n'
                          '        TST_CertRunCase "TST_Case_CertUnlisted", IncludeTitleBarTests\r\n')
        self.assertFails("TST_Case_CertUnlisted is dispatched but the manifest does not list it",
                         "TST_CertRunCase runs TST_Case_CertUnlisted, which the manifest does not list")

    def test_fails_on_a_case_nobody_classified(self) -> None:
        self.repo.append(CERTIFICATION_TESTS, "\r\nPrivate Sub TST_Case_CertUnlisted()\r\nEnd Sub\r\n")
        self.assertFails("TST_Case_CertUnlisted is neither a mandatory case nor a listed focused case")

    def test_fails_on_a_public_runner_nobody_classified(self) -> None:
        self.repo.append(CERTIFICATION_TESTS, "\r\nPublic Sub Test_EXCEL_UI_RunNewPack()\r\nEnd Sub\r\n")
        self.assertFails("the public runner Test_EXCEL_UI_RunNewPack is neither a mandatory case")

    def test_fails_when_a_unit_is_run_in_another_order(self) -> None:
        self.repo.replace(CERTIFICATION_TESTS, '                TST_CertRunUnit "SnapshotIdentity"\r\n'
                          '                TST_CertRunUnit "TitleBarSdiIdentity"\r\n',
                          '                TST_CertRunUnit "TitleBarSdiIdentity"\r\n'
                          '                TST_CertRunUnit "SnapshotIdentity"\r\n')
        self.assertFails("[unit]", "runs the units")

    def test_fails_when_a_required_case_is_dropped_from_the_manifest(self) -> None:
        manifest = json.loads(self.repo.read_text(self.MANIFEST))
        for unit in manifest["units"]:
            unit["cases"] = [case for case in unit["cases"] if case != "TST_Case_TitleBarFrameRefreshDebtRetried"]
        self.repo.write(self.MANIFEST, json.dumps(manifest, indent=2) + "\n")
        self.assertFails("TST_Case_TitleBarFrameRefreshDebtRetried is not a mandatory case of any unit")

    def test_fails_when_the_registered_version_differs(self) -> None:
        version = json.loads(self.repo.read_text(self.MANIFEST))["manifest_version"]
        self.repo.replace(TESTS, f"TEST_CERT_MANIFEST_VERSION As Long = {version}",
                          f"TEST_CERT_MANIFEST_VERSION As Long = {version + 1}")
        self.assertFails(f"TEST_CERT_MANIFEST_VERSION is {version + 1}, the manifest's manifest_version is {version}")

    def test_fails_when_the_policy_names_no_manifest(self) -> None:
        policy = json.loads(self.repo.read_text(self.POLICY))
        del policy["case_manifest"]
        self.repo.write(self.POLICY, json.dumps(policy, indent=2) + "\n")
        self.assertFails("does not name case_manifest")

    def test_fails_when_the_manifest_is_not_valid(self) -> None:
        self.repo.write(self.MANIFEST, "{}\n")
        self.assertFails("[manifest] missing schema_version")


class CertificationManifestSelfTest(GateTestCase):
    check = "certification manifest self-test"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_when_the_fixtures_stop_detecting_a_defect(self) -> None:
        with patch("certification_manifest.fixture_findings", return_value=[]):
            self.assertFails("certification manifest fixture a deleted registry entry")

    def test_fails_when_the_consistent_fixture_is_reported(self) -> None:
        with patch("certification_manifest.fixture_findings", return_value=["[registry] x"]):
            self.assertFails("the consistent fixture reports")


FACADE = "src/M_EXCEL_UI.bas"
MANIFEST = "tools/public_api_manifest.txt"


def declare_constant(case: GateTestCase, rel: str, literal: str, baseline: str | None = None) -> None:
    """Add a String constant to a production module and regenerate the manifest.

    The manifest is rendered by the production code from the changed source,
    exactly as ``python3 tools/vba_api.py --write`` does. ``baseline`` is the
    literal the frozen [baseline] section records for that constant; without
    it the section is left as it was.
    """
    case.repo.replace(rel, "Option Explicit\r\n",
                      f'Option Explicit\r\n\r\nPublic Const UI_TestLiteral As String = {literal}\r\n')
    root = str(case.repo.root)
    recorded, version = vba_api.parse_manifest(str(case.repo.path(MANIFEST)))
    sections, findings = vba_api.surface(root)
    if findings:
        raise AssertionError(findings)
    frozen = list(recorded[vba_api.BASELINE_SECTION])
    if baseline is not None:
        module = rel.split("/")[-1][:-4]
        frozen.append(f"{module}\tConst\tUI_TestLiteral As String = {baseline}")
    case.repo.write(MANIFEST, vba_api.render_manifest(sections, version, sorted(frozen)))


class PublicApiManifest(GateTestCase):
    check = "public API manifest"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_passes_when_a_literal_with_spaces_is_recorded(self) -> None:
        declare_constant(self, RUNTIME, '"a  b"')
        self.assertPasses()

    def test_fails_when_a_literal_changes_only_in_its_spaces(self) -> None:
        declare_constant(self, RUNTIME, '"a b"')
        self.repo.replace(RUNTIME, '"a b"', '"a  b"')
        self.assertFails('[project-public] no longer declared', 'UI_TestLiteral As String = "a b"',
                         '[project-public] declared without a manifest entry',
                         'UI_TestLiteral As String = "a  b"')

    def test_fails_on_an_unrecorded_public_member(self) -> None:
        self.repo.replace(RUNTIME, "Option Private Module\r\n",
                          "Option Private Module\r\n\r\n"
                          "Public Function UI_TestOnlyProbe() As Boolean\r\nEnd Function\r\n")
        self.assertFails("[project-public] declared without a manifest entry",
                         "UI_TestOnlyProbe")


class PublicApiSelfTest(GateTestCase):
    check = "public API self-test"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_when_parameters_are_not_modelled(self) -> None:
        with patch.object(vba_api, "canonical_parameter", lambda text: "x"):
            self.assertFails("produced an identical manifest")

    def test_fails_when_literals_are_normalised_like_code(self) -> None:
        with patch.object(vba_api, "outside_literals", lambda text, fn: fn(text)):
            self.assertFails("recorded identically", "should record")


def freeze_current_facade(case: GateTestCase) -> None:
    """Record the [supported] facade of the checkout as its frozen [baseline].

    The tests below need a facade that has not moved since the baseline, which
    the checkout has only between a release and the first change to the
    facade. Rewriting the baseline from the recorded facade gives them that
    state whatever the checkout holds.
    """
    _recorded, version = vba_api.parse_manifest(str(case.repo.path(MANIFEST)))
    sections, findings = vba_api.surface(str(case.repo.root))
    if findings:
        raise AssertionError(findings)
    case.repo.write(MANIFEST, vba_api.render_manifest(sections, version, sections["supported"]))


def set_declaration_row(case: GateTestCase, row: str) -> None:
    """Replace every '| Supported API contract |' row of CHANGELOG.md with ``row``."""
    text = case.repo.read_text("CHANGELOG.md")
    case.repo.write("CHANGELOG.md", check_repo.SEMVER_ROW_RE.sub(lambda _match: row, text))


class SupportedApiDeclaration(GateTestCase):
    check = "supported API declaration"
    UNCHANGED = "| Supported API contract | Unchanged from the `[baseline v1.1.2]` facade |"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_passes_when_an_unchanged_facade_is_declared_unchanged(self) -> None:
        freeze_current_facade(self)
        set_declaration_row(self, self.UNCHANGED)
        self.assertPasses()

    def test_fails_when_an_unchanged_facade_is_declared_changed(self) -> None:
        freeze_current_facade(self)
        set_declaration_row(self, "| Supported API contract | Minor: adds a member |")
        self.assertFails("is identical to [baseline")

    def test_fails_when_a_changed_facade_names_no_release_type(self) -> None:
        declare_constant(self, FACADE, '"a b"')
        set_declaration_row(self, "| Supported API contract | Adds a member |")
        self.assertFails("must name the release type")

    def test_fails_when_a_facade_literal_changes_only_in_its_spaces(self) -> None:
        freeze_current_facade(self)
        set_declaration_row(self, self.UNCHANGED)
        declare_constant(self, FACADE, '"a  b"', baseline='"a b"')
        self.assertFails("[supported] differs from [baseline", "still claims")

    def test_passes_when_a_facade_literal_matches_the_baseline_exactly(self) -> None:
        freeze_current_facade(self)
        set_declaration_row(self, self.UNCHANGED)
        declare_constant(self, FACADE, '"a  b"', baseline='"a  b"')
        self.assertPasses()

    def test_fails_without_a_declaration_row(self) -> None:
        set_declaration_row(self, "")
        self.assertFails("CHANGELOG.md has no '| Supported API contract | ... |' row")


class WorkflowPinPolicy(GateTestCase):
    check = "workflow pin policy"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_on_a_moving_tag(self) -> None:
        text = self.repo.read_text(WORKFLOW)
        pinned = re.search(r"actions/checkout@[0-9a-f]{40} # v[0-9.]+", text)
        assert pinned is not None
        self.repo.replace(WORKFLOW, pinned[0], "actions/checkout@v4")
        self.assertFails("actions/checkout@v4 is not pinned to a commit SHA")

    def test_fails_without_a_tag_trigger(self) -> None:
        self.repo.replace(WORKFLOW, "    tags:\n      - 'v*'\n", "")
        self.assertFails("no push trigger on tags 'v*'")


class WorkflowPolicySelfTest(GateTestCase):
    check = "workflow policy self-test"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_when_any_comment_counts_as_audited(self) -> None:
        with patch.object(check_repo, "AUDIT_COMMENT_RE", re.compile(r".*")):
            self.assertFails("a version series is not an audited version")


class WorkflowControls(GateTestCase):
    check = "workflow controls"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_without_a_timeout(self) -> None:
        self.repo.replace(WORKFLOW, "    timeout-minutes: 15\n", "", count=1)
        self.assertFails("static-checks.yml: job static has no timeout-minutes")

    def test_fails_without_a_concurrency_group(self) -> None:
        text = self.repo.read_text(WORKFLOW)
        block = re.search(r"^concurrency:\n(?:  .*\n)+", text, re.MULTILINE)
        assert block is not None
        self.repo.replace(WORKFLOW, block[0], "")
        self.assertFails("static-checks.yml: no top-level concurrency group")

    def test_fails_on_an_unlisted_write(self) -> None:
        self.repo.replace(WORKFLOW, "    timeout-minutes: 15\n",
                          "    timeout-minutes: 15\n    permissions:\n      contents: write\n", count=1)
        self.assertFails("job static gets contents: write, which WORKFLOW_WRITES")

    def test_release_attestation_writes_stay_in_the_attest_job(self) -> None:
        # The attest job may sign and store attestations; publish may only read them.
        self.repo.replace(".github/workflows/release.yml", "      attestations: read\n",
                          "      attestations: write\n      id-token: write\n")
        self.assertFails("job publish gets attestations: write, which WORKFLOW_WRITES",
                         "job publish gets id-token: write, which WORKFLOW_WRITES")

    def test_fails_on_an_unhashed_pip_install(self) -> None:
        self.repo.replace(WORKFLOW, "--require-hashes ", "")
        self.assertFails("pip install without --require-hashes")


class WorkflowControlsSelfTest(GateTestCase):
    check = "workflow controls self-test"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_when_any_pip_install_counts_as_hashed(self) -> None:
        with patch.object(check_repo, "PIP_INSTALL_RE", re.compile(r"(?!)")):
            self.assertFails("an install without the flag on its line is rejected")


class BranchCoverage(GateTestCase):
    """The branch coverage check: Dependabot and the workflows cover main."""

    check = "branch coverage"
    DEPENDABOT = ".github/dependabot.yml"
    CODEQL = ".github/workflows/codeql.yml"
    LABELS_SYNC = ".github/workflows/labels-sync.yml"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_on_a_target_branch(self) -> None:
        self.repo.replace(self.DEPENDABOT, "    directory: /tools\n",
                          "    directory: /tools\n    target-branch: release/v9.9.9\n")
        self.assertFails("(pip) names a target-branch")

    def test_fails_on_a_second_entry_for_an_ecosystem(self) -> None:
        text = self.repo.read_text(self.DEPENDABOT)
        start = text.index("  - package-ecosystem: pip")
        self.repo.write(self.DEPENDABOT, text.rstrip("\n") + "\n\n" + text[start:])
        self.assertFails("pip has 2 entries; it needs exactly one")

    def test_fails_when_codeql_excludes_main_after_including_it(self) -> None:
        self.repo.replace(self.CODEQL, "      - main\n  push:",
                          "      - main\n      - '!main'\n  push:")
        self.assertFails("on.pull_request.branches has the negative pattern '!main'")

    def test_fails_when_a_file_is_missing(self) -> None:
        self.repo.remove(self.CODEQL)
        self.assertFails(f"{self.CODEQL} is missing")

    def test_fails_when_the_required_check_filters_pull_requests(self) -> None:
        self.repo.replace(WORKFLOW, "  pull_request:\n  push:",
                          "  pull_request:\n    branches:\n      - main\n  push:")
        self.assertFails(f"{WORKFLOW}: on.pull_request filters branches")

    def test_fails_when_a_push_filter_omits_main(self) -> None:
        self.repo.replace(self.LABELS_SYNC, "  push:\n    branches:\n      - main\n",
                          "  push:\n    branches:\n")
        self.assertFails(f"{self.LABELS_SYNC}: on.push.branches does not include 'main'")

    def test_fails_when_the_required_check_push_omits_main(self) -> None:
        self.repo.replace(WORKFLOW, "    branches:\n      - main\n    tags:",
                          "    branches:\n      - 'feature/**'\n    tags:")
        self.assertFails(f"{WORKFLOW}: on.push.branches does not include 'main'")

    def test_fails_when_the_required_check_push_omits_tags(self) -> None:
        self.repo.replace(WORKFLOW, "    tags:\n      - 'v*'\n", "")
        self.assertFails(f"{WORKFLOW}: on.push.tags does not include 'v*'")


class BranchCoverageSelfTest(GateTestCase):
    check = "branch coverage self-test"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_when_the_required_check_push_is_not_read(self) -> None:
        with patch.object(check_repo, "STATIC_CHECKS_PUSH",
                          {"branches": (), "tags": ("v*",)}):
            self.assertFails("a push filter without main is rejected")

    def test_fails_when_any_push_filter_is_accepted(self) -> None:
        with patch.object(check_repo, "push_branch_findings", lambda rel, text: []):
            self.assertFails("a push filter without main is rejected")

    def test_fails_when_a_target_branch_is_accepted(self) -> None:
        with patch.object(check_repo, "dependabot_findings", lambda rel, text: []):
            self.assertFails("a target-branch is rejected: expected 1 finding(s), got 0")

    def test_fails_when_negative_patterns_are_ignored(self) -> None:
        with patch.object(check_repo, "NEGATIVE_PATTERN_PREFIX", "\0"):
            self.assertFails("a negative pattern after main is rejected")

    def test_fails_when_codeql_requires_no_branch(self) -> None:
        with patch.object(check_repo, "CODEQL_BRANCHES", {}):
            self.assertFails("a missing pull-request trigger is rejected")


class WikiBadgeSelfTest(GateTestCase):
    check = "wiki badge self-test"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_when_navigation_pages_need_a_badge(self) -> None:
        with patch.object(wiki_badges, "NAVIGATION_PAGES", ()):
            self.assertFails("a navigation page needs no badge")

    def test_fails_when_a_linked_worktree_has_no_revision(self) -> None:
        def clone_only(path: str) -> str | None:
            if not os.path.isdir(os.path.join(path, ".git")):
                return None
            return wiki_badges._git(path, "rev-parse", "HEAD")

        with patch.object(wiki_badges, "wiki_revision", clone_only):
            self.assertFails("wiki_revision() must read HEAD from a linked worktree")


class ReleaseState(GateTestCase):
    check = "release state"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_on_stale_release_markers(self) -> None:
        self.repo.append("README.md", "\nRelease Candidate\n\n[ ] sign off\n")
        self.repo.append("CHANGELOG.md", "\n_Nothing yet._\n")
        self.assertFails("README.md still contains 'Release Candidate'",
                         "README.md contains an unchecked release checklist",
                         "CHANGELOG.md contains an unfilled placeholder section")

    def test_fails_on_a_malformed_version(self) -> None:
        self.repo.write("VERSION", "v1.1.2\n")
        self.assertFails("VERSION does not hold a release number: 'v1.1.2'")

    def test_fails_when_version_is_not_the_newest_release(self) -> None:
        self.repo.write("VERSION", f"{NEXT}\n")
        self.assertFails(f"VERSION is {NEXT}, but the newest release in CHANGELOG.md is [{CURRENT}]",
                         "src/M_EXCEL_UI.bas:")

    def test_fails_when_a_module_names_another_release(self) -> None:
        self.repo.replace("src/M_EXCEL_UI_RUNTIME.bas", f"' VERSION\r\n'   {CURRENT}\r\n",
                          f"' VERSION\r\n'   {OTHER}\r\n")
        self.assertFails("src/M_EXCEL_UI_RUNTIME.bas:",
                         f"VERSION is {OTHER}, but the root VERSION is {CURRENT}")

    def test_fails_when_a_module_has_no_version_field(self) -> None:
        self.repo.replace("demo/M_DEMO_CLEANUP_TESTS.bas", f"' VERSION\r\n'   {CURRENT}\r\n'\r\n", "")
        self.assertFails("demo/M_DEMO_CLEANUP_TESTS.bas: has no module VERSION field; "
                         f"it must name {CURRENT}")

    def test_fails_when_a_module_has_two_version_fields(self) -> None:
        field = f"' VERSION\r\n'   {CURRENT}\r\n'\r\n"
        self.repo.replace("test/M_EXCEL_UI_TEST_HARNESS.bas", field, field + field)
        self.assertFails("test/M_EXCEL_UI_TEST_HARNESS.bas: has 2 VERSION fields")

    def test_fails_when_unreleased_is_not_the_first_version_section(self) -> None:
        self.repo.replace("CHANGELOG.md", "## [Unreleased]\n", "## [Unreleased] - 2026-11-01\n")
        self.assertFails("the first version section must be '## [Unreleased]'",
                         "malformed release heading '## [Unreleased] - 2026-11-01'")

    def test_fails_on_a_release_link_to_another_repository(self) -> None:
        self.repo.replace("CHANGELOG.md", "[1.0.1]: https://github.com/danielep71/VBA-EXCEL_UI/",
                          "[1.0.1]: https://github.com/example/VBA-EXCEL_UI/")
        self.assertFails("link reference [1.0.1] points outside this repository")


class ReleaseStateSelfTest(GateTestCase):
    check = "release state self-test"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_when_any_version_is_accepted(self) -> None:
        with patch.object(check_repo, "VERSION_RE", re.compile(r".*")):
            self.assertFails("a leading v is rejected")


class ReviewFindingCrosswalk(GateTestCase):
    check = "review finding crosswalk"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_on_an_unmapped_identifier(self) -> None:
        self.repo.append("docs/RIBBON_SDI_BEHAVIOR.md", "\nSee ICR-UI-112-P9-99.\n")
        self.assertFails("ICR-UI-112-P9-99 is cited in docs/RIBBON_SDI_BEHAVIOR.md but has no row")

    def test_fails_on_a_duplicate_row(self) -> None:
        row = next(line for line in self.repo.read_text("CHANGELOG.md").splitlines()
                   if line.startswith("| `ICR-UI-P1-01` |"))
        self.repo.replace("CHANGELOG.md", row + "\n", row + "\n" + row + "\n")
        self.assertFails("CHANGELOG.md crosswalk: ICR-UI-P1-01 has more than one row")

    def test_fails_when_a_renumbered_identifier_points_nowhere(self) -> None:
        self.repo.replace("CHANGELOG.md", "| `ICR-UI-112-P3-04` | v1.1.2", "| `ICR-UI-112-P3-44` | v1.1.2")
        self.assertFails("ICR-UI-111-P3-07 points at ICR-UI-112-P3-04, which has no row")

    def row(self, ident: str) -> str:
        return next(line for line in self.repo.read_text("CHANGELOG.md").splitlines()
                    if line.startswith(f"| `{ident}` |"))

    def test_fails_when_a_renumbered_row_names_another_issue(self) -> None:
        row = self.row("ICR-UI-111-P3-07")
        self.repo.replace("CHANGELOG.md", row, row.replace("/issues/38) |", "/issues/37) |")
                          .replace("[#38]", "[#37]"))
        self.assertFails("ICR-UI-111-P3-07 names #37 but its current identifier "
                         "ICR-UI-112-P3-04 names #38")

    def test_fails_when_a_renumbered_row_disagrees_on_the_state(self) -> None:
        row = self.row("ICR-UI-111-P2-04")
        disposition = row.rstrip().rstrip("|").rsplit("|", 1)[1].strip()
        state = "Open" if disposition.startswith("Open") else "Closed"
        other = "Closed" if state == "Open" else "Open"
        self.repo.replace("CHANGELOG.md", row, row.replace(f"| {disposition} |", f"| {other} |"))
        self.assertFails(f"ICR-UI-111-P2-04 is {other} but its current identifier "
                         f"ICR-UI-112-P2-05 is {state}")

    def test_fails_on_a_chained_renumbering(self) -> None:
        row = self.row("ICR-UI-112-P2-05")
        self.repo.replace("CHANGELOG.md", row, row.replace("| — |", "| `ICR-UI-112-P3-01` |"))
        self.assertFails("ICR-UI-111-P2-04 points at ICR-UI-112-P2-05, which points on at "
                         "ICR-UI-112-P3-01")

    def test_fails_on_a_disposition_without_a_state(self) -> None:
        row = self.row("ICR-UI-112-P3-11")
        disposition = row.rstrip().rstrip("|").rsplit("|", 1)[1].strip()
        self.repo.replace("CHANGELOG.md", row, row.replace(f"| {disposition} |", "| Fixed |"))
        self.assertFails("the disposition of ICR-UI-112-P3-11 does not start with Open, "
                         "Reopened, Closed or Not planned")

    def test_fails_when_the_review_disagrees_with_the_identifier(self) -> None:
        row = self.row("ICR-UI-112-P3-11")
        self.repo.replace("CHANGELOG.md", row, row.replace("| v1.1.2 |", "| v1.1.1 |"))
        self.assertFails("ICR-UI-112-P3-11 names review v1.1.1; its identifier belongs to v1.1.2")

    def test_fails_without_the_crosswalk_section(self) -> None:
        self.repo.replace("CHANGELOG.md", "### 🔎 Review finding crosswalk", "### Review findings")
        self.assertFails("CHANGELOG.md has no '### 🔎 Review finding crosswalk' section")


class RepositoryHygiene(GateTestCase):
    check = "repository hygiene"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_on_a_tracked_workbook(self) -> None:
        self.repo.write("release.xlsm", b"PK\x03\x04")
        self.assertFails("release.xlsm: macro-enabled Excel workbook must not be tracked")

    def test_fails_on_a_tracked_private_key(self) -> None:
        self.repo.write("test/fixtures/server.pem", "-----BEGIN PRIVATE KEY-----\n")
        self.assertFails("test/fixtures/server.pem: private key or certificate (PEM) must not be tracked")

    def test_fails_on_a_tracked_env_file_or_ssh_key(self) -> None:
        self.repo.write(".env", "TOKEN=x\n")
        self.repo.write("tools/id_ed25519", "key\n")
        self.assertFails(".env: environment file with secrets must not be tracked",
                         "tools/id_ed25519: SSH private key must not be tracked")

    def test_fails_when_a_blocked_pattern_leaves_gitignore(self) -> None:
        self.repo.replace(".gitignore", "*.xlsm\n", "")
        self.assertFails(".gitignore is missing required blocked pattern '*.xlsm'")

    def test_fails_on_a_tracked_file_the_gitignore_hides(self) -> None:
        self.repo.write("notes.tmp", "scratch\n")
        self.assertFails("notes.tmp: tracked file is hidden by the current .gitignore")

    # Binary content (#82). A ZIP local-file header carries NUL bytes, as does
    # every Office Open XML workbook, which is a ZIP container.
    ZIP = b"PK\x03\x04\x14\x00\x06\x00\x08\x00\x00\x00!\x00[Content_Types].xml"
    ALLOWLIST = "tools/binary_allowlist.txt"

    def test_fails_on_a_tracked_archive(self) -> None:
        self.repo.write("tools/bundle.zip", self.ZIP)
        self.assertFails("tools/bundle.zip: binary file outside images/ "
                         "(Git treats it as binary (text attribute unset))")

    def test_fails_on_a_workbook_renamed_with_a_text_extension(self) -> None:
        self.repo.write("docs/notes.txt", self.ZIP)
        self.assertFails("docs/notes.txt: binary file outside images/ (its content contains a NUL byte)")

    def test_fails_on_a_nul_byte_in_a_module(self) -> None:
        self.repo.replace(RUNTIME, "Option Explicit", "Option\0Explicit")
        self.assertFails(f"{RUNTIME}: binary file outside images/ (its content contains a NUL byte)")

    def test_fails_on_an_image_outside_images(self) -> None:
        self.repo.write("docs/diagram.png", self.repo.read_bytes("images/excel_ui_banner.png"))
        self.assertFails("docs/diagram.png: binary file outside images/")

    def test_passes_with_a_new_image_under_images(self) -> None:
        self.repo.write("images/diagram.png", self.repo.read_bytes("images/excel_ui_banner.png"))
        self.assertPasses()

    def test_passes_with_an_allowlisted_binary_while_its_digest_matches(self) -> None:
        self.repo.write("tools/bundle.zip", self.ZIP)
        self.repo.append(self.ALLOWLIST, f"{hashlib.sha256(self.ZIP).hexdigest()}  tools/bundle.zip\n")
        self.assertPasses()

    def test_fails_when_an_allowlisted_binary_changes(self) -> None:
        self.repo.write("tools/bundle.zip", self.ZIP + b"\0changed")
        self.repo.append(self.ALLOWLIST, f"{hashlib.sha256(self.ZIP).hexdigest()}  tools/bundle.zip\n")
        self.assertFails("tools/bundle.zip: allowlisted binary has changed")

    def test_fails_on_an_allowlist_entry_for_an_untracked_path(self) -> None:
        self.repo.append(self.ALLOWLIST, f"{'0' * 64}  tools/gone.zip\n")
        self.assertFails(f"{self.ALLOWLIST}: tools/gone.zip is listed but not tracked")

    def test_fails_on_a_malformed_allowlist_entry(self) -> None:
        self.repo.append(self.ALLOWLIST, "tools/bundle.zip\n")
        self.assertFails(f"{self.ALLOWLIST}:", "expected '<sha256>  <path>'")


class MarkdownLinks(GateTestCase):
    check = "markdown links"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_on_a_missing_target(self) -> None:
        self.repo.append("docs/RIBBON_SDI_BEHAVIOR.md", "\n[gone](missing-file.md)\n")
        self.assertFails("docs/RIBBON_SDI_BEHAVIOR.md: missing link target missing-file.md")

    def test_fails_on_a_broken_anchor(self) -> None:
        self.repo.append("docs/RIBBON_SDI_BEHAVIOR.md", "\n[gone](#no-such-heading)\n")
        self.assertFails("docs/RIBBON_SDI_BEHAVIOR.md: broken internal anchor #no-such-heading")


class MarkdownEscapes(GateTestCase):
    check = "markdown escapes"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_on_escaped_punctuation_in_prose(self) -> None:
        self.repo.append("docs/RIBBON_SDI_BEHAVIOR.md", "\nThe M\\_EXCEL\\_UI module.\n")
        self.assertFails("docs/RIBBON_SDI_BEHAVIOR.md:", "escaped Markdown outside code: \\_, \\_")


class MarkdownEscapeSelfTest(GateTestCase):
    check = "markdown escape self-test"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_when_no_escape_is_recognised(self) -> None:
        with patch.object(check_repo, "ESCAPE_RE", NEVER):
            self.assertFails("an escaped underscore is reported")


class DocumentedCommands(GateTestCase):
    check = "documented commands"
    DOC = "docs/RIBBON_SDI_BEHAVIOR.md"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_on_a_missing_script(self) -> None:
        self.repo.append(self.DOC, "\n```text\npython3 tools/no_such_tool.py --check\n```\n")
        self.assertFails(f"{self.DOC}:", "tools/no_such_tool.py: no such tool is tracked")

    def test_fails_on_an_unknown_option(self) -> None:
        self.repo.append(self.DOC, "\nRun `python3 tools/render_docs.py --verify` first.\n")
        self.assertFails("tools/render_docs.py accepts no option --verify")

    def test_fails_on_an_option_the_tool_no_longer_accepts(self) -> None:
        self.repo.replace("tools/check_issues.py", '"--check-config"', '"--check-forms"')
        self.assertFails("CONTRIBUTING.md:", "tools/check_issues.py accepts no option --check-config")

    def test_fails_on_an_unknown_powershell_parameter(self) -> None:
        self.repo.append(self.DOC, "\n```powershell\n"
                                   ".\\tools\\Sync-EXCEL_UI-VBA.ps1 -workbookpath x -Configuration Demo\n```\n")
        found = self.assertFails("tools\\Sync-EXCEL_UI-VBA.ps1 declares no parameter -Configuration")
        self.assertFalse([f for f in found if "-workbookpath" in f], found)

    def test_fails_on_a_parameter_the_script_no_longer_declares(self) -> None:
        self.repo.replace("tools/Sync-EXCEL_UI-VBA.ps1", "[switch]$NewWorkbook", "[switch]$CreateWorkbook")
        self.assertFails("docs/WORKBOOK_SYNC.md:", "declares no parameter -NewWorkbook")

    def test_fails_on_a_parameter_given_through_a_cmd_launcher(self) -> None:
        self.repo.append(self.DOC, "\nRun `tools\\Certify-EXCEL_UI.cmd -AllowDirty -Bundle x`.\n")
        self.assertFails("tools/Certify-EXCEL_UI.ps1 declares no parameter -Bundle")

    def test_passes_on_a_changelog_entry_that_names_an_old_option(self) -> None:
        self.repo.append("CHANGELOG.md", "\n`python3 tools/render_docs.py --verify`\n")
        self.assertPasses()


class DocumentedCommandsSelfTest(GateTestCase):
    check = "documented commands self-test"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_when_no_tool_path_is_recognised(self) -> None:
        with patch.object(check_repo, "TOOL_PATH_RE", NEVER):
            self.assertFails("a missing script is reported", "an inline-code invocation is read")

    def test_fails_when_powershell_parameters_are_not_read(self) -> None:
        with patch.object(check_repo, "powershell_parameters", lambda source: set()):
            self.assertFails("a valid PowerShell invocation passes")


class LabelCatalogue(GateTestCase):
    check = "label catalogue"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_when_a_documented_colour_differs(self) -> None:
        self.repo.replace("docs/ISSUE_LABELS.md", "| `ribbon` | `#D4C5F9` |", "| `ribbon` | `#D4C5FA` |")
        self.assertFails("docs/ISSUE_LABELS.md catalogue table: missing or different: ribbon")

    def test_fails_when_the_documented_count_differs(self) -> None:
        self.repo.replace("docs/ISSUE_LABELS.md", "defines 27 issue labels", "defines 26 issue labels")
        self.assertFails("docs/ISSUE_LABELS.md does not state 27 labels")


class PrivateReviewDenylist(GateTestCase):
    check = "private review denylist"
    REVIEW = "docs/INDEPENDENT_CODE_REVIEW_V9.9.9.md"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_on_a_tracked_review(self) -> None:
        self.repo.write(self.REVIEW, "# Review\n")
        self.assertFails(f"{self.REVIEW} is tracked, but")

    def test_fails_on_a_review_present_in_the_working_tree(self) -> None:
        self.repo.write(self.REVIEW, "# Review\n", track=False)
        self.assertFails(f"{self.REVIEW} is present in the working tree")


class PrivateReviewDenylistSelfTest(GateTestCase):
    check = "private review denylist self-test"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_when_nothing_is_denied(self) -> None:
        with patch.object(check_repo, "PRIVATE_PATTERNS", []):
            self.assertFails("should have been denied")


class HouseStyleFormatter(GateTestCase):
    check = "house-style formatter"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_on_formatting_drift(self) -> None:
        self.repo.append(RUNTIME, "\r\n\r\n")
        self.assertFails(f"{RUNTIME}: not in house-style normal form")

    def test_holds_the_tree_to_the_form_the_switch_names(self) -> None:
        other = not house_style.HOUSE_STYLE_ACTIVE
        with patch.object(house_style, "HOUSE_STYLE_ACTIVE", other):
            self.assertFails(f"{RUNTIME}: not in house-style normal form")


class HouseStyleRules(GateTestCase):
    check = "house-style rules"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_when_a_rule_stops_detecting_its_defect(self) -> None:
        with patch.object(vba_house_rules, "COMPARE_CALL_RE", NEVER):
            self.assertFails("InStr with two arguments")

    def planted(self) -> list[str]:
        """The findings that name the planted module."""
        return [f for f in self.findings() if PLANT_PATH in f]

    def test_fails_on_a_finding(self) -> None:
        self.repo.write(PLANT_PATH, planted_module())
        self.assertFails(f"{PLANT_PATH}:", "header lacks NOTES")

    def test_passes_on_a_module_that_breaks_no_rule(self) -> None:
        self.repo.write(PLANT_PATH, planted_module(procedure_notes=True, module_notes=True))
        self.assertEqual(self.planted(), [])

    def test_fails_on_every_finding_of_a_module(self) -> None:
        text = planted_module(module_notes=True)
        text = text.replace("' UPDATED\r\n'   2026-11-02\r\n'---", "' UPDATED\r\n'   2026-11-02 - Added.\r\n'---", 1)
        self.repo.write(PLANT_PATH, text)
        found = self.assertFails("Probe_Describe: ", "header lacks NOTES", "UPDATED is not a single")
        self.assertEqual(len([f for f in found if PLANT_PATH in f]), 2, found)

    def plant_with_constant(self, replacement: str) -> None:
        text = planted_module(procedure_notes=True, module_notes=True)
        qualified = house_rules_fixtures.QUALIFIED_CONST.replace("M_PROBE", PLANT)
        self.assertIn(qualified, text)
        self.repo.write(PLANT_PATH, text.replace(qualified, replacement, 1))

    def test_passes_on_a_bare_proc_name_under_its_comment(self) -> None:
        self.plant_with_constant(house_rules_fixtures.DELIBERATE + house_rules_fixtures.BARE_CONST)
        self.assertEqual(self.planted(), [])

    def test_fails_on_a_bare_proc_name_without_its_comment(self) -> None:
        self.plant_with_constant(house_rules_fixtures.BARE_CONST)
        self.assertFails("Probe_Describe: PROC_NAME is the bare name")

    def test_fails_on_the_deliberate_comment_above_another_literal(self) -> None:
        self.plant_with_constant(house_rules_fixtures.DELIBERATE
                                 + house_rules_fixtures.QUALIFIED_CONST.replace("M_PROBE", PLANT))
        self.assertFails("Probe_Describe: the deliberate-value comment stands above")

    def test_does_not_read_the_modules_while_the_style_is_off(self) -> None:
        self.repo.write(PLANT_PATH, planted_module())
        with patch.object(house_style, "HOUSE_STYLE_ACTIVE", False):
            self.assertEqual(self.findings(), [])

    def test_applies_to_an_added_module_only_when_the_style_is_on(self) -> None:
        extra = 'Attribute VB_Name = "M_EXCEL_UI_EXTRA"\r\nOption Explicit\r\n\r\nPrivate Sub P()\r\nEnd Sub\r\n'
        self.repo.write("src/M_EXCEL_UI_EXTRA.bas", extra)
        with patch.object(house_style, "HOUSE_STYLE_ACTIVE", False):
            self.assertEqual(self.findings(), [])
        with patch.object(house_style, "HOUSE_STYLE_ACTIVE", True):
            self.assertFails("src/M_EXCEL_UI_EXTRA.bas:", "no documentation header")


class FormatterSelfTest(GateTestCase):
    check = "formatter self-test"

    def test_passes_on_the_current_tree(self) -> None:
        self.assertPasses()

    def test_fails_when_jumps_are_not_renamed(self) -> None:
        with patch.object(reformat, "rename_label_text", lambda text: text):
            self.assertFails("a real jump is still renamed")


if __name__ == "__main__":
    unittest.main()
