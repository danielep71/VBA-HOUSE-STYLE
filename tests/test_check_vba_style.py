"""Tests for skills/vba-house-style/scripts/check_vba_style.py (stdlib only).

Run from the repository root:
    python -m unittest discover -s tests
"""
from __future__ import annotations

import contextlib
import importlib.util
import io
import os
import random
import re
import tempfile
import unittest
from unittest import mock
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SKILL = ROOT / "skills" / "vba-house-style"
spec = importlib.util.spec_from_file_location(
    "check_vba_style", SKILL / "scripts" / "check_vba_style.py")
cvs = importlib.util.module_from_spec(spec)
spec.loader.exec_module(cvs)

BANNER = "'" + "-" * 79
FIELD_TEXT = {f: "None" for f in cvs.FIELDS}
FIELD_TEXT["UPDATED"] = "2026-01-15"
FIELD_TEXT["RETURNS"] = "Nothing"
FIELD_TEXT["AUTHOR"] = "Jane Doe"
MODULE_TEXT = {"INPUTS": "None at module level"}


def header(fields: list[str], title: str | None = None,
           text: dict[str, str] | None = None) -> list[str]:
    """A header block with the given labels, each followed by its text. In a
    procedure header (any title but "' MODULE:" / "' CLASS:") UPDATED stands
    for the two closing lines "' Author: ..." and "' Updated: ..."."""
    values = {**FIELD_TEXT, **(text or {})}
    component = bool(title) and title.startswith(("' MODULE:", "' CLASS:"))
    out = ["'", BANNER]
    if title:
        out += [title, BANNER]
    for n, field in enumerate(fields):
        if n:
            out.append("'")
        if field == "UPDATED" and not component:
            out += [f"' Author: {values['AUTHOR']}", f"' Updated: {values['UPDATED']}"]
        else:
            out += [f"' {field}", f"'   {values.get(field, 'Text')}"]
    return out + [BANNER]


def module(name: str, body: list[str], component: list[str] | None = None) -> str:
    comp = component if component is not None else header(
        cvs.FIELDS, f"' MODULE: {name}", MODULE_TEXT)
    lines = [f'Attribute VB_Name = "{name}"', "", "Option Explicit", ""] + comp + [""] + body
    return "\r\n".join(lines) + "\r\n"


DECLARE = ("DECLARE", [
    '    Const PROC_NAME             As String = "M_Test.M_Test_Run"', "",
    "    Dim Count                   As Long         'Counter"])
INIT = ("INITIALIZE", ["    'Enable controlled error handling",
                       "        On Error GoTo ErrorHandler"])
TASK = ("DO WORK", ["    'Count once", "        Debug.Print 1"])
EXIT = ("EXIT PROCEDURE", ["    'Exit before the error handler", "        Exit Sub"])
HANDLER = ("ERROR HANDLER", ["ErrorHandler:", "    'Raise a descriptive error",
                             "        Err.Raise Err.Number, PROC_NAME, Err.Description"])


def procedure(signature: str, fields: list[str], code_lines: int = 1) -> list[str]:
    title = "'" + " " * 36 + "DO WORK"
    code = ["        Debug.Print 1"] * code_lines
    return [signature, ""] + header(fields, title) + [""] + code + ["", "End Sub"]


class CheckerTest(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def run_check(self, text: str, name: str = "M_Test", suffix: str = ".bas",
                  raw: bytes | None = None) -> list[str]:
        path = self.dir / f"{name}{suffix}"
        path.write_bytes(raw if raw is not None else text.encode("latin-1"))
        return [f"{level} {msg}" for level, _, _, msg in cvs.check(path, 120)]

    def assertFinding(self, findings: list[str], fragment: str) -> None:
        self.assertTrue(any(fragment in f for f in findings),
                        f"{fragment!r} not in {findings}")

    def assertNoFinding(self, findings: list[str], fragment: str) -> None:
        self.assertFalse(any(fragment in f for f in findings),
                         f"{fragment!r} unexpectedly in {findings}")

    # The worked example is the reference: it must stay clean.
    def test_example_is_clean(self) -> None:
        path = SKILL / "references" / "M_Example.bas"
        self.assertEqual(cvs.check(path, 120), [])

    def test_clean_module(self) -> None:
        body = procedure("Public Sub M_Test_Run()", cvs.FIELDS)
        self.assertEqual(self.run_check(module("M_Test", body)), [])

    # Mechanical errors.
    def test_lf_line_endings(self) -> None:
        text = module("M_Test", []).replace("\r\n", "\n")
        self.assertFinding(self.run_check(text), "ERROR line endings are not all CRLF")

    def test_missing_final_crlf(self) -> None:
        text = module("M_Test", ["    'Last line"])[:-2]
        self.assertFinding(self.run_check(text), "ERROR file does not end with CRLF")

    def test_vb_name_mismatch(self) -> None:
        self.assertFinding(self.run_check(module("M_Other", [])), "ERROR VB_Name")

    def test_missing_option_explicit(self) -> None:
        text = module("M_Test", []).replace("Option Explicit", "")
        self.assertFinding(self.run_check(text), "ERROR missing Option Explicit")

    def test_tab_and_trailing_whitespace(self) -> None:
        findings = self.run_check(module("M_Test", ["\tDim A As Long  "]))
        self.assertFinding(findings, "ERROR tab character")
        self.assertFinding(findings, "ERROR trailing whitespace")

    def test_banner_of_80_characters_passes(self) -> None:
        self.assertEqual(len(BANNER), 80)
        findings = self.run_check(module("M_Test", [BANNER, "' PRIVATE STATE", BANNER]))
        self.assertNoFinding(findings, "BannerWidth")
        self.assertNoFinding(findings, "banner is")

    def test_banners_of_79_and_81_characters_are_reported(self) -> None:
        for width in (79, 81):
            for char in "-=":
                with self.subTest(width=width, char=char):
                    findings = self.run_check(module("M_Test", ["'" + char * (width - 1)]))
                    self.assertFinding(findings, f"ERROR banner is {width} chars, expected 80")

    def test_short_banner(self) -> None:
        findings = self.run_check(module("M_Test", ["'" + "-" * 70]))
        self.assertFinding(findings, "ERROR banner is 71 chars, expected 80")

    # Headers.
    def test_missing_component_header(self) -> None:
        findings = self.run_check(module("M_Test", [], component=["' M_Test"]))
        self.assertFinding(findings, "no ' MODULE: / ' CLASS: component header")

    def test_component_header_missing_field(self) -> None:
        comp = header([f for f in cvs.FIELDS if f != "NOTES"], "' MODULE: M_Test")
        findings = self.run_check(module("M_Test", [], component=comp))
        self.assertFinding(findings, "component header missing NOTES")

    def test_public_needs_all_nine(self) -> None:
        body = procedure("Public Sub M_Test_Run()", ["PURPOSE", "UPDATED"], code_lines=6)
        self.assertFinding(self.run_check(module("M_Test", body)), "M_Test_Run: header missing")

    def test_small_public_may_use_reduced_header(self) -> None:
        reduced = ["PURPOSE", "INPUTS", "RETURNS", "ERROR POLICY", "UPDATED"]
        for scope in ("Public ", "Friend "):
            body = procedure(f"{scope}Sub M_Test_Run()", reduced, code_lines=5)
            self.assertEqual(self.run_check(module("M_Test", body)), [], scope)

    def test_reduced_header_applies_without_scope_keyword(self) -> None:
        reduced = ["PURPOSE", "INPUTS", "RETURNS", "ERROR POLICY", "UPDATED"]
        body = procedure("Sub M_Test_Run()", reduced, code_lines=5)
        findings = self.run_check(module("M_Test", body))
        self.assertNoFinding(findings, "header missing")

    def test_public_event_procedure_needs_all_nine(self) -> None:
        reduced = ["PURPOSE", "INPUTS", "RETURNS", "ERROR POLICY", "UPDATED"]
        body = procedure("Public Sub Workbook_Open()", reduced, code_lines=1)
        findings = self.run_check(module("ThisWorkbook", body), "ThisWorkbook", ".cls")
        self.assertFinding(findings, "header missing WHY THIS EXISTS")

    def test_event_names_with_underscores_in_the_source_need_all_nine(self) -> None:
        reduced = ["PURPOSE", "INPUTS", "RETURNS", "ERROR POLICY", "UPDATED"]
        for name, suffix in (("cmd_Save_Click", ".frm"), ("mLabel_Click", ".cls")):
            body = procedure(f"Public Sub {name}()", reduced, code_lines=1)
            findings = self.run_check(module("C_Test", body), "C_Test", suffix)
            self.assertFinding(findings, "header missing WHY THIS EXISTS")

    def test_public_class_method_in_pascal_case_may_be_reduced(self) -> None:
        reduced = ["PURPOSE", "INPUTS", "RETURNS", "ERROR POLICY", "UPDATED"]
        body = procedure("Public Sub Run()", reduced, code_lines=1)
        findings = self.run_check(module("C_Test", body), "C_Test", ".cls")
        self.assertNoFinding(findings, "header missing")

    def test_reduced_header_may_add_other_fields(self) -> None:
        fields = ["PURPOSE", "INPUTS", "RETURNS", "BEHAVIOR", "ERROR POLICY", "UPDATED"]
        body = procedure("Public Sub M_Test_Run()", fields, code_lines=5)
        self.assertEqual(self.run_check(module("M_Test", body)), [])

    def test_public_over_five_lines_needs_all_nine(self) -> None:
        reduced = ["PURPOSE", "INPUTS", "RETURNS", "ERROR POLICY", "UPDATED"]
        body = procedure("Public Sub M_Test_Run()", reduced, code_lines=6)
        self.assertFinding(self.run_check(module("M_Test", body)),
                           "header missing WHY THIS EXISTS")

    def test_small_public_needs_contract_fields(self) -> None:
        for missing in ("INPUTS", "RETURNS", "ERROR POLICY"):
            fields = [f for f in ["PURPOSE", "INPUTS", "RETURNS", "ERROR POLICY", "UPDATED"]
                      if f != missing]
            body = procedure("Public Sub M_Test_Run()", fields, code_lines=5)
            self.assertFinding(self.run_check(module("M_Test", body)),
                               f"header missing {missing}")

    def test_small_public_with_all_nine_still_passes(self) -> None:
        body = procedure("Public Sub M_Test_Run()", cvs.FIELDS, code_lines=5)
        self.assertEqual(self.run_check(module("M_Test", body)), [])

    # Author and Updated lines (procedure headers).
    def author_check(self, tail: list[str], suffix: str = ".bas") -> list[str]:
        """A Public Sub whose header ends with the given lines instead of the
        Author and Updated lines."""
        proc = procedure("Public Sub M_Test_Run()", cvs.FIELDS[:-1], code_lines=6)
        at = max(n for n, line in enumerate(proc) if line == BANNER)  # closing banner
        return self.run_check(module("M_Test", proc[:at] + ["'"] + tail + proc[at:]))

    def test_author_and_updated_lines_pass_in_every_header(self) -> None:
        for fields, code, sig in ((cvs.FIELDS, 6, "Public"),
                                  (["PURPOSE", "UPDATED"], 15, "Private"),
                                  (["PURPOSE", "INPUTS", "RETURNS", "ERROR POLICY", "UPDATED"],
                                   5, "Public")):
            with self.subTest(fields=fields):
                body = procedure(f"{sig} Sub M_Test_Run()", fields, code_lines=code)
                self.assertEqual(self.run_check(module("M_Test", body)), [])

    def test_old_updated_label_in_a_procedure_is_reported(self) -> None:
        findings = self.author_check(["' UPDATED", "'   2026-01-15"])
        self.assertFinding(findings, "old UPDATED label: end the header with")
        self.assertNoFinding(findings, "header missing")

    def test_missing_author_line_is_reported(self) -> None:
        findings = self.author_check(["' Updated: 2026-01-15"])
        self.assertFinding(findings, "header missing Author line")

    def test_empty_author_is_reported(self) -> None:
        for line in ("' Author:", "' Author: "):
            with self.subTest(line=line):
                findings = self.author_check([line.rstrip(), "' Updated: 2026-01-15"])
                self.assertFinding(findings, "Author line is empty")

    def test_misspelled_lines_are_reported(self) -> None:
        cases = ((["'Author: Jane Doe", "' Updated: 2026-01-15"], "write the Author line"),
                 (["' AUTHOR: Jane Doe", "' Updated: 2026-01-15"], "write the Author line"),
                 (["' Author: Jane Doe", "' updated:  2026-01-15"], "write the Updated line"))
        for tail, fragment in cases:
            with self.subTest(tail=tail):
                self.assertFinding(self.author_check(tail), fragment)

    def test_author_field_label_is_reported(self) -> None:
        for tail in (["' AUTHOR", "' Updated: 2026-01-15"],
                     ["' AUTHOR", "'   Jane Doe", "'", "' Updated: 2026-01-15"]):
            with self.subTest(tail=tail):
                findings = self.author_check(tail)
                self.assertFinding(findings, "AUTHOR label: write the Author line")
                self.assertNoFinding(findings, "header missing")

    def test_updated_must_follow_author(self) -> None:
        apart = self.author_check(["' Author: Jane Doe", "'", "' Updated: 2026-01-15"])
        self.assertFinding(apart, "the Updated line must come right after the Author line")
        swapped = self.author_check(["' Updated: 2026-01-15", "' Author: Jane Doe"])
        self.assertFinding(swapped, "the Updated line must come right after the Author line")
        self.assertFinding(swapped, "header fields out of order")

    def test_bad_updated_date_is_reported(self) -> None:
        findings = self.author_check(["' Author: Jane Doe", "' Updated: 2026-02-30"])
        self.assertFinding(findings, "Updated 2026-02-30 is not a YYYY-MM-DD date")

    def test_extra_section_after_author_is_reported(self) -> None:
        findings = self.author_check(["' Author: Jane Doe", "' Updated: 2026-01-15", "'",
                                      "' PUBLIC SURFACE", "'   Text"])
        self.assertFinding(findings, "extra section PUBLIC SURFACE must come before the Author line")

    def test_extra_section_before_author_passes(self) -> None:
        findings = self.author_check(["' PUBLIC SURFACE", "'   Text", "'",
                                      "' Author: Jane Doe", "' Updated: 2026-01-15"])
        self.assertEqual(findings, [])

    def test_component_header_keeps_the_updated_field(self) -> None:
        comp = header(cvs.FIELDS, "' MODULE: M_Test", MODULE_TEXT)
        self.assertIn("' UPDATED", comp)
        self.assertEqual(self.run_check(module("M_Test", [], component=comp)), [])

    def test_small_private_may_be_compact(self) -> None:
        body = procedure("Private Sub M_Test_Run()", ["PURPOSE", "UPDATED"], code_lines=15)
        self.assertEqual(self.run_check(module("M_Test", body)), [])

    def test_compact_still_needs_purpose_and_updated(self) -> None:
        body = procedure("Private Sub M_Test_Run()", ["PURPOSE"])
        self.assertFinding(self.run_check(module("M_Test", body)), "header missing Author line, Updated line")

    def test_large_private_needs_all_nine(self) -> None:
        body = procedure("Private Sub M_Test_Run()", ["PURPOSE", "UPDATED"], code_lines=16)
        self.assertFinding(self.run_check(module("M_Test", body)), "header missing WHY THIS EXISTS")

    def test_fields_out_of_order(self) -> None:
        fields = list(cvs.FIELDS)
        fields[0], fields[1] = fields[1], fields[0]
        body = procedure("Public Sub M_Test_Run()", fields)
        self.assertFinding(self.run_check(module("M_Test", body)), "header fields out of order")

    def test_extra_section_before_updated(self) -> None:
        fields = cvs.FIELDS[:-1] + ["PUBLIC SURFACE", "UPDATED"]
        comp = header(fields, "' MODULE: M_Test", MODULE_TEXT)
        self.assertEqual(self.run_check(module("M_Test", [], component=comp)), [])

    def test_extra_section_too_early(self) -> None:
        fields = ["PUBLIC SURFACE"] + cvs.FIELDS
        comp = header(fields, "' MODULE: M_Test")
        findings = self.run_check(module("M_Test", [], component=comp))
        self.assertFinding(findings, "extra section PUBLIC SURFACE must follow NOTES")

    def test_blank_lines_between_procedures(self) -> None:
        first = procedure("Public Sub M_Test_A()", cvs.FIELDS)
        second = procedure("Public Sub M_Test_B()", cvs.FIELDS)
        findings = self.run_check(module("M_Test", first + ["", ""] + second))
        self.assertFinding(findings, "M_Test_B: 2 blank lines after previous End, expected 1")

    # Line length.
    def test_long_code_line_warns(self) -> None:
        line = "        Total = " + " + ".join(["ValueNumber"] * 12)
        self.assertFinding(self.run_check(module("M_Test", [line])), "WARN line is")

    def test_long_string_literal_is_exempt(self) -> None:
        line = '        Message = "' + "x" * 150 + '"'
        self.assertNoFinding(self.run_check(module("M_Test", [line])), "line is")

    def test_long_declaration_comment_is_exempt(self) -> None:
        line = "    Private mIsBusy" + " " * 20 + "As Boolean" + " " * 20 + "'" + "y" * 100
        self.assertNoFinding(self.run_check(module("M_Test", [line])), "line is")

    # Statement-level conventions.
    def statements(self, *code: str, signature: str = "Public Sub M_Test_A()") -> list[str]:
        proc = procedure(signature, cvs.FIELDS)
        body = ["        " + c for c in code]
        return self.run_check(module("M_Test", proc[:-2] + body + proc[-2:]))

    def test_next_without_counter_warns(self) -> None:
        self.assertFinding(self.statements("Next"), "Next without the counter name")

    def test_next_with_counter_and_resume_next_are_silent(self) -> None:
        findings = self.statements("Next Index", "On Error Resume Next", "Resume Next")
        self.assertNoFinding(findings, "Next without")

    def test_colon_separator_warns(self) -> None:
        self.assertFinding(self.statements("A = 1: B = 2"), "statement separator")

    def test_colon_in_label_string_comment_and_named_argument_is_silent(self) -> None:
        findings = self.statements(
            'Message = "a: b"', "Call Work(Name:=1)", "X = 1 'note: text", "Done:")
        self.assertNoFinding(findings, "statement separator")

    def test_instr_without_compare_warns(self) -> None:
        self.assertFinding(self.statements("N = VBA.InStr(Text, Part)"),
                           "InStr without an explicit compare mode")
        self.assertFinding(self.statements("N = InStr(1, Text, Part)"),
                           "InStr without an explicit compare mode")

    def test_instr_with_variable_or_expression_start_warns(self) -> None:
        for call in ("N = InStr(StartAt, Text, Part)", "N = VBA.InStr(1 + Offset, Text, Part)",
                     "N = InStr(Len(Text) \\ 2, Text, Part)"):
            self.assertFinding(self.statements(call), "InStr without an explicit compare mode")

    def test_instr_with_named_arguments_and_no_compare_warns(self) -> None:
        for call in ("N = VBA.InStr(Start:=1, String1:=A, String2:=B)",
                     "N = InStr(String1:=A, String2:=B)",
                     "N = InStr(1, String1:=A, String2:=B)"):
            self.assertFinding(self.statements(call), "InStr without an explicit compare mode")
        self.assertFinding(self.statements("N = StrComp(String1:=A, String2:=B)"),
                           "StrComp without an explicit compare mode")

    def test_strcomp_without_compare_warns(self) -> None:
        self.assertFinding(self.statements("N = VBA.StrComp(A, B)"),
                           "StrComp without an explicit compare mode")

    def test_instr_and_strcomp_with_compare_are_silent(self) -> None:
        findings = self.statements(
            "N = VBA.InStr(Text, Part, vbTextCompare)",
            "N = VBA.InStr(1, Text, Part, vbBinaryCompare)",
            "N = VBA.StrComp(A, B, Mode)", "N = VBA.InStr(1, Text, Part, CompareMode)",
            "N = Left$(Text, VBA.InStr(1, Text, Part, vbBinaryCompare))",
            "N = Item.InStr(Text)")
        self.assertNoFinding(findings, "explicit compare mode")

    def test_instr_three_arguments_are_start_and_two_strings(self) -> None:
        # VBA requires start when compare is given, so three positional
        # arguments never carry a compare mode, whatever the third is named.
        findings = self.statements("N = VBA.InStr(Text, Part, Mode)")
        self.assertFinding(findings, "InStr without an explicit compare mode")

    def test_instr_with_variable_start_and_compare_is_silent(self) -> None:
        findings = self.statements("N = InStr(StartAt, Text, Part, vbTextCompare)",
                                   "N = InStr(1 + Offset, Text, Part, Mode)")
        self.assertNoFinding(findings, "explicit compare mode")

    def test_compare_in_input_names_does_not_count(self) -> None:
        findings = self.statements("N = VBA.StrComp(TextToCompare, Expected)",
                                   "N = VBA.InStr(1, CompareText, Needle)")
        self.assertEqual(sum("explicit compare mode" in f for f in findings), 2, findings)

    def test_named_compare_argument_is_silent(self) -> None:
        findings = self.statements("N = VBA.StrComp(A, B, Compare:=vbTextCompare)",
                                   "N = VBA.InStr(Start:=1, String1:=A, String2:=B, "
                                   "Compare:=vbBinaryCompare)")
        self.assertNoFinding(findings, "explicit compare mode")

    def test_date_literal_is_not_a_separator(self) -> None:
        findings = self.statements("Deadline = #11/21/2026 12:30:00#",
                                   "Deadline = #12:30:00 PM#", "Deadline = #1/2/2026#")
        self.assertNoFinding(findings, "statement separator")

    def test_file_number_markers_are_not_a_date_literal(self) -> None:
        findings = self.statements("Print #1, Value: Print #2, OtherValue")
        self.assertFinding(findings, "statement separator")
        findings = self.statements("Print #1, VBA.StrComp(A, B): Print #2, C")
        self.assertFinding(findings, "StrComp without an explicit compare mode")

    def test_month_name_date_literal_is_not_a_separator(self) -> None:
        findings = self.statements("Deadline = #January 5, 2026 9:30 AM#",
                                   "Deadline = #2026-01-05 09:30:00#")
        self.assertNoFinding(findings, "statement separator")

    def test_attribute_records_are_not_statements(self) -> None:
        text = ('Attribute VB_Name = "M_Test"\r\nAttribute VB_Description = ""\r\n'
                'Attribute VB_ProcData.VB_Invoke_Func = " \\n14"\r\nOption Explicit\r\n')
        findings = self.run_check(text)
        self.assertNoFinding(findings, "vbNullString")
        self.assertNoFinding(findings, "statement separator")

    def test_rem_comment_is_not_code(self) -> None:
        findings = self.statements("Rem Example: VBA.StrComp(A, B)", "Rem Next",
                                   "Remainder = 1")
        self.assertNoFinding(findings, "statement separator")
        self.assertNoFinding(findings, "explicit compare mode")
        self.assertNoFinding(findings, "Next without")

    def test_statement_before_rem_is_still_checked(self) -> None:
        findings = self.statements("A = 1: Rem note")
        self.assertFinding(findings, "statement separator")

    def test_empty_string_comparison_warns(self) -> None:
        self.assertFinding(self.statements('If Name = "" Then'), "vbNullString")
        self.assertFinding(self.statements('If Name <> "" Then'), "vbNullString")

    def test_empty_string_in_const_and_literal_text_is_silent(self) -> None:
        findings = self.statements('Const EMPTY_TEXT As String = ""', 'Message = "a = """""',
                                   "If Name = vbNullString Then")
        self.assertNoFinding(findings, "vbNullString")

    def test_conditional_constant_with_empty_string_is_silent(self) -> None:
        findings = self.statements('#Const EMPTY_TEXT = ""', '#Const Flag = ""')
        self.assertNoFinding(findings, "vbNullString")

    def test_parameter_without_byval_or_byref_warns(self) -> None:
        findings = self.statements(signature="Public Sub M_Test_A(Name As String)")
        self.assertFinding(findings, "parameter Name has no ByVal or ByRef")

    def test_parameter_without_as_warns(self) -> None:
        findings = self.statements(signature="Public Sub M_Test_A(ByVal Name)")
        self.assertFinding(findings, "parameter Name has no As type")

    def test_function_without_as_warns(self) -> None:
        findings = self.run_check(module("M_Test", procedure(
            "Public Function M_Test_F(ByVal Name As String)", cvs.FIELDS)))
        self.assertFinding(findings, "no As return type")

    def test_complete_signatures_are_silent(self) -> None:
        findings = self.statements(signature=(
            "Public Sub M_Test_A(ByVal Name As String, ByRef Items() As Long, _\r\n"
            "    Optional ByVal Mode As Long = 0, ParamArray Rest() As Variant)"))
        self.assertNoFinding(findings, "parameter")
        self.assertNoFinding(findings, "return type")

    def test_empty_parameter_list_is_silent(self) -> None:
        self.assertNoFinding(self.statements(), "parameter")

    def test_statement_findings_do_not_change_errors(self) -> None:
        findings = self.statements("Next", "A = 1: B = 2")
        self.assertFalse(any(f.startswith("ERROR") for f in findings), findings)

    # Body sections.
    def sections(self, *parts: tuple[str, list[str]],
                 signature: str = "Public Sub M_Test_Run()",
                 title: str = "'" + " " * 36 + "DO WORK", blank: bool = True) -> list[str]:
        proc = [signature, ""] + header(cvs.FIELDS, title) + ([""] if blank else [])
        for name, code in parts:
            proc += [BANNER, f"' {name}", BANNER] + code + [""]
        end = "End Function" if " Function " in signature else "End Sub"
        return self.run_check(module("M_Test", proc + [end]))

    def test_full_body_layout_is_silent(self) -> None:
        self.assertEqual(self.sections(DECLARE, INIT, TASK, EXIT, HANDLER), [])

    def test_declare_without_error_handler_is_silent(self) -> None:
        self.assertEqual(self.sections(DECLARE, TASK), [])

    def test_task_sections_only_are_silent(self) -> None:
        self.assertEqual(self.sections(TASK, ("RETURN VALUE", ["        Debug.Print 2"])), [])

    def test_one_line_getter_is_exempt(self) -> None:
        findings = self.run_check(module("M_Test", procedure(
            "Public Function M_Test_Get() As Long", cvs.FIELDS)[:-1] + ["End Function"]))
        self.assertEqual(findings, [])

    def test_compact_private_is_exempt(self) -> None:
        proc = procedure("Private Sub M_Test_Run()", ["PURPOSE", "UPDATED"])
        code = ["    Dim Count As Long", "    On Error GoTo Fail", "        Count = 1",
                "        Exit Sub", "Fail:", "        Count = 0"]
        self.assertEqual(self.run_check(module("M_Test", proc[:-3] + code + proc[-2:])), [])

    def test_left_aligned_procedure_title_is_not_a_section(self) -> None:
        findings = self.sections(DECLARE, TASK, title="' DO WORK")
        self.assertNoFinding(findings, "out of order")
        self.assertNoFinding(findings, "DECLARE does not")

    def test_section_directly_after_the_header_is_found(self) -> None:
        findings = self.sections(("DO WORK", ["    Dim Count As Long", "        Count = 1"]),
                                 blank=False)
        self.assertFinding(findings, "no DECLARE section")
        findings = self.sections(DECLARE, TASK, blank=False)
        # The missing blank line itself is reported since #30; nothing else is.
        self.assertEqual([f for f in findings if "blank line" not in f], [])
        self.assertFinding(findings, "0 blank lines before section banner DECLARE, expected 1")

    def test_local_variables_without_declare_warn(self) -> None:
        findings = self.sections(("DO WORK", ["    Dim Count As Long", "        Count = 1"]))
        self.assertFinding(findings, "M_Test_Run: no DECLARE section")

    def test_error_handler_without_declare_warns(self) -> None:
        findings = self.sections(INIT, TASK, EXIT, HANDLER)
        self.assertFinding(findings, "no DECLARE section for local variables or error handler")

    def test_declare_must_start_with_proc_name(self) -> None:
        declare = ("DECLARE", DECLARE[1][2:] + ["", DECLARE[1][0]])
        findings = self.sections(declare, TASK)
        self.assertFinding(findings, "DECLARE does not start with Const PROC_NAME As String")

    def test_proc_name_must_match_component_and_procedure(self) -> None:
        declare = ("DECLARE", [DECLARE[1][0].replace("M_Test_Run", "M_Test_Old")])
        findings = self.sections(declare, TASK)
        self.assertFinding(findings, 'PROC_NAME is "M_Test.M_Test_Old", expected "M_Test.M_Test_Run"')

    def test_proc_name_on_a_continuation_line_is_read(self) -> None:
        split = ["    Const PROC_NAME As String = _", '        "M_Test.M_Test_Old"']
        findings = self.sections(("DECLARE", split), TASK)
        self.assertFinding(findings, 'PROC_NAME is "M_Test.M_Test_Old"')
        split[1] = '        "M_Test.M_Test_Run"'
        self.assertEqual(self.sections(("DECLARE", split), TASK), [])

    def test_on_error_outside_initialize_warns(self) -> None:
        task = ("DO WORK", INIT[1] + TASK[1])
        findings = self.sections(DECLARE, task, EXIT, HANDLER)
        self.assertFinding(findings, "On Error GoTo ErrorHandler is not in INITIALIZE")

    def test_later_on_error_goto_outside_initialize_is_silent(self) -> None:
        task = ("DO WORK", ["        On Error Resume Next", "        Count = 1",
                            "        On Error GoTo ErrorHandler"])
        self.assertEqual(self.sections(DECLARE, INIT, task, EXIT, HANDLER), [])

    def test_indented_error_label_warns(self) -> None:
        handler = ("ERROR HANDLER", ["    ErrorHandler:"] + HANDLER[1][1:])
        findings = self.sections(DECLARE, INIT, TASK, EXIT, handler)
        self.assertFinding(findings, "label ErrorHandler: is not at column 0")

    def test_section_out_of_order_warns(self) -> None:
        findings = self.sections(DECLARE, TASK, INIT, EXIT, HANDLER)
        self.assertFinding(findings, "section INITIALIZE is out of order (after DO WORK)")

    def test_error_handler_not_last_warns(self) -> None:
        findings = self.sections(DECLARE, INIT, TASK, HANDLER, EXIT)
        self.assertFinding(findings, "section EXIT PROCEDURE is out of order (after ERROR HANDLER)")

    def test_missing_clean_exit_warns(self) -> None:
        findings = self.sections(DECLARE, INIT, TASK, HANDLER)
        self.assertFinding(findings, "no Exit Sub in EXIT PROCEDURE before ErrorHandler:")

    def test_clean_exit_names_the_procedure_kind(self) -> None:
        declare = ("DECLARE", [DECLARE[1][0].replace("M_Test_Run", "M_Test_Get")])
        findings = self.sections(declare, INIT, TASK, HANDLER,
                                 signature="Public Function M_Test_Get() As Long")
        self.assertFinding(findings, "no Exit Function in EXIT PROCEDURE")

    def test_exit_outside_exit_procedure_warns(self) -> None:
        task = ("DO WORK", TASK[1] + ["        Exit Sub"])
        findings = self.sections(DECLARE, INIT, task, HANDLER)
        self.assertFinding(findings, "no Exit Sub in EXIT PROCEDURE")

    # Error handler: capture Err first, raise with PROC_NAME (#44).
    def handler(self, *code: str, declare: tuple[str, list[str]] = DECLARE) -> list[str]:
        return self.sections(declare, INIT, TASK, EXIT,
                             ("ERROR HANDLER", ["ErrorHandler:"] + list(code)))

    def test_handler_following_the_pattern_is_silent(self) -> None:
        findings = self.handler(
            "    'Capture the error number", "        ErrorNumber = Err.Number",
            "    'Capture the error description", "        ErrorDescription = Err.Description",
            "    'Suppress cleanup errors", "        On Error Resume Next",
            "    'Close the workbook", "        Wb.Close SaveChanges:=False",
            "    'Restore normal error handling", "        On Error GoTo 0",
            "    'Raise a descriptive error",
            '        Err.Raise ErrorNumber, PROC_NAME, "Run failed: " & ErrorDescription')
        self.assertEqual(findings, [])

    def test_call_before_the_capture_warns(self) -> None:
        findings = self.handler(
            "    'Close the workbook", "        CloseWorkbook Wb",
            "    'Capture the error number", "        ErrorNumber = Err.Number")
        self.assertFinding(findings, "first statement after ErrorHandler: does not read Err")

    def test_cleanup_between_captures_warns(self) -> None:
        findings = self.handler(
            "    'Capture the error number", "        ErrorNumber = Err.Number",
            "    'Suppress cleanup errors", "        On Error Resume Next",
            "    'Capture the error description", "        ErrorDescription = Err.Description")
        self.assertFinding(findings, "statement before the last Err capture")

    def test_capture_in_a_nested_block_warns(self) -> None:
        findings = self.handler(
            "    'Capture the error of an open workbook",
            "        If Not Wb Is Nothing Then",
            "            ErrorNumber = Err.Number",
            "        End If")
        self.assertFinding(findings, "first statement after ErrorHandler: does not read Err")

    def test_read_inside_a_block_after_cleanup_warns(self) -> None:
        findings = self.handler(
            "    'Capture the error number", "        ErrorNumber = Err.Number",
            "    'Suppress cleanup errors", "        On Error Resume Next",
            "    'Log an open workbook", "        If Not Wb Is Nothing Then",
            "            Debug.Print Err.Description", "        End If")
        self.assertFinding(findings, "statement before the last Err capture")

    def test_select_case_on_err_counts_as_capture(self) -> None:
        findings = self.handler(
            "    'Handle the error by number", "        Select Case Err.Number",
            "            Case 9", "                Resume Next",
            "            Case Else",
            "                Err.Raise Err.Number, PROC_NAME, Err.Description",
            "        End Select")
        self.assertNoFinding(findings, "Err")

    def test_label_with_a_statement_on_the_same_line(self) -> None:
        findings = self.handler("    'Close the workbook", "        CloseWorkbook Wb")
        self.assertFinding(findings, "does not read Err")
        findings = self.sections(DECLARE, INIT, TASK, EXIT, (
            "ERROR HANDLER", ["ErrorHandler: ErrorNumber = Err.Number",
                              "    'Raise it again", "        Err.Raise ErrorNumber, PROC_NAME"]))
        self.assertNoFinding(findings, "Err")

    def test_raise_with_proc_name_is_silent(self) -> None:
        self.assertNoFinding(self.handler(*HANDLER[1][1:]), "Err.Raise")

    def test_raise_with_a_literal_source_warns(self) -> None:
        findings = self.handler("    'Raise a descriptive error",
                                '        Err.Raise Err.Number, "M_Test.Run", "Run failed"')
        self.assertFinding(findings, "Err.Raise source is a string literal, expected PROC_NAME")

    def test_raise_with_another_constant_warns(self) -> None:
        findings = self.handler("    'Raise a descriptive error",
                                '        Err.Raise Err.Number, MODULE_NAME, "Run failed"')
        self.assertFinding(findings, "Err.Raise source is MODULE_NAME, expected PROC_NAME")

    def test_raise_without_a_source_warns(self) -> None:
        for call in ("Err.Raise Err.Number", 'Err.Raise Err.Number, , "Run failed"',
                     'Err.Raise Number:=Err.Number, Description:="Run failed"'):
            with self.subTest(call=call):
                findings = self.handler("    'Raise it again", "        " + call)
                self.assertFinding(findings, "Err.Raise has no source, expected PROC_NAME")

    def test_raise_named_and_parenthesized_sources(self) -> None:
        for call in ("Err.Raise Number:=Err.Number, Source:=PROC_NAME",
                     "Call Err.Raise(Err.Number, PROC_NAME)",
                     "VBA.Err.Raise (Err.Number), PROC_NAME",
                     'Err.Raise Err.Number, PROC_NAME, Description:="Run failed"',
                     'Call Err.Raise(Err.Number, PROC_NAME, Description:="Run failed")'):
            with self.subTest(call=call):
                self.assertNoFinding(self.handler("    'Raise it again", "        " + call),
                                     "Err.Raise")
        findings = self.handler("    'Raise it again", "        Call Err.Raise(Err.Number, SRC)")
        self.assertFinding(findings, "Err.Raise source is SRC")
        findings = self.handler("    'Raise it again",
                                '        Err.Raise Err.Number, SRC, Description:="Run failed"')
        self.assertFinding(findings, "Err.Raise source is SRC")

    def test_conditional_branches_are_read_one_at_a_time(self) -> None:
        capture = ["    'Capture the error number", "        ErrorNumber = Err.Number"]
        cleanup = ["    'Suppress cleanup errors", "        On Error Resume Next"]
        findings = self.handler("#If VBA7 Then", *capture, *cleanup, "#Else",
                                *capture, *cleanup, "#End If")
        self.assertNoFinding(findings, "Err")
        findings = self.handler("#If VBA7 Then", *capture, *cleanup,
                                "#ElseIf Win64 Then", *capture, "#Else", *capture,
                                "#End If", "    'Raise a descriptive error",
                                "        Err.Raise ErrorNumber, PROC_NAME, \"Run failed\"")
        self.assertNoFinding(findings, "Err")

    def test_conditional_branch_out_of_pattern_warns(self) -> None:
        capture = ["    'Capture the error number", "        ErrorNumber = Err.Number"]
        cleanup = ["    'Suppress cleanup errors", "        On Error Resume Next"]
        findings = self.handler("#If VBA7 Then", *cleanup, *capture, "#Else",
                                *capture, *cleanup, "#End If")
        # Only the #If branch breaks the rule: one finding, on its first line.
        self.assertEqual([f for f in findings if "does not read Err" in f],
                         [f for f in findings if "first statement after ErrorHandler" in f])
        self.assertEqual(len([f for f in findings if "does not read Err" in f]), 1)
        # An #If without #Else can be skipped: cleanup then a later capture.
        findings = self.handler(*capture, "#If VBA7 Then", *cleanup, "#End If",
                                "    'Capture the error description",
                                "        ErrorDescription = Err.Description")
        self.assertFinding(findings, "statement before the last Err capture")

    def test_two_conditional_regions_are_silent(self) -> None:
        capture = ["    'Capture the error number", "        ErrorNumber = Err.Number"]
        cleanup = ["    'Suppress cleanup errors", "        On Error Resume Next"]
        # Complementary conditions: every compiled handler captures first.
        findings = self.handler("#If VBA7 Then", *capture, "#End If",
                                "#If Not VBA7 Then", *capture, "#End If", *cleanup)
        self.assertNoFinding(findings, "does not read Err")
        # Two regions are not read at all, even when one way breaks the rule.
        findings = self.handler("#If VBA7 Then", *cleanup, "#End If",
                                "#If Win64 Then", *capture, "#End If", *capture)
        self.assertNoFinding(findings, "does not read Err")

    def test_unbalanced_conditional_handler_is_silent(self) -> None:
        capture = ["    'Capture the error number", "        ErrorNumber = Err.Number"]
        cleanup = ["    'Suppress cleanup errors", "        On Error Resume Next"]
        for code in ((*cleanup, *capture, "#Else", *capture),
                     ("#If VBA7 Then", *cleanup, *capture)):
            with self.subTest(code=code[0]):
                self.assertNoFinding(self.handler(*code), "Err capture")

    def test_continued_raise_reads_the_source(self) -> None:
        findings = self.handler("    'Raise a descriptive error",
                                "        Err.Raise Err.Number, _",
                                '            "M_Test.Run", "Run failed"')
        self.assertFinding(findings, "Err.Raise source is a string literal")
        findings = self.handler("    'Raise a descriptive error",
                                "        Err.Raise Err.Number, _",
                                '            PROC_NAME, "Run failed"')
        self.assertNoFinding(findings, "Err.Raise")

    def test_raise_outside_the_handler_is_checked(self) -> None:
        task = ("DO WORK", ["    'Reject a blank name", "        If Count = 0 Then",
                            '            Err.Raise vbObjectError + 1, "M_Test", "Blank"',
                            "        End If"])
        findings = self.sections(DECLARE, INIT, task, EXIT, HANDLER)
        self.assertFinding(findings, "Err.Raise source is a string literal")

    def test_raise_without_proc_name_is_silent(self) -> None:
        declare = ("DECLARE", ["    Dim Count                   As Long         'Counter"])
        findings = self.handler("    'Raise a descriptive error",
                                '        Err.Raise Err.Number, "M_Test.Run", "Run failed"',
                                declare=declare)
        self.assertNoFinding(findings, "Err.Raise")

    def test_handler_rules_can_be_suppressed(self) -> None:
        path = self.dir / "M_Test.bas"
        code = ["    'Close the workbook", "        CloseWorkbook Wb",
                "    'Raise a descriptive error",
                '        Err.Raise Err.Number, "M_Test.Run", "Run failed"']
        proc = ["Public Sub M_Test_Run()", ""] \
            + header(cvs.FIELDS, "'" + " " * 36 + "DO WORK") + [""]
        for name, lines in (DECLARE, INIT, TASK, EXIT,
                            ("ERROR HANDLER", ["ErrorHandler:"] + code)):
            proc += [BANNER, f"' {name}", BANNER] + lines + [""]
        path.write_bytes(module("M_Test", proc + ["End Sub"]).encode("latin-1"))
        rules = {f[2] for f in cvs.check(path, 120)}
        self.assertEqual(rules, {"ErrorCapture", "RaiseSource"})
        with contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(cvs.main([str(path)]), 0)      # WARN only
        self.assertEqual(cvs.check(path, 120, frozenset({"ErrorCapture", "RaiseSource"})), [])
        directive = path.read_bytes().replace(
            b"CloseWorkbook Wb", b"CloseWorkbook Wb ' style-ignore: ErrorCapture").replace(
            b'"Run failed"\r\n', b'"Run failed" \' style-ignore: RaiseSource\r\n')
        path.write_bytes(directive)
        self.assertEqual(cvs.check(path, 120), [])

    def test_body_findings_do_not_change_errors(self) -> None:
        findings = self.sections(TASK, INIT, HANDLER)
        self.assertTrue(findings)
        self.assertFalse(any(f.startswith("ERROR") for f in findings), findings)

    # The VBA. qualifier is optional: neither form is reported (#20).
    def test_qualified_and_plain_library_calls_are_both_silent(self) -> None:
        for name in ("Len", "LenB", "Trim$", "UCase$", "LCase", "Left$", "Right$", "Mid$",
                     "InStr", "CStr", "CLng", "CDate"):
            with self.subTest(name=name):
                findings = self.statements(f"Result = {name}(Text)",
                                           f"Result = VBA.{name}(Text)")
                self.assertNoFinding(findings, "VBA.")
                self.assertNoFinding(findings, "instead of")

    def test_library_calls_do_not_change_errors(self) -> None:
        findings = self.statements("Result = Len(Text)", "Result = VBA.Len(Text)")
        self.assertFalse(any(f.startswith("ERROR") for f in findings), findings)

    # Select Case and local names.
    def test_select_case_without_case_else_warns(self) -> None:
        findings = self.statements("Select Case Count", "    Case 1", "        Debug.Print 1",
                                   "End Select")
        self.assertFinding(findings, "WARN Select Case without Case Else")

    def test_select_case_with_case_else_is_silent(self) -> None:
        findings = self.statements("Select Case Count", "    Case 1: Debug.Print 1",
                                   "    Case Else", "        Debug.Print 2", "End Select")
        self.assertNoFinding(findings, "Case Else")

    def test_nested_select_case_is_matched_to_its_own_end(self) -> None:
        inner_missing = ["Select Case Count", "    Case 1",
                         "        Select Case Total", "            Case 2",
                         "        End Select", "    Case Else", "End Select"]
        findings = self.statements(*inner_missing)
        self.assertEqual(sum("Case Else" in f for f in findings), 1, findings)
        outer_missing = ["Select Case Count", "    Case 1",
                         "        Select Case Total", "            Case Else",
                         "        End Select", "End Select"]
        findings = self.statements(*outer_missing)
        self.assertEqual(sum("Case Else" in f for f in findings), 1, findings)
        both = ["Select Case Count", "    Case 1", "        Select Case Total",
                "            Case Else", "        End Select", "    Case Else", "End Select"]
        self.assertNoFinding(self.statements(*both), "Case Else")

    def test_hungarian_local_warns(self) -> None:
        for name in ("strName", "lngCount", "intIndex", "objShape", "blnDone",
                     "dblRate", "varValue", "rngData", "wsData", "wbBook"):
            with self.subTest(name=name):
                findings = self.statements(f"Dim {name} As Variant")
                self.assertFinding(findings, f"WARN local variable {name} has a Hungarian prefix")

    def test_local_that_is_not_pascal_case_warns(self) -> None:
        findings = self.statements("Dim Total As Long, shapeIndex As Long",
                                   "Static Shape_Count As Long")
        self.assertFinding(findings, "local variable shapeIndex is not PascalCase")
        self.assertFinding(findings, "local variable Shape_Count is not PascalCase")
        self.assertNoFinding(findings, "local variable Total")

    def test_words_constants_module_members_and_parameters_are_silent(self) -> None:
        findings = self.statements("Dim Strength As Long", "Dim Intent As String",
                                   "Dim Variance As Double, Items() As String",
                                   "Const MAX_ITEMS As Long = 10",
                                   signature="Private Sub mLabel_Click(ByVal strButton As Long)")
        self.assertNoFinding(findings, "local variable")
        decl = ["Private mName As String", "Public gCount As Long",
                "Private Const MAX_COUNT As Long = 5", "Dim mTotal As Long", ""]
        proc = procedure("Public Sub M_Test_A()", cvs.FIELDS)
        self.assertNoFinding(self.run_check(module("M_Test", decl + proc)), "local variable")

    def test_select_and_naming_findings_do_not_change_errors(self) -> None:
        findings = self.statements("Dim strName As String", "Select Case strName", "End Select")
        self.assertTrue(findings)
        self.assertFalse(any(f.startswith("ERROR") for f in findings), findings)

    # Visibility, constant names and declaration alignment.
    def declarations(self, *decl: str) -> list[str]:
        """Check a module whose declarations section holds the given lines."""
        proc = procedure("Public Sub M_Test_A()", cvs.FIELDS)
        return self.run_check(module("M_Test", list(decl) + [""] + proc))

    def test_signature_without_visibility_warns(self) -> None:
        for signature, name in (("Sub M_Test_A()", "M_Test_A"),
                                ("Function M_Test_A() As Long", "M_Test_A"),
                                ("Property Get Value() As Long", "Value"),
                                ("Static Sub M_Test_A()", "M_Test_A")):
            with self.subTest(signature=signature):
                findings = self.statements(signature=signature)
                self.assertFinding(findings, f"WARN {name}: no Public, Private or Friend")

    def test_signature_with_visibility_is_silent(self) -> None:
        for signature in ("Public Sub M_Test_A()", "Private Sub Class_Initialize()",
                          "Friend Property Get Value() As Long",
                          "Public Static Function M_Test_A() As Long",
                          "private sub M_Test_A()"):
            with self.subTest(signature=signature):
                self.assertNoFinding(self.statements(signature=signature), "no Public")

    def test_visibility_follows_a_continued_signature(self) -> None:
        proc = procedure("Sub M_Test_A(ByVal A As Long, _\r\n    ByVal B As Long)",
                         cvs.FIELDS)
        findings = self.run_check(module("M_Test", proc))
        self.assertFinding(findings, "M_Test_A: no Public, Private or Friend")

    def test_constant_not_upper_snake_case_warns(self) -> None:
        findings = self.declarations(
            "    Private Const MaxItems  As Long = 5",
            "    Public Const maxCount   As Long = 5",
            "    Const Win_Style         As Long = 1",
            "    Global Const A_B, Mixed_Case = 3")
        for name in ("MaxItems", "maxCount", "Win_Style", "Mixed_Case"):
            self.assertFinding(findings, f"WARN constant {name} is not UPPER_SNAKE_CASE")
        self.assertNoFinding(findings, "constant A_B")

    def test_upper_snake_case_and_local_constants_are_silent(self) -> None:
        findings = self.declarations(
            "    Private Const EX_ERR_NO_OWNER As Long = 1001",
            "    Public Const GWL_STYLE        As Long = -16",
            "    Private Const LIMIT2          As Long = 2",
            "    Private Const SMALL&          = 1",
            "    #Const DEBUGGING = 1")
        self.assertNoFinding(findings, "UPPER_SNAKE_CASE")
        findings = self.statements("Const LocalLimit As Long = 1")
        self.assertNoFinding(findings, "UPPER_SNAKE_CASE")
        self.assertEqual(self.sections(DECLARE, TASK), [])

    def test_misaligned_as_warns_once_per_group(self) -> None:
        findings = self.declarations(
            "    Private mFirst      As String",
            "    Private mSecond  As String",
            "    Private mThird         As String")
        self.assertFinding(findings, "WARN As is not aligned with its group (column 22, expected 25)")
        self.assertEqual(sum("As is not aligned" in f for f in findings), 1, findings)

    def test_misaligned_trailing_comment_warns(self) -> None:
        findings = self.declarations(
            "    Private mFirst      As String       'First",
            "    Private mSecond     As String     'Second")
        self.assertFinding(findings, "WARN trailing comment is not aligned with its group "
                                     "(column 39, expected 41)")
        self.assertNoFinding(findings, "As is not aligned")

    def test_const_without_as_joins_the_alignment_group(self) -> None:
        findings = self.declarations(
            "    Private Const FIRST = 1        'First",
            "    Private Const SECOND = 2 'Second")
        self.assertFinding(findings, "WARN trailing comment is not aligned with its group "
                                     "(column 30, expected 36)")
        self.assertNoFinding(findings, "As is not aligned")
        findings = self.declarations(
            "    Private Const FIRST = 1   'First",
            "    Private Const SECOND = 2  'Second",
            "    Const THIRD = 3           'Third")
        self.assertNoFinding(findings, "not aligned")

    def test_const_without_as_aligns_with_a_const_that_has_one(self) -> None:
        findings = self.declarations(
            "    Private Const FIRST As Long = 1 'First",
            "    Private Const SECOND = 2         'Second")
        self.assertFinding(findings, "trailing comment is not aligned with its group")
        self.assertNoFinding(findings, "As is not aligned")

    def test_aligned_groups_are_silent_across_blank_lines(self) -> None:
        findings = self.declarations(
            "    Private Const EX_A     As Long = 1     'First",
            "    Private Const EX_BB    As String = \"x\" 'Second",
            "",
            "    'Error numbers",
            "    Private Const EX_ERR_X As Long = 1001  'Other column, other group",
            "    Private Const EX_ERR_Y As Long = 1002  'Other column, other group")
        self.assertNoFinding(findings, "not aligned")

    def test_one_line_group_and_lines_without_a_comment_are_silent(self) -> None:
        findings = self.declarations(
            "    Private mOnly       As String       'Alone",
            "",
            "    Private mFirst      As String",
            "    Private mSecond     As String       'Has one")
        self.assertNoFinding(findings, "not aligned")

    def test_groups_end_at_comments_statements_and_continuations(self) -> None:
        findings = self.declarations(
            "    Private mFirst      As String",
            "    'A comment ends the group",
            "    Private mSecond  As String",
            "    Private Declare Function Beep Lib \"kernel32\" () As Long",
            "    Private mThird  As String",
            "    Private Const EX_TEXT As String = _",
            "        \"long\"",
            "    Private mFourth     As String")
        self.assertNoFinding(findings, "not aligned")

    def test_enum_type_and_conditional_members_are_exempt(self) -> None:
        findings = self.declarations(
            "    Public Type EX_Rect",
            "        Left As Long",
            "        TopEdge          As Long",
            "    End Type",
            "    Public Enum EX_Mode",
            "        EX_ModeA = 0    'A",
            "        EX_ModeB = 1  'B",
            "    End Enum",
            "    #If VBA7 Then",
            "    Private Declare PtrSafe Function Beep Lib \"kernel32\" ( _",
            "        ByVal Freq As Long) As Long",
            "    #End If")
        self.assertNoFinding(findings, "not aligned")

    def test_declare_section_alignment_is_checked(self) -> None:
        bad = ("DECLARE", [
            '    Const PROC_NAME             As String = "M_Test.M_Test_Run"', "",
            "    Dim Count                   As Long         'Counter",
            "    Dim Total              As Long    'Sum"])
        findings = self.sections(bad, TASK)
        self.assertFinding(findings, "M_Test_Run: As is not aligned with its group")
        self.assertFinding(findings, "M_Test_Run: trailing comment is not aligned")
        self.assertEqual(self.sections(DECLARE, TASK), [])

    def test_alignment_outside_declare_sections_is_not_checked(self) -> None:
        task = ("DO WORK", ["    Dim Count As Long", "    Dim Total          As Long"])
        findings = self.sections(DECLARE, task)
        self.assertNoFinding(findings, "not aligned")

    def test_declaration_findings_do_not_change_errors(self) -> None:
        findings = self.declarations("    Private Const MaxItems As Long = 5",
                                     "    Private mA    As Long", "    Private mB  As Long")
        self.assertTrue(findings)
        self.assertFalse(any(f.startswith("ERROR") for f in findings), findings)

    # Banner labels and procedure titles.
    def body_with(self, *extra: str, title: str | None = None) -> list[str]:
        """Check a procedure whose body holds the given column-0 lines."""
        proc = procedure("Public Sub M_Test_A()", cvs.FIELDS)
        if title is not None:
            proc = [proc[0], ""] + header(cvs.FIELDS, title) + proc[-4:]
        return self.run_check(module("M_Test", proc[:-2] + list(extra) + proc[-2:]))

    def test_title_not_uppercase_warns(self) -> None:
        findings = self.body_with(title="'" + " " * 35 + "Do Work")
        self.assertFinding(findings, 'WARN M_Test_A: procedure title "Do Work" is not UPPERCASE')

    def test_title_not_centered_warns(self) -> None:
        for lead in (0, 1, 35, 37):
            with self.subTest(lead=lead):
                findings = self.body_with(title="'" + " " * lead + "DO WORK")
                self.assertFinding(findings, f'procedure title "DO WORK" is not centered '
                                             f"({lead} leading spaces, expected 36)")

    def test_centered_titles_of_odd_and_even_length_are_silent(self) -> None:
        for title in ("DO WORK", "DO WORKS", "A", "X" * 79):
            with self.subTest(title=title):
                lead = (79 - len(title)) // 2
                findings = self.body_with(title="'" + " " * lead + title)
                self.assertNoFinding(findings, "procedure title")

    def test_header_without_a_title_banner_is_silent(self) -> None:
        findings = self.run_check(module("M_Test", [
            "Public Sub M_Test_A()", ""] + header(cvs.FIELDS) + ["", "End Sub"]))
        self.assertNoFinding(findings, "procedure title")

    def test_section_label_not_uppercase_or_not_left_aligned_warns(self) -> None:
        findings = self.body_with(BANNER, "' Do work", BANNER, "    'Count once",
                                  "        Debug.Print 1",
                                  BANNER, "'DECLARE", BANNER,
                                  BANNER, "'   EXIT PROCEDURE", BANNER)
        self.assertFinding(findings, 'WARN M_Test_A: section label "Do work" is not UPPERCASE')
        self.assertFinding(findings, 'section label "DECLARE" is not left-aligned')
        self.assertFinding(findings, 'section label "EXIT PROCEDURE" is not left-aligned')

    def test_section_labels_are_checked_when_updated_is_missing(self) -> None:
        proc = procedure("Public Sub M_Test_A()", cvs.FIELDS[:-1])
        findings = self.run_check(module(
            "M_Test", proc[:-2] + [BANNER, "' Do work", BANNER] + proc[-2:]))
        self.assertFinding(findings, "header missing Author line, Updated line")
        self.assertFinding(findings, 'WARN M_Test_A: section label "Do work" is not UPPERCASE')

    def test_header_fields_are_not_read_as_labels_when_updated_is_missing(self) -> None:
        proc = procedure("Public Sub M_Test_A()", cvs.FIELDS[:-1])
        findings = self.run_check(module("M_Test", proc))
        self.assertNoFinding(findings, "section label")

    def test_section_label_in_the_module_top_is_checked(self) -> None:
        findings = self.declarations(BANNER, "' Private constants", BANNER,
                                     "    Private Const EX_A As Long = 1")
        self.assertFinding(findings, 'WARN section label "Private constants" is not UPPERCASE')

    def test_standard_and_task_labels_are_silent(self) -> None:
        sections = [(name, ["    'Do it", "        Debug.Print 1"]) for name in (
            "DECLARE", "INITIALIZE", "VALIDATE INPUTS", "STEP 2 / 3", "LOAD SETTINGS & STATE",
            "EXIT PROCEDURE", "ERROR HANDLER")]
        findings = self.sections(*sections)
        self.assertNoFinding(findings, "section label")

    def test_broken_banner_blocks_warn(self) -> None:
        findings = self.body_with(BANNER, "' DO WORK", "    'Count once",
                                  "        Debug.Print 1", "' EXIT PROCEDURE", BANNER)
        self.assertFinding(findings, 'section label "DO WORK" has no closing banner line')
        self.assertFinding(findings, 'section label "EXIT PROCEDURE" has no opening banner line')

    def test_group_banner_component_header_and_comments_are_silent(self) -> None:
        group = ["'", BANNER, "'", "'" + " " * 35 + "SETTINGS", "'", BANNER, "'"]
        decl = ["    Private mName As String", ""] + group
        proc = procedure("Public Sub M_Test_A()", cvs.FIELDS)
        text = module("M_Test", decl + proc[:-2] + ["    'A note", "' column-0 note"] + proc[-2:])
        self.assertNoFinding(self.run_check(text), "section label")
        eq = BANNER.replace("-", "=")
        comp = header(cvs.FIELDS, "' MODULE: M_Test")
        comp = [eq if ln == BANNER else ln for ln in comp]
        self.assertNoFinding(self.run_check(module("M_Test", [], component=comp)),
                             "section label")

    def test_banner_findings_do_not_change_errors(self) -> None:
        findings = self.body_with(BANNER, "' Do work", BANNER,
                                  title="' Do Work")
        self.assertTrue(findings)
        self.assertFalse(any(f.startswith("ERROR") for f in findings), findings)

    # Statement indentation (#25).
    NESTED = ["    'Walk the items",
              "        For Index = 1 To 3",
              "            If Index = 1 Then",
              "                Debug.Print 1",
              "            ElseIf Index = 2 Then",
              "                Debug.Print 2",
              "            Else",
              "                Debug.Print 3",
              "            End If",
              "            Select Case Index",
              "                Case 1",
              "                    Debug.Print 1",
              "                Case Else",
              "                    Debug.Print 2",
              "            End Select",
              "            If Index = 3 Then Exit For",
              "            With Application",
              "                .StatusBar = False",
              "            End With",
              "            Do While Index < 0",
              "                Index = Index + 1",
              "            Loop",
              "        Next Index"]

    def test_nested_blocks_at_their_levels_are_silent(self) -> None:
        self.assertEqual(self.sections(DECLARE, ("DO WORK", self.NESTED)), [])

    def test_statement_out_of_indentation_warns(self) -> None:
        for at, line in ((0, "      Debug.Print 0"), (3, "            Debug.Print 1"),
                         (11, "                Debug.Print 1")):
            with self.subTest(line=line):
                code = self.NESTED[:at + 1] + [line] + self.NESTED[at + 1:]
                findings = self.sections(DECLARE, ("DO WORK", code))
                got = len(line) - len(line.lstrip())
                self.assertEqual(sum("indented" in f for f in findings), 1, findings)
                self.assertFinding(findings, f"WARN M_Test_Run: statement indented {got} "
                                             "spaces, expected")

    def test_closing_and_middle_lines_follow_their_opening(self) -> None:
        for old, new in (("            Else", "                Else"),
                         ("            End If", "                End If"),
                         ("                Case Else", "            Case Else"),
                         ("            End Select", "                End Select"),
                         ("        Next Index", "            Next Index")):
            with self.subTest(line=new):
                code = [new if ln == old else ln for ln in self.NESTED]
                findings = self.sections(DECLARE, ("DO WORK", code))
                self.assertFinding(findings, "statement indented")

    def test_one_finding_per_section_and_kind(self) -> None:
        code = ["    'Count", "    Debug.Print 1", "    Debug.Print 2",
                "  'Off", "    Debug.Print 3"]
        findings = self.sections(DECLARE, ("DO WORK", code), ("RETURN VALUE", code))
        self.assertEqual(sum("statement indented 4 spaces, expected 8; 2 more in DO WORK" in f
                             for f in findings), 1, findings)
        self.assertEqual(sum("intent comment indented 2 spaces, expected 4" in f
                             for f in findings), 2, findings)
        self.assertFinding(findings, "2 more in RETURN VALUE")

    def test_intent_comment_out_of_indentation_warns(self) -> None:
        for lead in (0, 2, 8):
            with self.subTest(lead=lead):
                code = [" " * lead + "'Count once", "        Debug.Print 1"]
                findings = self.sections(("DO WORK", code))
                self.assertFinding(findings, f"intent comment indented {lead} spaces, expected 4")

    def test_comments_inside_blocks_and_commented_out_code_are_silent(self) -> None:
        code = ["    'Loop", "        For Index = 1 To 3",
                "                'A note at any column inside a block",
                "            Debug.Print Index", "        Next Index",
                "'        Debug.Print Index", "    'A multi-line intent comment",
                "    'continues at 4 spaces"]
        self.assertEqual(self.sections(DECLARE, ("DO WORK", code)), [])

    def test_one_line_if_continuations_labels_and_directives_are_silent(self) -> None:
        code = ["    'Stop early", "        If Index = 0 Then Exit Sub",
                "    'Report the totals",
                "        Debug.Print Index, _",
                "            Index + 1",
                "    'Branch on a long condition",
                "        If Index > 1 And _",
                "            Index < 9 Then",
                "            Debug.Print Index",
                "        End If",
                "#If VBA7 Then",
                "        Debug.Print 1",
                "#End If"]
        self.assertEqual(self.sections(DECLARE, ("DO WORK", code)), [])
        self.assertEqual(self.sections(DECLARE, INIT, TASK, EXIT, HANDLER), [])

    def test_declare_and_lines_before_the_first_section_are_not_checked(self) -> None:
        declare = ("DECLARE", [DECLARE[1][0], "", "  Dim Count As Long"])
        self.assertNoFinding(self.sections(declare, TASK), "indented")
        findings = self.statements("Debug.Print 1", "  Debug.Print 2")
        self.assertNoFinding(findings, "indented")

    def test_unclassifiable_or_unbalanced_procedures_are_silent(self) -> None:
        for code in (["      A = 1: B = 2"],
                     ["10      Debug.Print 1"],
                     ["        If Index = 1 Then", "      Debug.Print 1"],
                     ["        Next Index", "      Debug.Print 1"],
                     ["        Case 1", "      Debug.Print 1"]):
            with self.subTest(code=code):
                findings = self.sections(DECLARE, ("DO WORK", code))
                self.assertNoFinding(findings, "indented")

    def test_blocks_chosen_by_conditional_compilation_are_silent(self) -> None:
        code = ["    'Pick the branch", "#If VBA7 Then", "        If Ready Then", "#Else",
                "        If Done Then", "#End If", "            Debug.Print 1",
                "#If VBA7 Then", "        End If", "#Else", "        End If", "#End If",
                "    'Off", "      Debug.Print 2"]
        self.assertNoFinding(self.sections(DECLARE, ("DO WORK", code)), "indented")
        plain = ["    'Pick the branch", "#If VBA7 Then", "        Debug.Print 1", "#Else",
                 "      Debug.Print 2", "#End If"]
        self.assertFinding(self.sections(DECLARE, ("DO WORK", plain)),
                           "statement indented 6 spaces, expected 8")

    # Continuation lines (ContinuationIndent).
    def continued(self, *code: str, declare: tuple[str, list[str]] = DECLARE,
                  ignore: frozenset[str] = frozenset()) -> list[tuple[int, str]]:
        """(line number, message) of the ContinuationIndent findings of a DO
        WORK section holding code, and the line number of its first line."""
        path = self.dir / "M_Test.bas"
        proc = ["Public Sub M_Test_Run()", ""] \
            + header(cvs.FIELDS, "'" + " " * 36 + "DO WORK") + [""]
        for name, lines in (declare, ("DO WORK", list(code))):
            proc += [BANNER, f"' {name}", BANNER] + lines + [""]
        text = module("M_Test", proc + ["End Sub"])
        path.write_bytes(text.encode("latin-1"))
        self.code_at = text.split("\r\n").index(code[0]) + 1 if code else 0
        return [(n, msg) for _, n, rule, msg in cvs.check(path, 120, ignore)
                if rule == "ContinuationIndent"]

    def test_continuations_four_spaces_right_are_silent(self) -> None:
        self.assertEqual(self.continued(
            "    'Report the totals", "        Debug.Print Index, _", "            Index + 1",
            "    'Report three values", "        Debug.Print Index, _",
            "            Index + 1, _", "            Index + 2",
            "    'Branch on a long condition", "        If Index > 1 And _",
            "            Index < 9 Then", "            Debug.Print Index, _",
            "                Index", "        End If"), [])

    def test_continuation_out_of_column_warns(self) -> None:
        for lead in (8, 16, 20, 10):
            with self.subTest(lead=lead):
                found = self.continued("    'Report the totals", "        Debug.Print Index, _",
                                       " " * lead + "Index + 1")
                self.assertEqual(found, [(self.code_at + 2, "M_Test_Run: continuation line "
                                          f"indented {lead} spaces, expected 12")])

    def test_mixed_continuation_columns_give_one_finding(self) -> None:
        found = self.continued("    'Report four values", "        Debug.Print Index, _",
                               "            Index + 1, _", "                Index + 2, _",
                               "              Index + 3")
        self.assertEqual(found, [(self.code_at + 3, "M_Test_Run: continuation line "
                                  "indented 16 spaces, expected 12")])

    def test_arguments_under_the_parenthesis_warn(self) -> None:
        found = self.continued("    'Join the parts", "        Text = Join(Array(First, _",
                               "                          Second), Sep)")
        self.assertEqual([n for n, _ in found], [self.code_at + 2])

    def test_continued_dim_in_declare(self) -> None:
        good = ("DECLARE", [DECLARE[1][0], "", "    Dim First As Long, _",
                            "        Second As Long"])
        self.assertEqual(self.continued("    'Count once", "        Debug.Print 1",
                                        declare=good), [])
        bad = ("DECLARE", [DECLARE[1][0], "", "    Dim First As Long, _",
                           "        Second As Long, _", "            Third As Long"])
        found = self.continued("    'Count once", "        Debug.Print 1", declare=bad)
        self.assertEqual([msg for _, msg in found],
                         ["M_Test_Run: continuation line indented 12 spaces, expected 8"])

    def test_continued_comments_module_level_and_conditional_code_are_silent(self) -> None:
        self.assertEqual(self.continued(
            "    'An intent comment that VBA continues _", "    on this line",
            "        Debug.Print 1 ' a trailing comment _", "        Debug.Print 2",
            "#If VBA7 Then", "        Debug.Print 1, _", "                  2", "#End If"), [])
        path = self.dir / "M_Test.bas"
        body = ["Private Declare PtrSafe Function GetTickCount Lib \"kernel32\" _",
                "                         () As Long"]
        path.write_bytes(module("M_Test", body).encode("latin-1"))
        self.assertFalse([f for f in cvs.check(path, 120) if f[2] == "ContinuationIndent"])

    def test_lines_continuing_a_comment_are_silent(self) -> None:
        inside = ("        Debug.Print 1, _", "                2")
        for comment in ("    'Disabled example _", "    Rem Disabled example _",
                        "        Debug.Print 0 ' a trailing comment _"):
            with self.subTest(comment=comment):
                self.assertEqual(self.continued("    'Report a value", comment, *inside), [])
        self.assertEqual(self.continued("    'Report a value", "        Debug.Print 0, _",
                                        "            1 ' a trailing comment _", *inside), [])

    def test_continuation_after_a_continued_comment_warns(self) -> None:
        found = self.continued("    'Disabled example _", "    still the comment",
                               "        Debug.Print Index, _", "                Index + 1")
        self.assertEqual(found, [(self.code_at + 3, "M_Test_Run: continuation line "
                                  "indented 16 spaces, expected 12")])

    def test_procedure_wrapped_in_conditional_compilation_is_silent(self) -> None:
        path = self.dir / "M_Test.bas"
        proc = ["Public Sub M_Test_Run()", ""] \
            + header(cvs.FIELDS, "'" + " " * 36 + "DO WORK") + [""] \
            + [BANNER, "' DO WORK", BANNER, "    'Report the totals",
               "        Debug.Print 1, _", "                2", "", "End Sub"]
        for body, reported in ((proc, True), (["#If VBA7 Then"] + proc + ["#End If"], False),
                               (["#If VBA7 Then", "#End If"] + proc, True)):
            with self.subTest(first=body[0]):
                path.write_bytes(module("M_Test", body).encode("latin-1"))
                found = [f for f in cvs.check(path, 120) if f[2] == "ContinuationIndent"]
                self.assertEqual(bool(found), reported, found)

    def test_continuation_indent_can_be_suppressed(self) -> None:
        code = ("    'Report the totals", "        Debug.Print Index, _",
                "                Index + 1, _", "            Index + 2")
        self.assertTrue(self.continued(*code))
        self.assertEqual(self.continued(*code, ignore=frozenset({"ContinuationIndent"})), [])
        directive = code[:-1] + (code[-1] + " ' style-ignore: ContinuationIndent",)
        self.assertEqual(self.continued(*directive), [])

    # Object release (SetNothing).
    def released(self, dims: list[str], *parts: tuple[str, list[str]],
                 signature: str = "Public Sub M_Test_Run()",
                 ignore: frozenset[str] = frozenset()) -> list[tuple[int, str]]:
        """(line number, message) of the SetNothing findings of a procedure
        whose DECLARE holds dims, and the line number of each dim in
        self.dim_at."""
        path = self.dir / "M_Test.bas"
        proc = [signature, ""] + header(cvs.FIELDS, "'" + " " * 36 + "DO WORK") + [""]
        declare = ("DECLARE", [DECLARE[1][0], ""] + dims)
        for name, lines in (declare,) + parts:
            proc += [BANNER, f"' {name}", BANNER] + lines + [""]
        end = "End Function" if " Function " in signature else "End Sub"
        text = module("M_Test", proc + [end])
        path.write_bytes(text.encode("latin-1"))
        rows = text.split("\r\n")
        self.dim_at = [rows.index(d) + 1 for d in dims]
        return [(n, msg) for _, n, rule, msg in cvs.check(path, 120, ignore)
                if rule == "SetNothing"]

    OPEN_BOOK = ("DO WORK", ["    'Open the book", "        Set Book = Workbooks.Add"])
    RELEASE = ("EXIT PROCEDURE", ["    'Release the book", "        Set Book = Nothing",
                                  "    'Exit before the error handler", "        Exit Sub"])

    def test_object_released_in_exit_procedure_is_silent(self) -> None:
        self.assertEqual(self.released(["    Dim Book As Object"], INIT, self.OPEN_BOOK,
                                       self.RELEASE, HANDLER), [])

    def test_object_not_released_warns_on_its_dim(self) -> None:
        found = self.released(["    Dim Book As Object"], INIT, self.OPEN_BOOK, EXIT, HANDLER)
        self.assertEqual(found, [(self.dim_at[0], "M_Test_Run: local object Book is not set "
                                                  "to Nothing in EXIT PROCEDURE")])

    def test_release_only_in_the_error_handler_warns(self) -> None:
        handler = ("ERROR HANDLER", HANDLER[1][:1] + [
            "    'Capture the error number", "        Count = Err.Number",
            "    'Release the book", "        Set Book = Nothing",
            "    'Raise a descriptive error", "        Err.Raise Count, PROC_NAME"])
        found = self.released(["    Dim Book As Object", "    Dim Count As Long"],
                              INIT, self.OPEN_BOOK, EXIT, handler)
        self.assertEqual([n for n, _ in found], [self.dim_at[0]])

    def test_procedure_without_exit_procedure_releases_after_the_last_set(self) -> None:
        good = ("DO WORK", self.OPEN_BOOK[1] + ["    'Release the book",
                                                "        Set Book = Nothing"])
        self.assertEqual(self.released(["    Dim Book As Object"], good), [])
        bad = ("DO WORK", ["    'Start clean", "        Set Book = Nothing"]
               + self.OPEN_BOOK[1])
        found = self.released(["    Dim Book As Object"], bad)
        self.assertEqual(len(found), 1, found)
        self.assertIn("is not set to Nothing after its last Set (line", found[0][1])

    def test_static_return_value_for_each_and_new_objects_are_silent(self) -> None:
        code = ("DO WORK", ["    'Keep the cache", "        Set Cache = New Collection",
                            "    'Walk the sheets", "        For Each Sheet In Book.Sheets",
                            "            Debug.Print Sheet.Name",
                            "        Next Sheet",
                            "    'Return the list", "        Set M_Test_Get = Items",
                            "        Items.Add 1"])
        dims = ["    Static Cache As Collection", "    Dim Sheet As Object",
                "    Dim Items As New Collection", "    Dim Book As Object"]
        self.assertEqual(self.released(
            dims, code, signature="Public Function M_Test_Get() As Collection"), [])

    def test_locals_of_a_static_procedure_are_silent(self) -> None:
        code = ("DO WORK", ["    'Build the cache once",
                            "        If Cache Is Nothing Then Set Cache = New Collection"])
        for signature in ("Public Static Sub M_Test_Run()",
                          "Private Static Function M_Test_Get() As Long",
                          "Static Sub M_Test_Run()"):
            with self.subTest(signature=signature):
                self.assertEqual(self.released(["    Dim Cache As Object"], code,
                                               signature=signature), [])
        self.assertTrue(self.released(["    Dim Cache As Object"], code))

    def test_several_names_in_one_dim(self) -> None:
        code = ("DO WORK", ["    'Open two books", "        Set First = Workbooks.Add",
                            "        Set Second = Workbooks.Add"])
        release = ("EXIT PROCEDURE", ["    'Release the first book",
                                      "        Set First = Nothing",
                                      "    'Exit before the error handler", "        Exit Sub"])
        found = self.released(["    Dim First As Object, Second As Object"],
                              INIT, code, release, HANDLER)
        self.assertEqual(found, [(self.dim_at[0], "M_Test_Run: local object Second is not "
                                                  "set to Nothing in EXIT PROCEDURE")])

    def test_set_nothing_can_be_suppressed(self) -> None:
        parts = (INIT, self.OPEN_BOOK, EXIT, HANDLER)
        self.assertTrue(self.released(["    Dim Book As Object"], *parts))
        self.assertEqual(self.released(["    Dim Book As Object"], *parts,
                                       ignore=frozenset({"SetNothing"})), [])
        self.assertEqual(self.released(
            ["    Dim Book As Object ' style-ignore: SetNothing"], *parts), [])

    def test_next_closing_two_loops(self) -> None:
        code = ["    'Walk the grid", "        For Row = 1 To 2", "            For Col = 1 To 2",
                "                Debug.Print Row, Col", "        Next Col, Row",
                "    'Done", "        Debug.Print 0"]
        self.assertEqual(self.sections(DECLARE, ("DO WORK", code)), [])

    def test_indentation_findings_do_not_change_errors(self) -> None:
        findings = self.sections(DECLARE, ("DO WORK", ["  'Off", "    Debug.Print 1"]))
        self.assertTrue(findings)
        self.assertFalse(any(f.startswith("ERROR") for f in findings), findings)

    # Tokenizer.
    def kinds(self, line: str) -> list[tuple[str, str]]:
        return cvs.tokenize(line)

    def test_tokens_join_back_to_the_line(self) -> None:
        for line in ['A = "x: y" \'note', "Print #1, V: Print #2, W", "X = #1/2/2026# ' d",
                     'Msg = "say ""hi"""', "A = 1: Rem note", "Remainder = 1", ""]:
            self.assertEqual("".join(t for _, t in self.kinds(line)), line)

    def test_token_kinds(self) -> None:
        self.assertEqual(self.kinds('X = "a" \'c'), [
            (cvs.CODE, "X = "), (cvs.STRING, '"a"'), (cvs.CODE, " "), (cvs.COMMENT, "'c")])
        self.assertEqual(self.kinds("D = #1/2/2026#"), [
            (cvs.CODE, "D = "), (cvs.DATE, "#1/2/2026#")])

    def test_apostrophe_inside_a_string_is_not_a_comment(self) -> None:
        self.assertEqual(self.kinds('M = "it\'s"'), [
            (cvs.CODE, "M = "), (cvs.STRING, '"it\'s"')])
        self.assertNoFinding(self.statements('Message = "it\'s: fine"'), "statement separator")

    def test_doubled_quotes_stay_in_one_string(self) -> None:
        self.assertEqual(self.kinds('M = "say ""hi"": ok"')[1], (cvs.STRING, '"say ""hi"": ok"'))

    def test_rem_after_colon_is_a_comment(self) -> None:
        self.assertEqual(self.kinds("A = 1: Rem note: x"), [
            (cvs.CODE, "A = 1: "), (cvs.COMMENT, "Rem note: x")])
        self.assertEqual(self.kinds("Remainder = 1"), [(cvs.CODE, "Remainder = 1")])
        self.assertEqual(self.kinds("Total = Remainder"), [(cvs.CODE, "Total = Remainder")])

    def test_file_numbers_in_open_input_close_are_code(self) -> None:
        line = 'Open Path For Input As #1: Input #1, A: Close #1'
        self.assertEqual(self.kinds(line), [(cvs.CODE, line)])
        self.assertFinding(self.statements(line), "statement separator")

    def test_comment_text_counts_in_full_for_line_length(self) -> None:
        line = "    X = 1 '" + 'say "' + "y" * 120 + '"'
        self.assertFinding(self.run_check(module("M_Test", [line])), "WARN line is")

    def test_rem_trailing_a_declaration_is_exempt_from_line_length(self) -> None:
        line = "    Private mIsBusy" + " " * 20 + "As Boolean" + " " * 5 + ": Rem " + "y" * 100
        self.assertNoFinding(self.run_check(module("M_Test", [line])), "line is")

    # Header field values (#29).
    def header_check(self, signature: str = "Public Sub M_Test_A()",
                     text: dict[str, str] | None = None,
                     fields: list[str] | None = None, end: str = "End Sub",
                     component: list[str] | None = None, name: str = "M_Test",
                     suffix: str = ".bas") -> list[str]:
        title = "'" + " " * 36 + "DO WORK"
        gap = [] if " _\r\n" in signature else [""]
        proc = [signature] + gap + header(fields or cvs.FIELDS, title, text) + [
            "", "        Debug.Print 1", "", end]
        return self.run_check(module(name, proc, component), name, suffix)

    PARAMS_SIGNATURE = ("Public Sub M_Test_A( _\r\n"
                        "    ByVal Name As String, _\r\n"
                        "    Optional ByVal Mode As Long = 0, _\r\n"
                        "    ParamArray Rest() As Variant)")
    PARAMS_INPUTS = ("Name\r\n'     Person to greet\r\n'\r\n"
                     "'   Mode\r\n'     Optional style\r\n'       - 0 plain\r\n'\r\n"
                     "'   Rest\r\n'     Extra values")

    def test_header_values_that_follow_the_skill_are_silent(self) -> None:
        findings = self.header_check(self.PARAMS_SIGNATURE, {"INPUTS": self.PARAMS_INPUTS})
        self.assertEqual(findings, [])

    def test_updated_that_is_not_a_date_warns(self) -> None:
        for value in ("2026-02-30", "15/01/2026", "2026-1-5", "Today"):
            with self.subTest(value=value):
                findings = self.header_check(text={"UPDATED": value})
                self.assertFinding(findings, f"Updated {value} is not a YYYY-MM-DD date")

    def test_real_dates_are_silent(self) -> None:
        for value in ("2024-02-29", "2026-12-31"):
            with self.subTest(value=value):
                self.assertNoFinding(self.header_check(text={"UPDATED": value}), "UPDATED")

    def test_component_updated_is_checked(self) -> None:
        comp = header(cvs.FIELDS, "' MODULE: M_Test", {**MODULE_TEXT, "UPDATED": "soon"})
        findings = self.run_check(module("M_Test", [], component=comp))
        self.assertFinding(findings, "component UPDATED soon is not a YYYY-MM-DD date")

    def test_sub_that_does_not_return_nothing_warns(self) -> None:
        findings = self.header_check(text={"RETURNS": "The count"})
        self.assertFinding(findings, "RETURNS of a Sub is not Nothing")

    def test_returns_of_functions_and_nothing_with_text_are_silent(self) -> None:
        findings = self.header_check("Public Function M_Test_A() As Long",
                                     {"RETURNS": "The count"}, end="End Function")
        self.assertNoFinding(findings, "RETURNS")
        findings = self.header_check(text={"RETURNS": "Nothing; the result goes to the sheet"})
        self.assertNoFinding(findings, "RETURNS")

    def test_inputs_missing_a_parameter_warns(self) -> None:
        findings = self.header_check(self.PARAMS_SIGNATURE, {"INPUTS": "Name\r\n'\r\n'   Rest"})
        self.assertFinding(findings, "M_Test_A: INPUTS does not list Mode")

    def test_inputs_listing_a_name_outside_the_signature_warns(self) -> None:
        text = {"INPUTS": self.PARAMS_INPUTS + "\r\n'\r\n'   Count"}
        findings = self.header_check(self.PARAMS_SIGNATURE, text)
        self.assertFinding(findings, "M_Test_A: INPUTS lists Count, not in the signature")
        findings = self.header_check(text={"INPUTS": "Count"})
        self.assertFinding(findings, "INPUTS lists Count, not in the signature")

    def test_inputs_none_with_parameters_warns(self) -> None:
        findings = self.header_check(self.PARAMS_SIGNATURE)
        self.assertFinding(findings, "INPUTS is None but the signature declares Name, Mode, Rest")

    def test_inputs_that_cannot_be_read_and_case_differences_are_silent(self) -> None:
        signature = "Public Sub M_Test_A(ByVal Name As String)"
        for inputs in ("Name - the person to greet", "name", "None of the callers pass it"):
            with self.subTest(inputs=inputs):
                findings = self.header_check(signature, {"INPUTS": inputs})
                if inputs.startswith("None"):
                    self.assertFinding(findings, "INPUTS is None")
                else:
                    self.assertNoFinding(findings, "INPUTS")

    def test_names_that_start_with_none_or_nothing_are_not_the_sentinel(self) -> None:
        signature = "Public Sub M_Test_A(ByVal NoneValue As String, ByVal Count As Long)"
        findings = self.header_check(signature, {"INPUTS": "NoneValue"})
        self.assertNoFinding(findings, "INPUTS is None")
        self.assertFinding(findings, "INPUTS does not list Count")
        findings = self.header_check(text={"RETURNS": "NothingFound flag"})
        self.assertFinding(findings, "RETURNS of a Sub is not Nothing")

    def test_property_let_lists_its_value_parameter(self) -> None:
        findings = self.header_check("Public Property Let Count(ByVal Value As Long)",
                                     {"INPUTS": "Value"}, end="End Property")
        self.assertNoFinding(findings, "INPUTS")
        self.assertNoFinding(findings, "RETURNS")

    def test_compact_header_checks_only_the_fields_present(self) -> None:
        signature = "Private Sub M_Test_A(ByVal Name As String)"
        findings = self.header_check(signature, fields=["PURPOSE", "UPDATED"])
        self.assertNoFinding(findings, "INPUTS")
        findings = self.header_check(signature, {"RETURNS": "The name"},
                                     fields=["PURPOSE", "RETURNS", "UPDATED"])
        self.assertFinding(findings, "RETURNS of a Sub is not Nothing")

    def test_component_inputs_wording_warns(self) -> None:
        comp = header(cvs.FIELDS, "' MODULE: M_Test")
        findings = self.run_check(module("M_Test", [], component=comp))
        self.assertFinding(findings, "component INPUTS is not 'None at module level'")
        comp = header(cvs.FIELDS, "' CLASS: C_Test", MODULE_TEXT)
        findings = self.run_check(module("C_Test", [], component=comp), "C_Test", ".cls")
        self.assertFinding(findings, "component INPUTS is not 'None at class level'")

    def test_component_inputs_at_module_and_class_level_are_silent(self) -> None:
        self.assertNoFinding(self.run_check(module("M_Test", [])), "INPUTS")
        comp = header(cvs.FIELDS, "' CLASS: C_Test", {"INPUTS": "None at class level."})
        findings = self.run_check(module("C_Test", [], component=comp), "C_Test", ".cls")
        self.assertNoFinding(findings, "INPUTS")

    def test_field_text_not_at_three_spaces_warns(self) -> None:
        for text in ("'  Two spaces", "'    Four spaces", "'Flush"):
            with self.subTest(text=text):
                comp = header(cvs.FIELDS, "' MODULE: M_Test", MODULE_TEXT)
                comp[comp.index("' PURPOSE") + 1] = text
                findings = self.run_check(module("M_Test", [], component=comp))
                self.assertFinding(findings, "component PURPOSE text not at 3 spaces")

    def test_deeper_continuation_lines_are_silent(self) -> None:
        text = {"BEHAVIOR": "Manages:\r\n'     - a prefix\r\n'       detail"}
        self.assertNoFinding(self.header_check(text=text), "text not at 3 spaces")

    def test_header_value_findings_do_not_change_errors(self) -> None:
        text = {"UPDATED": "soon", "RETURNS": "A value", "INPUTS": "Count"}
        findings = self.header_check(text=text)
        self.assertTrue(findings)
        self.assertFalse(any(f.startswith("ERROR") for f in findings), findings)

    # Blank lines around headers and banners (#30).
    GROUP = ["'", BANNER, "'", "'" + " " * 35 + "GREETINGS", "'", BANNER, "'"]
    STATE = [BANNER, "' PRIVATE STATE", BANNER,
             "    Private mCount                      As Long         'Calls so far"]

    def layout(self, declarations: list[str], gap: int, group: bool = True,
               after_group: int = 1, second_gap: int = 1) -> list[str]:
        """A module: declarations, gap blank lines, an optional group banner
        block, two procedures (second after second_gap blank lines)."""
        first = procedure("Public Sub M_Test_A()", cvs.FIELDS)
        second = procedure("Public Sub M_Test_B()", cvs.FIELDS)
        body = declarations + [""] * gap
        if group:
            body += self.GROUP + [""] * after_group
        body += first + [""] * second_gap + second
        return self.run_check(module("M_Test", body))

    def test_layout_that_follows_the_skill_is_silent(self) -> None:
        self.assertEqual(self.layout(self.STATE, 2), [])
        self.assertEqual(self.sections(DECLARE, INIT, TASK, EXIT, HANDLER), [])

    def test_group_banner_after_declarations_needs_two_blank_lines(self) -> None:
        for gap in (1, 3):
            with self.subTest(gap=gap):
                findings = self.layout(self.STATE, gap)
                self.assertFinding(findings, f"group banner: {gap} blank lines after "
                                             "the declarations, expected 2")

    def test_group_banner_right_after_the_component_header_is_silent(self) -> None:
        self.assertNoFinding(self.layout([], 0), "group banner")

    def test_group_banner_without_a_component_header_is_not_counted(self) -> None:
        lines = ['Attribute VB_Name = "M_Test"', "", "Option Explicit", ""] + self.GROUP
        lines += [""] + procedure("Public Sub M_Test_A()", cvs.FIELDS)
        findings = self.run_check("\r\n".join(lines) + "\r\n")
        self.assertFinding(findings, "no ' MODULE: / ' CLASS: component header")
        self.assertNoFinding(findings, "after the declarations")

    def test_group_banner_and_signature_need_one_blank_line(self) -> None:
        for gap in (0, 2):
            with self.subTest(gap=gap):
                findings = self.layout(self.STATE, 2, after_group=gap)
                self.assertFinding(findings, f"M_Test_A: {gap} blank lines after the "
                                             "group banner, expected 1")

    def test_group_banner_after_end_needs_one_blank_line(self) -> None:
        first = procedure("Public Sub M_Test_A()", cvs.FIELDS)
        second = procedure("Public Sub M_Test_B()", cvs.FIELDS)
        for gap, ok in ((1, True), (2, False), (0, False)):
            with self.subTest(gap=gap):
                body = first + [""] * gap + self.GROUP + [""] + second
                findings = self.run_check(module("M_Test", body))
                text = f"group banner: {gap} blank lines after previous End, expected 1"
                (self.assertNoFinding if ok else self.assertFinding)(findings, text)

    def test_two_consecutive_group_banner_blocks_are_one_block(self) -> None:
        findings = self.run_check(module("M_Test", self.GROUP + self.GROUP + [""] +
                                         procedure("Public Sub M_Test_A()", cvs.FIELDS)))
        self.assertEqual(findings, [])

    def test_signature_spacing_warns(self) -> None:
        proc = procedure("Public Sub M_Test_A()", cvs.FIELDS)
        findings = self.run_check(module("M_Test", proc[:1] + proc[2:]))
        self.assertFinding(findings, "M_Test_A: 0 blank lines after the signature, expected 1")
        findings = self.run_check(module("M_Test", proc[:1] + ["", ""] + proc[2:]))
        self.assertFinding(findings, "M_Test_A: 2 blank lines after the signature, expected 1")

    def test_multi_line_signature_takes_no_blank_line(self) -> None:
        signature = "Public Sub M_Test_A( _\r\n    ByVal Count As Long)"
        proc = procedure(signature, cvs.FIELDS)
        findings = self.run_check(module("M_Test", proc))
        self.assertFinding(findings, "M_Test_A: 1 blank lines after the signature, expected 0")
        findings = self.run_check(module("M_Test", proc[:1] + proc[2:]))
        self.assertNoFinding(findings, "after the signature")

    def test_blank_lines_before_end_warn(self) -> None:
        proc = procedure("Public Sub M_Test_A()", cvs.FIELDS)
        for gap in (0, 2):
            with self.subTest(gap=gap):
                findings = self.run_check(module("M_Test", proc[:-2] + [""] * gap + ["End Sub"]))
                self.assertFinding(findings, f"M_Test_A: {gap} blank lines before End Sub, "
                                             "expected 1")

    def test_compact_header_and_last_procedure_follow_the_same_rules(self) -> None:
        proc = procedure("Private Sub M_Test_A()", ["PURPOSE", "UPDATED"])
        self.assertEqual(self.run_check(module("M_Test", proc)), [])
        findings = self.run_check(module("M_Test", proc[:-2] + ["End Sub"]))
        self.assertFinding(findings, "M_Test_A: 0 blank lines before End Sub, expected 1")

    def test_section_banner_spacing_warns_once_per_kind(self) -> None:
        proc = ["Public Sub M_Test_Run()", ""] + header(cvs.FIELDS, "'" + " " * 36 + "DO WORK")
        proc += [""]
        for name, code in (DECLARE, INIT, TASK):
            proc += [BANNER, f"' {name}", BANNER, ""] + code
        findings = self.run_check(module("M_Test", proc + ["", "End Sub"]))
        self.assertFinding(findings, "M_Test_Run: blank line after section banner DECLARE, "
                                     "expected none; 2 more")
        self.assertFinding(findings, "M_Test_Run: 0 blank lines before section banner "
                                     "INITIALIZE, expected 1; 1 more")

    def test_module_top_section_banner_spacing_warns(self) -> None:
        state = self.STATE[:3] + [""] + self.STATE[3:]
        findings = self.layout([""] + state, 2)
        self.assertFinding(findings, "2 blank lines before section banner PRIVATE STATE, "
                                     "expected 1")
        self.assertFinding(findings, "blank line after section banner PRIVATE STATE, "
                                     "expected none")

    def test_procedures_without_a_header_are_not_checked(self) -> None:
        proc = ["Private Sub M_Test_A()", "        Debug.Print 1",
                BANNER, "' DO WORK", BANNER, "", "        Debug.Print 2", "End Sub"]
        findings = self.run_check(module("M_Test", proc))
        self.assertFinding(findings, "M_Test_A: header missing")
        self.assertNoFinding(findings, "blank line")

    def test_leading_comment_is_not_a_header(self) -> None:
        proc = ["Private Sub M_Test_A()", "'Do some work", "        Debug.Print 1", "End Sub"]
        findings = self.run_check(module("M_Test", self.GROUP + proc))
        self.assertFinding(findings, "M_Test_A: header missing")
        self.assertNoFinding(findings, "blank line")

    def test_group_banner_before_a_procedure_without_a_header_is_not_checked(self) -> None:
        proc = ["Private Sub M_Test_A()", "        Debug.Print 1", "End Sub"]
        findings = self.run_check(module("M_Test", self.GROUP + proc))
        self.assertFinding(findings, "M_Test_A: header missing")
        self.assertNoFinding(findings, "after the group banner")

    def test_indented_end_on_the_last_procedure_does_not_crash(self) -> None:
        proc = procedure("Public Sub M_Test_A()", cvs.FIELDS)
        findings = self.run_check(module("M_Test", proc[:-1] + ["    End Sub"]))
        self.assertNoFinding(findings, "before End")

    def test_blank_lines_between_logical_groups_are_silent(self) -> None:
        task = ("DO WORK", ["    'Count once", "        Debug.Print 1", "",
                            "    'Count twice", "        Debug.Print 2"])
        findings = self.sections(DECLARE, INIT, task, EXIT, HANDLER)
        self.assertNoFinding(findings, "blank line")

    def test_spacing_findings_do_not_change_errors(self) -> None:
        findings = self.layout(self.STATE, 1, after_group=0, second_gap=1)
        self.assertTrue(findings)
        self.assertFalse(any(f.startswith("ERROR") for f in findings), findings)

    # --fix.
    def test_fix_changes_whitespace_only(self) -> None:
        raw = b'Attribute VB_Name = "M_Test"\nOption Explicit  \n\tDim A As Long\t\n'
        fixed = cvs.fix(raw)
        self.assertEqual(fixed, b'Attribute VB_Name = "M_Test"\r\nOption Explicit\r\n'
                                b'    Dim A As Long\r\n')

    def test_fix_brings_uniform_banners_to_80_characters(self) -> None:
        old = [b"'" + b"-" * 78, b"'" + b"=" * 78, b"'" + b"-" * 85, b"'-----  "]
        raw = b'Attribute VB_Name = "M_Test"\r\n' + b"\r\n".join(old) + b"\r\n"
        lines = cvs.fix(raw).split(b"\r\n")[1:-1]
        self.assertEqual(lines, [b"'" + b"-" * 79, b"'" + b"=" * 79,
                                 b"'" + b"-" * 79, b"'" + b"-" * 79])

    def test_fix_leaves_other_lines_alone(self) -> None:
        keep = [b"'-=-=-=-=-=-=-", b"' ---- notes", b"'----", b"    '" + b"-" * 78,
                b'    Debug.Print "' + b"-" * 30 + b'"', b"'" + b"-" * 79]
        raw = b'Attribute VB_Name = "M_Test"\r\n' + b"\r\n".join(keep) + b"\r\n"
        self.assertEqual(cvs.fix(raw), raw)

    def test_fix_keeps_frm_designer_block(self) -> None:
        designer = b"VERSION 5.00\r\nBegin {C62A69F0} UF_Test \r\n\tCaption = 1   \r\nEnd\r\n"
        code = b'Attribute VB_Name = "UF_Test"\r\nOption Explicit   \r\n'
        fixed = cvs.fix(designer + code)
        self.assertTrue(fixed.startswith(designer))
        self.assertTrue(fixed.endswith(b"Option Explicit\r\n"))

    # --format github.
    def run_main(self, *argv: str) -> tuple[int, list[str]]:
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            code = cvs.main(list(argv))
        return code, out.getvalue().splitlines()

    def test_github_format_error_and_warning(self) -> None:
        path = Path("src") / "M_Test.bas"
        self.assertEqual(cvs.format_finding("github", path, "ERROR", 3, "Tab",
                                            "tab character"),
                         "::error file=src/M_Test.bas,line=3,title=vba-house-style/Tab::"
                         "tab character")
        self.assertEqual(cvs.format_finding("github", path, "WARN", 7, "NextCounter",
                                            "Next without the counter name"),
                         "::warning file=src/M_Test.bas,line=7,"
                         "title=vba-house-style/NextCounter::Next without the counter name")

    def test_github_format_file_level_finding_has_no_line(self) -> None:
        line = cvs.format_finding("github", Path("M_Test.bas"), "ERROR", 0,
                                  "OptionExplicit", "missing Option Explicit")
        self.assertEqual(line, "::error file=M_Test.bas,title=vba-house-style/OptionExplicit::"
                               "missing Option Explicit")

    def test_github_format_escapes_message_and_properties(self) -> None:
        line = cvs.format_finding("github", Path("a,b") / "c%.bas", "WARN", 2, "Indent",
                                  "100% done: a, b\r\nnext")
        self.assertEqual(line, "::warning file=a%2Cb/c%25.bas,line=2,"
                               "title=vba-house-style/Indent::100%25 done: a, b%0D%0Anext")
        self.assertEqual(cvs._escape_property("D:/x,y%"), "D%3A/x%2Cy%25")

    def test_github_format_uses_forward_slashes(self) -> None:
        path = Path("D:/repo/src/M_Test.bas")
        line = cvs.format_finding("github", path, "WARN", 1, "Indent", "x")
        self.assertIn("file=D%3A/repo/src/M_Test.bas,", line)
        self.assertNotIn("\\", line)

    def test_text_format_shows_the_rule(self) -> None:
        path = Path("src") / "M_Test.bas"
        self.assertEqual(cvs.format_finding("text", path, "WARN", 4, "Indent", "msg"),
                         f"WARN  {path}:4: [Indent] msg")
        self.assertEqual(cvs.format_finding("text", path, "ERROR", 0, "CrLf", "msg"),
                         f"ERROR {path}: [CrLf] msg")

    def test_main_github_format_keeps_summary_and_exit_code(self) -> None:
        text = module("M_Test", []).replace("Option Explicit", "")
        path = self.dir / "M_Test.bas"
        path.write_bytes(text.encode("latin-1"))
        code, lines = self.run_main("--format", "github", str(path))
        self.assertEqual(code, 1)
        self.assertIn(f"::error file={path.as_posix().replace(':', '%3A')},"
                      "title=vba-house-style/OptionExplicit::missing Option Explicit", lines)
        self.assertEqual(lines[-1], "1 error(s)")
        text_code, text_lines = self.run_main(str(path))
        self.assertEqual(text_code, code)
        self.assertEqual(len(text_lines), len(lines))

    def test_main_github_format_clean_file(self) -> None:
        code, lines = self.run_main("--format", "github",
                                    str(SKILL / "references" / "M_Example.bas"))
        self.assertEqual((code, lines), (0, ["0 error(s)"]))

    def test_main_rejects_unknown_format(self) -> None:
        with contextlib.redirect_stderr(io.StringIO()), self.assertRaises(SystemExit) as cm:
            cvs.main(["--format", "json", "x.bas"])
        self.assertEqual(cm.exception.code, 2)

    # Rule IDs and suppression.
    def rules_of(self, text: str, ignore: frozenset[str] = frozenset()) -> list[str]:
        path = self.dir / "M_Test.bas"
        path.write_bytes(text.encode("latin-1"))
        return [rule for _, _, rule, _ in cvs.check(path, 120, ignore)]

    def statement_module(self, *code: str) -> str:
        proc = procedure("Public Sub M_Test_A()", cvs.FIELDS)
        return module("M_Test", proc[:-2] + ["        " + c for c in code] + proc[-2:])

    def test_rules_are_registered_once_and_all_used(self) -> None:
        source = (SKILL / "scripts" / "check_vba_style.py").read_text()
        at = source.index("RULES: dict")
        block = source[at:source.index("\n}\n", at)]
        keys = re.findall(r'^\s*"(\w+)":', block, re.M)
        self.assertEqual(len(keys), len(set(keys)), "duplicated rule ID")
        self.assertEqual(sorted(keys), sorted(cvs.RULES))
        rest = source.replace(block, "")
        unused = [k for k in keys if f'"{k}"' not in rest]
        self.assertEqual(unused, [], "rule never emitted")
        self.assertTrue(all(re.fullmatch(r"(?:[A-Z][a-z]*)+", k) for k in keys), keys)

    def test_skill_lists_every_rule(self) -> None:
        skill = (SKILL / "SKILL.md").read_text()
        listed = re.findall(r"^\| `(\w+)` \| (ERROR|WARN) \|", skill, re.M)
        self.assertEqual(sorted(listed), sorted((k, v[0]) for k, v in cvs.RULES.items()))

    def test_readme_counts_the_rules(self) -> None:
        readme = (ROOT / "README.md").read_text(encoding="utf-8")
        match = re.search(r"There\s+are (\d+) rules: (\d+) ERROR, (\d+) WARN", readme)
        self.assertIsNotNone(match, "README.md has no 'There are N rules: E ERROR, W WARN'")
        levels = [v[0] for v in cvs.RULES.values()]
        expected = (len(levels), levels.count("ERROR"), levels.count("WARN"))
        self.assertEqual(tuple(int(g) for g in match.groups()), expected,
                         "README.md rule count differs from RULES in check_vba_style.py")

    def test_unregistered_rule_is_refused(self) -> None:
        path = self.dir / "M_Test.bas"
        path.write_bytes(module("M_Test", []).encode("latin-1"))
        for finding in (("WARN", 1, "noSuchRule", "x"), ("WARN", 1, "Tab", "x")):
            with self.subTest(finding=finding), self.assertRaises(KeyError), \
                    mock.patch.object(cvs, "statement_findings", return_value=[finding]):
                cvs.check(path, 120)

    def test_findings_carry_their_rule(self) -> None:
        rules = self.rules_of(self.statement_module("Next", 'If A = "" Then B = 1'))
        self.assertIn("NextCounter", rules)
        self.assertIn("NullString", rules)
        text = module("M_Test", []).replace("Option Explicit", "")
        self.assertIn("OptionExplicit", self.rules_of(text))

    def test_ignore_drops_only_the_named_warn_rules(self) -> None:
        text = self.statement_module("Next", 'If A = "" Then B = 1')
        rules = self.rules_of(text, frozenset({"NextCounter"}))
        self.assertNotIn("NextCounter", rules)
        self.assertIn("NullString", rules)

    def test_ignore_never_drops_an_error(self) -> None:
        text = module("M_Test", []).replace("Option Explicit", "")
        self.assertIn("OptionExplicit", self.rules_of(text, frozenset({"OptionExplicit"})))

    def test_main_ignore_one_and_several_rules(self) -> None:
        path = self.dir / "M_Test.bas"
        path.write_bytes(self.statement_module("Next", "A = 1: B = 2",
                                               'If A = "" Then B = 1').encode("latin-1"))
        _, lines = self.run_main(str(path))
        self.assertTrue(any("[NextCounter]" in ln for ln in lines), lines)
        _, lines = self.run_main("--ignore", "NextCounter", str(path))
        self.assertFalse(any("[NextCounter]" in ln for ln in lines), lines)
        self.assertTrue(any("[Separator]" in ln for ln in lines), lines)
        code, lines = self.run_main("--ignore", "NextCounter, Separator",
                                    "--ignore", "NullString", str(path))
        self.assertEqual((code, lines), (0, ["0 error(s)"]))

    def test_main_ignore_rejects_unknown_and_error_rules(self) -> None:
        for rule in ("nextcounter", "noSuchRule", "Tab", "OptionExplicit"):
            with self.subTest(rule=rule), contextlib.redirect_stderr(io.StringIO()) as err, \
                    self.assertRaises(SystemExit) as cm:
                cvs.main(["--ignore", rule, "x.bas"])
            self.assertEqual(cm.exception.code, 2)
            self.assertIn(rule, err.getvalue())

    def test_exit_code_depends_only_on_errors(self) -> None:
        path = self.dir / "M_Test.bas"
        path.write_bytes(self.statement_module("Next").encode("latin-1"))
        self.assertEqual(self.run_main(str(path))[0], 0)
        text = self.statement_module("Next").replace("Option Explicit", "")
        path.write_bytes(text.encode("latin-1"))
        self.assertEqual(self.run_main("--ignore", "NextCounter", str(path))[0], 1)

    def test_directive_drops_the_named_rule_on_its_line(self) -> None:
        for line in ("Next ' style-ignore: NextCounter",
                     "Next 'Loop end; style-ignore: NextCounter",
                     "Next ' style-ignore: NullString, NextCounter"):
            with self.subTest(line=line):
                rules = self.rules_of(self.statement_module(line, "Next"))
                self.assertEqual(rules.count("NextCounter"), 1, rules)

    def test_directive_with_another_rule_keeps_the_finding(self) -> None:
        for line in ("Next ' style-ignore: Separator", "Next ' style-ignore: nextcounter",
                     "Next ' style-ignore NextCounter", "Next ' style-ignore: NextCounter now"):
            with self.subTest(line=line):
                self.assertIn("NextCounter", self.rules_of(self.statement_module(line)))

    def test_directive_never_drops_an_error(self) -> None:
        rules = self.rules_of(self.statement_module("A = 1\t' style-ignore: Tab"))
        self.assertIn("Tab", rules)

    def test_directive_only_on_code_lines(self) -> None:
        lines = ["        Next ' style-ignore: NextCounter",
                 "    'Count once style-ignore: Indent",
                 "' style-ignore: Indent"]
        self.assertEqual(cvs.directive_rules(lines, 1), {"NextCounter"})
        self.assertEqual(cvs.directive_rules(lines, 2), set())
        self.assertEqual(cvs.directive_rules(lines, 3), set())
        self.assertEqual(cvs.directive_rules(lines, 0), set())
        self.assertEqual(cvs.directive_rules(lines, 4), set())

    def test_directive_on_the_last_line_of_a_continued_statement(self) -> None:
        lines = ["Public Sub M_Test_A(ByVal First As Long, _",
                 "    Second As Long) ' style-ignore: ParamByVal"]
        self.assertEqual(cvs.directive_rules(lines, 1), {"ParamByVal"})
        self.assertEqual(cvs.directive_rules(lines, 2), {"ParamByVal"})
        proc = procedure("Public Sub M_Test_A(ByVal First As Long, _", cvs.FIELDS)
        text = module("M_Test", [proc[0], "    Second As Long)"] + proc[1:])
        self.assertIn("ParamByVal", self.rules_of(text))
        text = module("M_Test", [proc[0], "    Second As Long) ' style-ignore: ParamByVal"]
                      + proc[1:])
        self.assertNotIn("ParamByVal", self.rules_of(text))

    def test_directive_on_a_declaration_keeps_the_group_aligned(self) -> None:
        findings = self.declarations(
            "    Private Const MAX_ITEMS  As Long = 1     'First",
            "    Private Const badName    As Long = 2 ' style-ignore: ConstCase",
            "    Private Const otherName  As Long = 3     'Third style-ignore: ConstCase")
        self.assertNoFinding(findings, "not aligned")
        self.assertNoFinding(findings, "UPPER_SNAKE_CASE")
        findings = self.declarations(
            "    Private Const MAX_ITEMS  As Long = 1     'First",
            "    Private Const badName    As Long = 2 'Second style-ignore: ConstCase")
        self.assertFinding(findings, "trailing comment is not aligned")

    def test_directive_does_not_count_toward_line_length(self) -> None:
        code = "        Total = " + "x" * 90
        rules = self.rules_of(module("M_Test", [code + " ' style-ignore: NextCounter"]))
        self.assertNotIn("LineLength", rules)
        rules = self.rules_of(module("M_Test", [code + " 'Sum" + " " * 30
                                                + "style-ignore: NextCounter"]))
        self.assertNotIn("LineLength", rules)
        rules = self.rules_of(module("M_Test", [code + " 'Sum of the totals " + "y" * 20]))
        self.assertIn("LineLength", rules)

    def test_padding_before_a_directive_only_comment_is_not_measured(self) -> None:
        decl = "    Private Const badName As Long = 1"
        for tail in ("' Explanation", "' style-ignore: ConstCase"):
            rules = self.rules_of(module("M_Test", [decl + " " * 88 + tail]))
            self.assertNotIn("LineLength", rules, tail)
        code = "        Total = " + "x" * 60
        rules = self.rules_of(module("M_Test", [code + " " * 50 + "' style-ignore: NextCounter"]))
        self.assertNotIn("LineLength", rules)

    # Unreadable files, run time and damaged input (#89).
    def test_unreadable_file_is_an_error_not_a_traceback(self) -> None:
        good = self.dir / "M_Good.bas"
        good.write_bytes(module("M_Good", []).replace("Option Explicit", "").encode("latin-1"))
        locked = self.dir / "M_Locked.bas"
        locked.write_bytes(b"")
        real_read_bytes = Path.read_bytes

        def read_bytes(path: Path) -> bytes:
            if path == locked:
                raise PermissionError(13, "Permission denied")
            return real_read_bytes(path)

        with mock.patch.object(Path, "read_bytes", read_bytes):
            code, lines = self.run_main(str(locked), str(good))
            self.assertEqual(code, 1)
            self.assertEqual(lines[0], f"ERROR {locked}: cannot read the file (Permission denied)")
            self.assertEqual(lines[-1], "2 error(s)")                 # the good file was checked
            code, lines = self.run_main("--format", "github", "--fix", str(locked))
        self.assertEqual(code, 1)
        where = cvs._escape_property(locked.as_posix())             # "C:" becomes "C%3A"
        self.assertTrue(lines[0].startswith(f"::error file={where}::cannot read"), lines)

    def test_fix_option_rewrites_the_file_on_disk(self) -> None:
        path = self.dir / "M_Test.bas"
        raw = b'Attribute VB_Name = "M_Test"\r\nOption Explicit\r\n\tDim A As Long  \r\n'
        path.write_bytes(raw)
        code, _ = self.run_main(str(path))
        self.assertEqual(code, 1)                              # Tab and TrailingSpace are errors
        code, lines = self.run_main("--fix", str(path))
        self.assertEqual(code, 0)                              # the errors are gone after the fix
        self.assertEqual([ln for ln in lines if ln.startswith("fixed:")], [f"fixed: {path}"])
        self.assertEqual(path.read_bytes(), cvs.fix(raw))
        self.assertNotEqual(path.read_bytes(), raw)
        # Nothing left to fix: no message, and the file is not written again.
        os.utime(path, ns=(10 ** 9, 10 ** 9))
        before = path.read_bytes()
        code, lines = self.run_main("--fix", str(path))
        self.assertEqual(code, 0)
        self.assertEqual([ln for ln in lines if ln.startswith("fixed:")], [])
        self.assertEqual(path.read_bytes(), before)
        self.assertEqual(path.stat().st_mtime_ns, 10 ** 9)

    def test_fix_option_reports_what_remains_with_the_right_exit_code(self) -> None:
        path = self.dir / "M_Test.bas"
        path.write_bytes(b'Attribute VB_Name = "M_Test"\r\nOption Explicit\r\n\tDim A As Long\r\n')
        code, lines = self.run_main("--fix", "--format", "github", str(path))
        self.assertEqual(code, 0)                              # only warnings remain
        self.assertTrue(any(ln.startswith("::warning file=") for ln in lines), lines)
        self.assertFalse(any(ln.startswith("::error") for ln in lines), lines)

    def run_main_exit(self, *argv: str) -> tuple[int, str, str]:
        """Exit code, stdout and stderr of a run that may stop in argparse."""
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            try:
                code = cvs.main(list(argv))
            except SystemExit as exc:
                code = int(exc.code)
        return code, out.getvalue(), err.getvalue()

    def test_missing_folder_stops_with_exit_code_2(self) -> None:
        code, out, err = self.run_main_exit(str(self.dir / "nowhere"))
        self.assertEqual(code, 2)
        self.assertEqual(out, "")                       # no "N error(s)" summary
        self.assertIn("path does not exist", err)
        self.assertIn("nowhere", err)

    def test_missing_file_stops_with_exit_code_2(self) -> None:
        code, out, err = self.run_main_exit(str(self.dir / "M_Missing.bas"))
        self.assertEqual((code, out), (2, ""))
        self.assertIn("M_Missing.bas", err)

    def test_missing_path_next_to_a_valid_one_checks_and_fixes_nothing(self) -> None:
        path = self.dir / "M_Test.bas"
        before = b'Attribute VB_Name = "M_Test"\r\nOption Explicit\r\n\tDim A As Long\r\n'
        path.write_bytes(before)
        code, out, err = self.run_main_exit("--fix", str(path), str(self.dir / "nowhere"))
        self.assertEqual((code, out), (2, ""))
        self.assertEqual(path.read_bytes(), before)     # --fix wrote nothing
        self.assertIn("nowhere", err)
        self.assertNotIn("M_Test.bas", err)             # only the missing path is named

    def test_every_missing_path_is_named(self) -> None:
        code, _, err = self.run_main_exit(str(self.dir / "one"), str(self.dir / "two"))
        self.assertEqual(code, 2)
        self.assertIn("one", err)
        self.assertIn("two", err)

    def test_empty_folder_gives_a_notice_and_exit_code_0(self) -> None:
        empty = self.dir / "empty"
        empty.mkdir()
        code, out, err = self.run_main_exit(str(empty))
        self.assertEqual((code, out), (0, "0 error(s)\n"))
        self.assertIn("no .bas/.cls/.frm file found", err)
        self.assertIn("empty", err)

    def test_folder_with_a_module_gives_no_notice(self) -> None:
        folder = self.dir / "src"
        folder.mkdir()
        (folder / "M_Test.bas").write_bytes(module("M_Test", []).encode("latin-1"))
        _, _, err = self.run_main_exit(str(folder))
        self.assertNotIn("no .bas/.cls/.frm file found", err)

    def test_existing_file_that_is_not_vba_is_still_skipped(self) -> None:
        other = self.dir / "notes.txt"
        other.write_text("x", encoding="latin-1")
        code, out, err = self.run_main_exit(str(other))
        self.assertEqual((code, out), (0, "0 error(s)\n"))
        self.assertIn("skip (not .bas/.cls/.frm)", err)

    def test_check_reads_each_line_a_bounded_number_of_times(self) -> None:
        def tokenize_calls(procedures: int) -> int:
            body: list[str] = []
            for n in range(procedures):
                body += procedure(f"Public Sub M_Test_P{n}()", cvs.FIELDS) + [""]
            path = self.dir / "M_Test.bas"
            path.write_bytes(module("M_Test", body).encode("latin-1"))
            with mock.patch.object(cvs, "tokenize", wraps=cvs.tokenize) as spy:
                cvs.check(path, 120)
            return spy.call_count
        self.assertLess(tokenize_calls(80), 3 * tokenize_calls(40))   # linear, not quadratic

    def test_conditional_regions_are_carried_across_procedures(self) -> None:
        lines = ["#If VBA7 Then", "Sub A()", "End Sub", "", "Sub B()", "End Sub", "#End If",
                 "Sub C()", "End Sub"]
        self.assertEqual(cvs.conditional_depth(lines, 0, 4), 1)
        self.assertEqual(cvs.conditional_depth(lines, 4, 7, 1), 0)
        self.assertEqual(cvs.conditional_depth(lines, 0, 7), 0)

    def test_damaged_files_never_crash_check_or_fix(self) -> None:
        rnd = random.Random(89)
        wiki = (ROOT / "wiki" / "Before-and-after.md").read_text(encoding="utf-8")
        seeds = [(SKILL / "references" / "M_Example.bas").read_bytes()]
        seeds += [b.replace("\n", "\r\n").encode("latin-1", "replace")
                  for b in re.findall(r"```vb\n(.*?)```", wiki, re.S)]
        seeds.append(b'VERSION 5.00\r\nBegin {C62A69F0} F_T\r\n\tCaption = 1  \r\nEnd\r\n'
                     b'Attribute VB_Name = "F_T"\r\nOption Explicit\r\n#If VBA7 Then\r\n'
                     b'Sub A()\r\n\tx = 1: y = "a" _\r\n  + "b"\r\nEnd Sub\r\n#End If\r\n')
        scraps = [b"'" + b"-" * 79, b"Sub", b"End Sub", b"#If", b"#End If", b'x = "ab', b"_",
                  b"On Error GoTo", b"\tDim x", b"x = 1: y = 2", b"' INPUTS", b"\xff\x00"]
        path = self.dir / "M_Fz.bas"
        for _ in range(300):
            data = rnd.choice(seeds)
            for _ in range(rnd.randrange(1, 4)):
                lines = data.split(b"\r\n")
                kind = rnd.randrange(7)
                if kind == 0:
                    data = data[:rnd.randrange(len(data) + 1)]
                elif kind == 1 and lines:
                    del lines[rnd.randrange(len(lines))]
                    data = b"\r\n".join(lines)
                elif kind == 2:
                    lines.insert(rnd.randrange(len(lines) + 1), rnd.choice(scraps))
                    data = b"\r\n".join(lines)
                elif kind == 3 and data:
                    cut = bytearray(data)
                    cut[rnd.randrange(len(cut))] = rnd.randrange(256)
                    data = bytes(cut)
                elif kind == 4:
                    data = data.replace(b"\r\n", rnd.choice([b"\n", b"\r"]))
                elif kind == 5:
                    data = b"\xef\xbb\xbf" + data
                else:
                    rnd.shuffle(lines)
                    data = b"\r\n".join(lines)
            path.write_bytes(data)
            for found in cvs.check(path, rnd.choice([0, 120])):
                for fmt in ("text", "github"):
                    cvs.format_finding(fmt, path, *found)
            fixed = cvs.fix(data)
            self.assertEqual(cvs.fix(fixed), fixed, data)              # idempotent
            self.assertFalse(re.search(rb"(?<!\r)\n|\r(?!\n)", fixed), data)   # CRLF only
            lines_before = re.split(rb"\r\n|\n|\r", data)
            lines_after = re.split(rb"\r\n", fixed)
            while lines_before and not lines_before[-1].strip():
                lines_before.pop()
            while lines_after and not lines_after[-1].strip():
                lines_after.pop()
            self.assertEqual(len(lines_before), len(lines_after), data)  # no line added or lost

    def test_wiki_example_matches_the_checker(self) -> None:
        wiki = (ROOT / "wiki" / "Before-and-after.md").read_text(encoding="utf-8")
        before, after = re.findall(r"```vb\n(.*?)```", wiki, re.S)
        promised = int(re.search(r"badge/before-(\d+)%20warnings", wiki).group(1))
        listed = len(re.findall(r"^WARN ", wiki, re.M))
        path = self.dir / "M_Sales.bas"
        for name, source, expected in (("before", before, promised), ("after", after, 0)):
            path.write_bytes(source.replace("\n", "\r\n").encode("latin-1"))
            with self.subTest(name):
                self.assertEqual(len(cvs.check(path, 120)), expected)
        self.assertEqual(listed, promised)


if __name__ == "__main__":
    unittest.main()
