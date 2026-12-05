"""Source checks for VM_Checks.bas. Run with python3 examples/worksheet/test_vm_report.py.

Negative controls move publication before either result assignment, allow a path mismatch
to pass, swap the reported paths, overwrite completed rows, retry formatting, hide a write
failure, or bypass Basic's output transfer and cleanup. No Excel installation is needed.
"""

import re
import unittest
from pathlib import Path


def proc(source, name):
    match = re.search(
        rf"^(?:Public|Private) (Sub|Function) {name}\b(.*?)^End \1$",
        source, re.MULTILINE | re.DOTALL,
    )
    assert match, f"Missing VBA procedure {name}"
    body = "\n".join(line for line in match[2].splitlines() if not line.lstrip().startswith("'"))
    return re.sub(r" _\n\s*", " ", body)


def ordered(source, *lines):
    position = 0
    for line in lines:
        found = source.find(line, position)
        assert found >= 0, f"Missing or out of order: {line}"
        position = found + len(line)


class WorkbookChecks(unittest.TestCase):
    source = Path(__file__).with_name("VM_Checks.bas").read_text()

    def test_progressive_report(self):
        entry = proc(self.source, "RunAllChecks")
        for row, name in enumerate(("Excel", "Basic DLL", "Worksheet writer", "Mixed scalar",
                                    "Mixed row (1 x 4)", "Mixed column (4 x 1)",
                                    "Mixed rectangle (2 x 5)", "Worksheet DLL cleanup"), 2):
            self.assertIn(f'report.cells({row}, 1) = "{name}"', entry[:entry.index("For row")])
        ordered(entry, "For row = 2 To 9", 'report.cells(row, 2) = "NOT RUN"',
                "report.cells(row, 3) = AwaitingCheck", "Next row", "PublishReport report",
                "CheckExcel report", "#If Win64 Then", 'ThisWorkbook.Worksheets("Example")',
                "CheckWriter report", "CheckMixed report", "#Else", "For row = 3 To 8",
                '"NOT RUN", "Requires 64-bit Windows Excel."', "#End If")
        save = proc(self.source, "SaveResult")
        for assignment in ("report.cells(row, 2) = result", "report.cells(row, 3) = SingleLine(details)"):
            ordered(save, assignment, "PublishReport report")
        self.assertEqual(save.count("PublishReport report"), 1)
        self.assertEqual(self.source.count("Application.Goto"), 1)
        self.assertEqual(entry.count("Worksheet_Usage.FinishWorksheetChecks"), 1)
        ordered(entry, "CompleteChecks:", "Worksheet_Usage.FinishWorksheetChecks",
                "Application.Goto report.table")

    def test_basic_companion_path(self):
        basic = proc(self.source, "CheckBasic")
        ordered(basic, 'expectedPath = ThisWorkbook.Path & Application.PathSeparator & "NimBasic.dll"',
                'result = "FAIL"', "If VarType(sum) = vbDouble", 'sumText = "7"',
                "VarType(path) = vbString", "Len(Trim$(pathText)) > 0",
                'statusText = "DLL call completed."', "Len(callError) = 0",
                'StrComp(pathText, expectedPath, vbTextCompare) = 0 Then\n        result = "PASS"\n    End If')
        self.assertEqual(basic.count('result = "PASS"'), 1)
        ordered(basic, "If StrComp(pathText, expectedPath, vbTextCompare) <> 0 Then",
                '" | Expected DLL: " & expectedPath & " | Reported DLL: " & pathText', "End If",
                "SaveResult report, 3, result, details")

    def test_interruption(self):
        entry = proc(self.source, "RunAllChecks")
        ordered(entry, "On Error GoTo ChecksFailed", "CheckExcel report", "MarkPending:",
                "For row = 2 To 8", 'If report.cells(row, 2) = "NOT RUN" And report.cells(row, 3) = AwaitingCheck Then',
                "report.cells(row, 3) = SingleLine(details)", "End If", "Next row", "PublishReport report",
                "CompleteChecks:", "Worksheet_Usage.FinishWorksheetChecks")
        ordered(entry, "ChecksFailed:", 'details = "Checks interrupted | " & ErrorDetails(Err.Number, Err.Description)',
                "Resume MarkPending")
        self.assertNotIn("\n            report.cells(row, 2) =", entry.split("MarkPending:")[1].split("CompleteChecks:")[0])

    def test_report_write_error(self):
        entry = proc(self.source, "RunAllChecks")
        publish = proc(self.source, "PublishReport")
        ordered(publish, "On Error GoTo WriteFailed", 'ThisWorkbook.Worksheets("Example").Range("A1:C9")',
                "report.table.Value2 = report.cells", "Exit Sub", "WriteFailed:",
                "report.writeError = ErrorDetails(Err.Number, Err.Description)", "Set report.table = Nothing")
        self.assertNotIn("NumberFormat", self.source, "Publishing values must not require formatting permission")
        ordered(entry, "PublishReport report", "If report.table Is Nothing Then", "GoTo MarkPending",
                "End If", "CheckExcel report")
        ordered(entry, "On Error GoTo CleanupFailed", "Worksheet_Usage.FinishWorksheetChecks",
                "On Error GoTo 0", 'SaveResult report, 9, "PASS"', "SelectReport:",
                "If Len(report.writeError) > 0 Then", 'MsgBox "Could not write Example!A1:C9',
                "report.writeError", "report.cells(9, 2)", "report.cells(9, 3)", "vbCritical", "End If",
                "If Not report.table Is Nothing Then Application.Goto report.table")
        ordered(entry, "CleanupFailed:", 'SaveResult report, 9, "FAIL", ErrorDetails(Err.Number, Err.Description)',
                "Resume SelectReport")

    def test_basic_output_cleanup(self):
        basic = proc(self.source, "CheckBasic")
        clear = 'main.Range("C11:C13").ClearContents'
        self.assertEqual(self.source.count("ClearContents"), 2, "Clear only Basic's three output cells")
        ordered(basic, clear, "On Error GoTo CallFailed", "Basic_Movable.RunExample", "ReadOutputs:",
                "On Error GoTo Failed", 'main.Range("C11").Value2', 'main.Range("C12").Value2',
                'main.Range("C13").Value2', 'details = callError & "C11="', '" | C12=" & pathText',
                '" | C13=" & statusText', "RecordResult:", "On Error GoTo 0", "SaveResult report, 3, result, details",
                clear, "Exit Sub")
        ordered(basic, "CallFailed:", "callError = ErrorDetails(Err.Number, Err.Description)", "Resume ReadOutputs")
        ordered(basic, "\nFailed:", 'result = "FAIL"', "ErrorDetails(Err.Number, Err.Description)", "Resume RecordResult")
        ordered(basic, "On Error GoTo ClearFailed", clear, "ClearFailed:", 'SaveResult report, 3, "FAIL", details',
                '" | Clear C11:C13 | " & ErrorDetails(Err.Number, Err.Description)')


if __name__ == "__main__":
    unittest.main()
