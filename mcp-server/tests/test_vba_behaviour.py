"""Behaviour checks for VBA error handling (vba_behaviour.py)."""
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import vba_behaviour as vb  # noqa: E402

MEMBERS = {"DuplicateKey": 3022, "RequiredValue": 3314}


def check(code, template_mode=True, dm=()):
    return vb.check_code(code, template_mode=template_mode, data_macro_functions=dm, members=MEMBERS)


def codes(found):
    return sorted({f.split(":")[0] for f in found})


ONE_STATEMENT = """
Private Sub AddLine(ByVal strSQL As String)
    Dim lngErr As Long, strErrSource As String, strErrDescription As String
    Set db = CurrentDb
    On Error Resume Next
    db.Execute strSQL, dbFailOnError
    lngErr = Err.Number: strErrSource = Err.Source: strErrDescription = Err.Description
    On Error GoTo 0
    Select Case lngErr
        Case 0
        Case DbErr.DuplicateKey
            UseOtherRow
        Case Else
            Err.Raise lngErr, strErrSource, strErrDescription
    End Select
    DoMore
End Sub
"""

TRANSACTION = """
Public Function PostAll() As Boolean
    Dim booInTrans As Boolean
    Dim lngErr As Long, strErrSource As String, strErrDescription As String
    On Error GoTo RollBackAndPassOn
    ws.BeginTrans: booInTrans = True
    db.Execute "UPDATE t SET x = 1", dbFailOnError
    ws.CommitTrans: booInTrans = False
    On Error GoTo 0
    PostAll = True
    Exit Function

RollBackAndPassOn:
    lngErr = Err.Number: strErrSource = Err.Source: strErrDescription = Err.Description
    Resume PassOn
PassOn:
    On Error GoTo 0
    If booInTrans Then ws.Rollback: booInTrans = False
    Err.Raise lngErr, strErrSource, strErrDescription
End Function
"""

DATA_MACRO_GOOD = """
Public Function CheckEntry(ByVal lngEntryID As Long) As String
    Const ProcName As String = "CheckEntry"
    Dim strRefusal As String
    On Error GoTo NotChecked
    If ReadHours(lngEntryID) > 40 Then strRefusal = "Not saved: more than 40 hours.": GoTo Done
Done:
    CheckEntry = strRefusal
    Exit Function

NotChecked:
    strRefusal = "Not saved: the entry could not be checked (" & Err.Description & ")."
    Resume Done
End Function
"""

# the 2026-11-27 time-off defect: Cleanup overwrites the refusal with ""
DATA_MACRO_FAILS_OPEN = """
Public Function CheckEntry(ByVal lngEntryID As Long) As String
    Dim strMsg As String
    On Error GoTo NotChecked
    If ReadHours(lngEntryID) > 40 Then strMsg = "Not saved: more than 40 hours."
Cleanup:
    CheckEntry = strMsg
    Exit Function
NotChecked:
    CheckEntry = "Not saved: the entry could not be checked."
    Resume Cleanup
End Function
"""


class TestPlannedConditions(unittest.TestCase):
    def test_one_statement_form_passes(self):
        self.assertEqual(check(ONE_STATEMENT), [])

    def test_missing_case_else_swallows_the_error(self):
        code = ONE_STATEMENT.replace("        Case Else\n            Err.Raise lngErr, strErrSource, strErrDescription\n", "")
        self.assertIn("B1", codes(check(code)))

    def test_resume_next_left_on_swallows_later_errors(self):
        code = ONE_STATEMENT.replace("    On Error GoTo 0\n", "")
        self.assertIn("B1", codes(check(code)))

    def test_trap_spanning_two_statements_answers_the_wrong_one(self):
        code = ONE_STATEMENT.replace("    db.Execute strSQL, dbFailOnError\n",
                                     "    PrepareRow\n    db.Execute strSQL, dbFailOnError\n")
        self.assertIn("B3", codes(check(code)))

    def test_handler_answering_planned_error_from_anywhere(self):
        code = """
Private Sub AddLine()
    On Error GoTo Trap
    PrepareRow
    db.Execute "INSERT", dbFailOnError
    Exit Sub
Trap:
    Select Case Err.Number
        Case DbErr.DuplicateKey
            Resume Next
        Case Else
            Err.Raise Err.Number, Err.Source, Err.Description
    End Select
End Sub
"""
        self.assertIn("B3", codes(check(code)))

    def test_transaction_form_passes(self):
        self.assertEqual(check(TRANSACTION), [])

    def test_transaction_without_rollback_is_caught(self):
        code = TRANSACTION.replace("    If booInTrans Then ws.Rollback: booInTrans = False\n", "")
        self.assertIn("B5", codes(check(code)))

    def test_passing_on_a_different_error_is_caught(self):
        code = ONE_STATEMENT.replace("Err.Raise lngErr, strErrSource", "Err.Raise 5, strErrSource")
        self.assertIn("B2", codes(check(code)))


class TestDataMacroFunctions(unittest.TestCase):
    def test_good_form_passes(self):
        self.assertEqual(check(DATA_MACRO_GOOD, dm=["CheckEntry"]), [])

    def test_the_time_off_defect_is_caught(self):
        found = check(DATA_MACRO_FAILS_OPEN, dm=["CheckEntry"])
        self.assertIn("B4", codes(found))
        self.assertTrue(any("save would go through" in f for f in found))

    def test_raising_out_of_it_is_caught(self):
        code = DATA_MACRO_GOOD.replace("    On Error GoTo NotChecked\n", "")
        self.assertIn("B4", codes(check(code, dm=["CheckEntry"])))


class TestHandlersAndLayout(unittest.TestCase):
    REPORTING = """
Public Sub cmdPost_Click()
    Const ProcName As String = "cmdPost_Click"
    On Error GoTo errHandler
    PostAll
Cleanup:
    On Error Resume Next
    rst.Close
    Exit Sub
errHandler:
    MsgBox "This could not be finished." & Err.Description, vbExclamation
    Resume Cleanup
    Resume
End Sub
"""

    def test_reporting_handler_passes_in_output_mode(self):
        self.assertEqual(check(self.REPORTING, template_mode=False), [])

    def test_template_code_carries_no_handler(self):
        self.assertIn("L2", codes(check(self.REPORTING, template_mode=True)))

    def test_bare_resume_after_a_fault_is_caught(self):
        code = self.REPORTING.replace("    Resume Cleanup\n    Resume\n", "    Resume\n")
        self.assertIn("B6", codes(check(code, template_mode=False)))

    def test_gosub_is_refused(self):
        code = "Private Sub X()\n    GoSub Y\nY:\n    Return\nEnd Sub\n"
        self.assertIn("L4", codes(check(code)))

    def test_recordset_write_is_refused(self):
        for line in ("rs.AddNew", "rs.Edit", "rs.Delete", "    .AddNew", "rs.Edit: rs!X = 1"):
            code = f"Private Sub X()\n    {line}\nEnd Sub\n"
            self.assertIn("L5", codes(check(code)), line)
        for line in ('db.TableDefs.Delete "tblX"', 'fso.DeleteFile "x"', "rs.MoveNext"):
            code = f"Private Sub X()\n    {line}\nEnd Sub\n"
            self.assertNotIn("L5", codes(check(code)), line)

    def test_bare_number_and_unknown_member(self):
        code = ONE_STATEMENT.replace("Case DbErr.DuplicateKey", "Case 3022")
        self.assertIn("L1", codes(check(code)))
        code = ONE_STATEMENT.replace("DbErr.DuplicateKey", "DbErr.NoSuchThing")
        self.assertIn("L1", codes(check(code)))

    def test_raise_ranges(self):
        self.assertIn("L3", codes(check("Private Sub X()\n    Err.Raise vbObjectError + 600, \"x\", \"y\"\nEnd Sub\n")))
        self.assertIn("L3", codes(check("Private Const ErrX As Long = vbObjectError + 2500\n")))
        self.assertEqual(check("Private Const ErrX As Long = vbObjectError + 600\n"), [])


if __name__ == "__main__":
    unittest.main()
