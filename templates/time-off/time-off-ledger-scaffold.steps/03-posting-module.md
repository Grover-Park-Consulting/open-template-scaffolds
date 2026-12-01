---
step: 03-posting-module
title: Write and import the posting module, modTimeOffPosting
platform_facts: [mcp-module-import, mcp-line-numbers, sql-insert-truncation, recordset-append-crash, domain-function-transaction]
---

**Who reads this:** the AI assistant, carrying out this step of the build.

## Procedures: the posting module

As in step 2, the code carries its planned conditions and no error handling of its own. Two forms
recur, both shown in full in `PostOnePeriod`:

- **The transaction** (`error-handling.md` 4.2). Every posting writes inside one, and its pass-on
  block also clears `dbTxn` and `booReplacing`: left set, they would send the Data Macro's next
  check through a transaction that no longer exists.
- **A refused write** (4.1 and 4.4). Each `AppendEntry` call is trapped for
  `DbErr.DataMacroRefusal`: the transaction is rolled back and the table's own sentence is the
  answer, after "Not posted:", "Not cancelled:" or "Not replaced:". Anything else passes on.

Every public procedure here answers with a sentence and shows no dialog: nothing in a posting may
interrupt a person. The module's planned error numbers are `DbErr.DataMacroRefusal` and
`DbErr.DuplicateKey` (`known-errors.md`); write the `DbErr` enum holding them, or add them to the
database's own, before this module is imported.

**The module header, `modTimeOffPosting`**

```vba
Option Compare Database
Option Explicit

' [STANDARDS - error-handling.md 5.5] This module's own name: the source of the stop it raises.
Private Const ModuleName As String = "modTimeOffPosting"
Private Const NoteMax As Long = 255     ' the width of TimeOffEntryNote
' [STANDARDS - error-handling.md 5.5] A stop (the code cannot go on): a note too long reached
'            AppendEntry. Each public procedure refuses an over-long note with a sentence before
'            anything is written, so this is raised only where that was missed.
Private Const ErrNoteTooLong As Long = vbObjectError + 513
```

### AppendEntry — `Private Function` → `Long`

```vba
Private Function AppendEntry(ByVal db As DAO.Database, ByVal lngEmp As Long, ByVal lngCat As Long, _
                             ByVal strReason As String, ByVal dtDate As Date, ByVal dblHours As Double, _
                             ByVal vPeriod As Variant, ByVal vCorrects As Variant, _
                             ByVal vReplaces As Variant, ByVal strNote As String) As Long
    ' [SCAFFOLD] Appends one entry and returns its TimeOffEntryID. Raises whatever the table or its
    '            Data Macro raises; the caller decides what that means.
    '            Written by a parameterised SQL INSERT on db, never a recordset append: a recordset
    '            append from code crashed Access while the Data Macro's function read through
    '            CurrentDb (_materialization.md, "A recordset append from code can crash Access...").
    '            Parameters carry every value, so an apostrophe in a note needs no quoting.
    Dim qd As DAO.QueryDef

    ' >>> If strNote is longer than the size of TimeOffEntryNote read from db.TableDefs, raise
    '     ErrNoteTooLong with a sentence naming the limit and ModuleName & ".AppendEntry" as its
    '     source (error-handling.md 5.5). CreateQueryDef("", a PARAMETERS ...
    '     INSERT INTO tblTimeOffEntry statement) on db; set every parameter, Null for the optional
    '     ones not given; Execute dbFailOnError; read the new key with SELECT @@IDENTITY on the same
    '     db; close the QueryDef <<<
End Function
```

### PostOnePeriod — `Private Function` → `Long`

```vba
Private Function PostOnePeriod(ByVal lngEmp As Long, ByVal lngCat As Long, ByVal dtPeriod As Date, _
                               ByVal booOnPurpose As Boolean, ByVal strNote As String, _
                               ByRef strMsg As String) As Long
    ' [SCAFFOLD] Posts the hours earned for one period. Returns 1 = posted, 2 = already there,
    '            3 = could not be posted (strMsg says why). Business Rule 4.
    '            The employee's lock is taken before the "already there?" look and held until the
    '            entry is written, so two runs reaching one period take turns and the second finds
    '            the first one's entry. Neither reports an error.
    Dim ws         As DAO.Workspace
    Dim db         As DAO.Database
    Dim booInTrans As Boolean
    Dim dblHours   As Double
    Dim strWhy     As String
    Dim lngResult  As Long
    Dim lngNewID   As Long
    Dim lngErr            As Long
    Dim strErrSource      As String
    Dim strErrDescription As String

    ' [STANDARDS - error-handling.md 4.2] db from the same Workspace as BeginTrans.
    Set ws = DBEngine.Workspaces(0)
    Set db = ws.Databases(0)

    On Error GoTo RollBackAndPassOn
    ws.BeginTrans: booInTrans = True
    Set dbTxn = db                    ' the checks the macro runs read through this transaction
    LockEmployee db, lngEmp

    ' [BUSINESS LOGIC #4] Unless booOnPurpose, where CountEarnedForPeriod is above zero: lngResult = 2 and
    '            strMsg says the employee already has hours for the period, and that a cancelled entry
    '            counts. booOnPurpose skips this look; the table's own check still refuses a second
    '            ACTIVE entry.
    ' [BUSINESS LOGIC #3] Otherwise dblHours = AccrualHours(...). Where it is 0: lngResult = 3 and strMsg
    '            says why, and that nothing was posted for it.
    ' >>> those two branches; the write below runs only where neither applied <<<

    ' [BUSINESS LOGIC #4] AppendEntry an Earned entry (EntryDate and AccrualPeriodStart both the
    '            period's first day); lngResult = 1; strMsg says how many hours, for whom, which
    '            period, and the new entry's number.
    ' [STANDARDS - error-handling.md 4.1, 4.4] planned condition: the Data Macro refuses the entry.
    On Error Resume Next
    lngNewID = AppendEntry(db, lngEmp, lngCat, "Earned", dtPeriod, dblHours, dtPeriod, Null, Null, strNote)
    lngErr = Err.Number: strErrSource = Err.Source: strErrDescription = Err.Description
    On Error GoTo RollBackAndPassOn
    Select Case lngErr
        Case 0
            lngResult = 1
            ' >>> strMsg = the posted sentence <<<
        Case DbErr.DataMacroRefusal
            ws.Rollback: booInTrans = False
            lngResult = 3
            strMsg = "Not posted: " & strErrDescription
        Case Else
            Err.Raise lngErr, strErrSource, strErrDescription
    End Select

    If booInTrans Then ws.CommitTrans: booInTrans = False
    On Error GoTo 0
    Set dbTxn = Nothing
    PostOnePeriod = lngResult
    Exit Function

RollBackAndPassOn:
    lngErr = Err.Number: strErrSource = Err.Source: strErrDescription = Err.Description
    Resume PassOn
PassOn:
    On Error GoTo 0
    If booInTrans Then ws.Rollback: booInTrans = False
    Set dbTxn = Nothing
    Err.Raise lngErr, strErrSource, strErrDescription
End Function
```

### PostEarnedForPeriod — `Public Function` → `String`

```vba
Public Function PostEarnedForPeriod(ByVal lngEmp As Long, ByVal lngCat As Long, ByVal dtPeriodStart As Date, _
                                    Optional ByVal strNote As String = "") As String
    ' [SCAFFOLD] Posts the hours earned for one period; a period that already has an Earned entry,
    '            cancelled or not, is left alone. A note longer than NoteMax is refused here, with
    '            a sentence, before anything is written. Calls PostOnePeriod with booOnPurpose False;
    '            where it answers 2 the sentence begins "Nothing posted:". No dialog.
    ' >>> body <<<
End Function
```

### PostEarnedOnPurpose — `Public Function` → `String`

```vba
Public Function PostEarnedOnPurpose(ByVal lngEmp As Long, ByVal lngCat As Long, ByVal dtPeriodStart As Date, _
                                    Optional ByVal strNote As String = "") As String
    ' [SCAFFOLD] How a person gives hours that a Correction took away (Business Rule 4). Calls
    '            PostOnePeriod with booOnPurpose True. The table still refuses a second active entry.
    ' >>> body, as PostEarnedForPeriod <<<
End Function
```

### PostDuePeriods — `Public Function` → `String`

```vba
Public Function PostDuePeriods(Optional ByVal lngEmp As Long = 0) As String
    ' [SCAFFOLD] Posts every accrual period that is due, for one employee (lngEmp) or all of them, and
    '            answers with one sentence: how many it posted, how many were already there, how many
    '            it could not post, and the first it could not post with its reason. A period it
    '            could not post is never skipped without being counted.
    Dim db     As DAO.Database
    Dim rstE    As DAO.Recordset
    Dim rstC    As DAO.Recordset
    Dim lngPosted As Long, lngThere As Long, lngFailed As Long
    Dim strFirst As String

    Set db = CurrentDb         ' [SCAFFOLD] Reads only the employee and category lists. Each period is
                               '            posted by PostOnePeriod in a transaction of its own, so
                               '            nothing here needs a transaction's view.

    ' [BUSINESS LOGIC #4] For each employee (or the one asked for) and each category, walk the periods
    '            from HireDate in blocks of AccrualPeriodMonths, computing each period's start from
    '            HireDate by whole blocks (never by adding to the previous start, which drifts at
    '            month ends). A period is DUE when it has started (on or before today), is on or
    '            after the employee's AccrualStartDate (HireDate where that is empty), and starts no
    '            later than the InactiveDate where there is one. Call PostOnePeriod for each due
    '            period and count the three outcomes. Put an upper limit on the walk so a bad
    '            AccrualPeriodMonths cannot loop forever.
    ' >>> the two loops, per query-style.md; close both recordsets <<<
End Function
```

### PostTimeTaken — `Public Function` → `String`

```vba
Public Function PostTimeTaken(ByVal lngEmp As Long, ByVal lngCat As Long, ByVal dtDate As Date, _
                              ByVal dblHours As Double) As String
    ' [SCAFFOLD] Records time taken for one day. dblHours is the amount taken, positive; it is stored
    '            negative. The checks (balance, one kind of time off per day, inactive date) run in
    '            the Data Macro, not here. Hours of zero or less are refused with a sentence before
    '            anything is written. The answer names the hours, category, employee, day, entry
    '            number and the balance now.
    ' >>> PostOnePeriod's frame: the transaction (4.2) with dbTxn set after BeginTrans and cleared on
    '     every path; LockEmployee first; AppendEntry a Taken entry in the 4.1 form, where
    '     DbErr.DataMacroRefusal rolls back and answers "Not posted: " & the table's sentence;
    '     CommitTrans <<<
End Function
```

### CancelTimeOffEntry — `Public Function` → `String`

```vba
Public Function CancelTimeOffEntry(ByVal lngEntryID As Long, ByVal strNote As String) As String
    ' [SCAFFOLD] Cancels one entry with a Correction of equal and opposite hours. The entry cancelled
    '            is left exactly as it was. A Correction of hours earned needs a note, and the
    '            Data Macro refuses one without. A note longer than NoteMax is refused with a
    '            sentence before anything is written.
    ' [BUSINESS LOGIC #7] Read the entry's employee, category, date and hours first (a snapshot
    '            recordset, before the transaction); where it does not exist, say so.
    ' >>> PostOnePeriod's frame: the transaction (4.2), dbTxn, LockEmployee, then AppendEntry a
    '     Correction on the entry's own date with the opposite hours, naming the entry, in the 4.1
    '     form with two planned cases, each rolling back first:
    '       DbErr.DuplicateKey: the table's unique index on the corrected entry refused a second
    '         cancellation; answer "Not cancelled: this entry has already been cancelled."
    '       DbErr.DataMacroRefusal: answer "Not cancelled: " & the table's sentence.
    '     CommitTrans; the answer gives the new balance <<<
End Function
```

### ReplaceTimeOffEntry — `Public Function` → `String`

```vba
Public Function ReplaceTimeOffEntry(ByVal lngEntryID As Long, ByVal dblNewHours As Double, _
                                    Optional ByVal dtNewDate As Date = 0, _
                                    Optional ByVal strNote As String = "") As String
    ' [SCAFFOLD] Replaces a wrong Earned or Taken entry: the corrected entry first, naming the one it
    '            replaces, then the Correction that cancels the wrong one, the two together or not
    '            at all (Business Rule 10). dblNewHours is positive. An Earned replacement covers the
    '            same period; a Taken replacement may move to dtNewDate. The note is required where
    '            hours earned are replaced.
    Dim ws         As DAO.Workspace
    Dim db         As DAO.Database
    Dim booInTrans As Boolean
    Dim lngEmp     As Long
    Dim lngErr            As Long
    Dim strErrSource      As String
    Dim strErrDescription As String

    ' [BUSINESS LOGIC #10] Before the transaction: read the entry (snapshot) into lngEmp and the rest;
    '            refuse, with a sentence, one that does not exist, is not Earned or Taken, or (Earned)
    '            comes with no note, a note longer than NoteMax, or corrected hours of zero or less.
    Set ws = DBEngine.Workspaces(0)
    Set db = ws.Databases(0)

    On Error GoTo RollBackAndPassOn
    ws.BeginTrans: booInTrans = True
    Set dbTxn = db
    LockEmployee db, lngEmp               ' held across BOTH writes, not released between them
    booReplacing = True                  ' tells TimeOffEntryCheck a replacement is allowed

    ' [BUSINESS LOGIC #10] AppendEntry the corrected entry (naming lngEntryID in the replaced column).
    CheckHook "betweenHalves"           ' [SCAFFOLD] a check copy places a competing row here
    ' [BUSINESS LOGIC #10,#7] AppendEntry the Correction that cancels lngEntryID: on the old entry's
    '            date, with the old hours reversed, and a note (the person's, or one saying which
    '            entry replaced it).
    ' [SCAFFOLD] The Data Macro judges the Correction here, and must SEE the corrected entry written
    '            a moment ago. It reads through dbTxn, which is why dbTxn is set above.
    ' >>> each AppendEntry in the 4.1 form, as PostOnePeriod: DbErr.DataMacroRefusal at either one
    '     rolls back BOTH, so the corrected entry is not left behind, clears dbTxn and booReplacing,
    '     and answers "Not replaced: " & the table's sentence and that the ledger holds what it held
    '     before. A refusal for time taken that the corrected hours no longer cover is that sentence. <<<

    ws.CommitTrans: booInTrans = False
    On Error GoTo 0
    booReplacing = False
    Set dbTxn = Nothing
    Exit Function

RollBackAndPassOn:
    lngErr = Err.Number: strErrSource = Err.Source: strErrDescription = Err.Description
    Resume PassOn
PassOn:
    On Error GoTo 0
    If booInTrans Then ws.Rollback: booInTrans = False
    booReplacing = False                 ' cleared on every path, including failure
    Set dbTxn = Nothing
    Err.Raise lngErr, strErrSource, strErrDescription
End Function
```
