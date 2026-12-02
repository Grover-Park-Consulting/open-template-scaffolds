# Error Handling — OTS Default Standards Layer

**Who reads this:** the AI assistant, applying these rules to what it generates or a shop deciding
what to replace with their own.

If you are building something from a template, you don't need to read this file unless you are curious.

**Building from a template?** This file decides what happens when something goes wrong while the
code is running: which problems the code expects and answers itself, what you are told about the
rest, and what gets written down. Before the design, you are asked whether you want error handling
and error logging at all; this file is what those questions refer to.

[`README.md`](README.md) lists all the standards files if you want to see the others first.

> **This is the OTS default standards layer.** When you fork the library, replace this file with
> your own. Section 8 says what the templates need from a replacement.

**To the AI generating code:**

## 1. Scope

This standard covers every VBA procedure a template or a from-scratch design produces, in Microsoft
Access. SQL Server (T-SQL) error handling is outside it.

## 2. Two kinds of error

A database raises two kinds of error, and this standard treats them differently.

**Planned conditions.** An action that can predictably end more than one way: a save is accepted
or refused, a transaction commits or does not, two people insert the same row at once. You cannot
say which way a given run goes, but you can name the outcomes, and usually the error number, before
the code runs. These are not faults. They are the database's answer, and the template's process
plans for each one. **Every template carries its planned conditions, whatever the developer
chooses about error handling.**

**Error handling.** Everything else: an error nobody can name in advance. It is added to written
code in a separate step, only when the developer elects it (section 5), and logging is added in a
further step (section 6). **Template code carries no error handling of its own.**

**The test.** Before writing any trap, name the action and the error number it answers, and say
what the procedure does next. If you can do all three, it is a planned condition: write it as
section 4 shows. If you cannot name the number, or the only thing to do is report it, it is not
yours to trap: leave it for the error-handling step.

Plan only for the conditions the template's process has a response to. Do not try to name every
error an action could raise: whatever is not planned is error handling's.

## 3. The developer's choices

Ask these before the design, in this order, as panels. Record the answers in the build record and
in the database's settled block. A later build in the same database asks one question first:
*"Keep the same error-handling design?"*, showing what was recorded.

1. **Error handling in this build?**
   - `Yes` (preferred).
   - `No`. Say, in the question: *"Without it, an error nobody planned for stops the process and
     shows Access's own message, which can be hard to read. The errors the template plans for are
     still handled."* The build skips sections 5 and 6.
2. **Error logging?** (asked only after `Yes`)
   - `Yes`: every error that reaches a handler is written to a log table, and the person sees a
     reference to quote.
   - `No`: the person sees a message box only, and nothing is kept.
3. **Which logger?** (asked only after logging `Yes`)
   - Where the database has a logger of its own: `Keep yours` (preferred) or `Use ours`. Keeping
     theirs adopts it whole (section 6.1).
   - Where it has none: ours, built from `error-logging-schema` and `error-logging-scaffold` ahead of
     this build.
4. **Line numbers?** (asked only after error handling `Yes`)
   - `Yes`: the handler reports the line where the error happened.
   - `No`: no line numbers anywhere.

## 4. Planned conditions

Every planned condition uses one of the forms below. What the template does in response is its own;
how the condition is caught is not. The same forms apply whether the build is new or retrofits an
existing database.

Name each error number through the known-errors enum (4.5), so the trap reads as what it answers.

### 4.1 One statement that can be refused

Catch the error of the one statement, then decide. Pass on unchanged anything you did not plan for.

```vba
    Dim lngErr As Long, strErrSource As String, strErrDescription As String

    On Error Resume Next
    db.Execute strSQL, dbFailOnError
    lngErr = Err.Number: strErrSource = Err.Source: strErrDescription = Err.Description
    On Error GoTo 0
    Select Case lngErr
        Case 0
        Case DbErr.DuplicateKey
            ' the template's response: here, the other counter's row is used
        Case Else
            Err.Raise lngErr, strErrSource, strErrDescription
    End Select
```

- `On Error Resume Next` covers **one** statement and is switched off on the next line. Never let it
  span more.
- `On Error GoTo 0` is the line the error-handling step replaces with `On Error GoTo errHandler`.
- `Case Else` raises outside any handler, so it reaches this procedure's own error handler if one is
  added later, and the caller otherwise. Never drop it.
- Each trap answers its error at its statement only. The same number raised by another statement in
  the procedure is not planned there unless that statement has its own trap.

### 4.2 A transaction

Every write inside a transaction lands, or none does. A failure of any kind rolls back first, then
passes on unchanged.

```vba
    Dim booInTrans As Boolean
    Dim lngErr As Long, strErrSource As String, strErrDescription As String

    On Error GoTo RollBackAndPassOn
    ws.BeginTrans: booInTrans = True
    ' ... every write, through db taken from ws ...
    ws.CommitTrans: booInTrans = False
    On Error GoTo 0
    Exit Function          ' or continue

RollBackAndPassOn:
    lngErr = Err.Number: strErrSource = Err.Source: strErrDescription = Err.Description
    Resume PassOn
PassOn:
    On Error GoTo 0
    If booInTrans Then ws.Rollback: booInTrans = False
    Err.Raise lngErr, strErrSource, strErrDescription
```

- `Resume PassOn` leaves the trap before raising, so the raise is not swallowed by it.
- Take `db` from the same `Workspace` the transaction begins on, and read no domain function
  (`DLookup`, `DSum`, `DCount`) inside the transaction: it cannot see the transaction's writes.
- A planned condition inside the transaction (4.1) is handled where it occurs; only what it passes
  on reaches the rollback.

### 4.3 Code a Data Macro calls

A Data Macro calls the function inside someone's save. **It returns `""` to let the save go on, or
one sentence to refuse it, and never raises.** The macro raises the sentence with `RaiseError`.
Because a raise inside a save is never acceptable, this is the one planned condition that catches
every error:

```vba
Public Function CheckEntry(ByVal lngEntryID As Long) As String
    Const ProcName As String = "CheckEntry"
    Dim strRefusal As String

    On Error GoTo NotChecked
    ' ... each rule that fails sets strRefusal to its sentence and goes to Done
Done:
    CheckEntry = strRefusal
    Exit Function

NotChecked:
    strRefusal = "Not saved: the entry could not be checked (" & Err.Description & ")."
    Resume Done
End Function
```

- **Assign the function's return in one place, `Done:`, from `strRefusal`.** Never assign it in the
  trap: `Done:` would overwrite it, and the save would go through.
- Without error handling the sentence carries the engine's own description; that is the plain
  message the developer accepted by declining error handling. The logging step (section 6) adds a
  quiet log call to `NotChecked` and a reference to the sentence.
- Code may call the same function and receive the sentence; that is harmless. `validate` checks every
  function a template's Data Macro documents call against this form.

### 4.4 A refused save reaching code

Where code writes to a table whose Data Macro can refuse the write, the refusal arrives as
`DbErr.DataMacroRefusal` carrying the macro's sentence. Plan for it with 4.1, and hand the sentence
on as the template's response says, unchanged.

### 4.5 The known-errors enum

Name every planned error number through a member of [`known-errors.md`](known-errors.md). A build
writes a `Public Enum DbErr` into the developer's database holding only the members its planned
conditions use; where the database already has such an enum, adopt it whole and add only what it
lacks. A template that plans for a number not yet listed adds the entry there.

## 5. The error-handling step

Run it after the template's code is written, when the developer chose error handling. It adds to
the code; it changes no planned condition. A retrofit runs the same step over existing code.

### 5.1 Decide each procedure's role

Ask in order; the first that fits is the role.

1. **Logger:** it is the logger, or code the logger calls. *Leave it alone; the logger has its own
   handling.*
2. **Called by a Data Macro:** it already has the 4.3 form. *Leave it; the logging step adds to it.*
3. **Answer:** its return value already says that it could not tell (`False`, `""`, `0`), the caller
   acts on that, and nothing it opened outlives it. *Answering handler.*
4. **Step:** something acts on its outcome, and its return value cannot say that it failed.
   *Propagating handler; none at all if it opens nothing to release.*
5. **Entry point:** everything else (a button, an event, a procedure the developer runs).
   *Reporting handler.*

State each procedure's role and handler in the design spec.

### 5.2 What the step changes in each procedure that gets a handler

1. Add `On Error GoTo errHandler` as the first executable line.
2. Replace every `On Error GoTo 0` that closes a planned trap (4.1, 4.2) with
   `On Error GoTo errHandler`.
3. Add the `Cleanup:` block, releasing what the procedure opened, and the handler, at the end.
   `On Error Resume Next` is allowed at the top of `Cleanup:`, so releasing can never raise.
4. Add `Const ProcName` and, once per module where the module doesn't already have one,
   `Private Const ModuleName`.

### 5.3 The handlers

**Reporting** (entry point):

```vba
Cleanup:
    On Error Resume Next
    ' release what was opened
    Exit Sub

errHandler:
    ' [STANDARDS - error-handling.md] reporting handler
    MsgBox "This could not be finished, because of a problem the program did not expect." & _
           vbCrLf & vbCrLf & _
           "If it happens again, show this to whoever looks after this database:" & vbCrLf & _
           Err.Description & " (error " & Err.Number & ", " & ModuleName & "." & ProcName & _
           ", line " & Erl & ")", _
           vbExclamation, "Something went wrong"
    Resume Cleanup
    Resume
```

- The person reads the first sentence; the details are for whoever supports the database. Say what
  did not finish where the procedure knows it (*"The stocktake could not be opened..."*).
- Without line numbers, drop `", line " & Erl &`.
- A plain message box only: no custom forms, fonts or colours.

**Propagating** (step):

```vba
errHandler:
    ' [STANDARDS - error-handling.md] propagating handler
    lngErr = Err.Number: strErrSource = Err.Source: strErrDescription = Err.Description
    Resume PassOn
PassOn:
    On Error GoTo 0
    ' release what was opened
    Err.Raise lngErr, ModuleName & "." & ProcName & "->" & strErrSource, strErrDescription
```

**Answering** (answer):

```vba
errHandler:
    ' [STANDARDS - error-handling.md] answering handler
    IsReachable = False        ' the value that already means "could not tell"
    Resume Cleanup
```

### 5.4 Line numbers (when chosen)

Number only procedures whose handler reports, by message box or to the log, and the logger. Number
the statements that can fail, never a declaration. Read `Erl` on the handler's first statement.

### 5.5 Raising an error on purpose

- Stops (the code cannot go on): `vbObjectError + 513` to `+ 999`.
- Refusals the template states itself (*"no more than 40 hours"*): `vbObjectError + 1000` to `+ 1999`.
- Each number is a `Private Const` named for the condition; the source is
  `ModuleName & "." & ProcName`.

## 6. The logging step

Run it after the error-handling step, when the developer chose logging. It changes only what the
error-handling step added, and the trap in each function a Data Macro calls (4.3).

### 6.1 Which logger

- **The developer's own** (preferred where one exists): adopt it whole. Call it by its own name, with
  its own arguments, mapped from `ModuleName`, `ProcName`, `Erl` and the error. Where it shows its own
  message, do not show ours as well. Where it returns no reference, keep the details in our message.
  Rename nothing of theirs; rename ours to match.
- **Ours:** built from `error-logging-schema` and `error-logging-scaffold` before this step.
  `LogError(strModule, strProcedure, lngLine, Optional booShow As Boolean = True) As Long` writes
  one row by a parameterised `INSERT` and returns its reference. It writes through its own
  workspace, so the row is kept when the save or transaction it was called inside is refused or
  rolled back; a row written through `CurrentDb` would go with it.

### 6.2 What the step changes

| Where | Change |
|---|---|
| Reporting handler | Log quietly, then show the message with the reference in place of the details |
| Answering handler | Log quietly; the answer is unchanged |
| Function a Data Macro calls (4.3) | Log quietly in `NotChecked`; the sentence carries the reference |
| Propagating handler | Nothing: the error is logged once, where it is reported |

Where the developer's own logger writes through `CurrentDb`, a 4.3 trap's row is lost when code's
save is refused or rolled back. Say so once when adopting it; their logger is still taken whole.

```vba
errHandler:
    ' [STANDARDS - error-handling.md] reporting handler, logged
    lngRef = LogError(ModuleName, ProcName, Erl, booShow:=False)
    MsgBox "This could not be finished, because of a problem the program did not expect." & _
           vbCrLf & vbCrLf & "If it happens again, quote reference " & lngRef & _
           " to whoever looks after this database.", vbExclamation, "Something went wrong"
    Resume Cleanup
    Resume
```

### 6.3 The logger itself

The logger never raises and never calls itself. Where it cannot write its row, it writes to a text
file beside the database, and where it cannot do that, it gives up silently. Ours does this already;
a developer's own logger is taken as it is.

## 7. Validation

Error handling carries its own checks: traced behaviour and layout (7.1, 7.2) on every template
and on the code a run writes, the build's own reading (7.3), and proofs on a check copy (7.4).

### 7.1 Behaviour, traced

`validate` (on template code) and the `check_vba` tool (on code a run writes) trace every procedure
with an error at each statement that can raise one, planned and unplanned, and judge where it goes.
A form other than section 4's passes when it behaves the same.

| Code | Every error at every statement |
|---|---|
| B1 | **Disappears nowhere.** An unplanned error ends in a raise to the caller, or in a handler the error-handling step added |
| B2 | **Leaves as itself.** An error passed on keeps its number |
| B3 | **Is answered where it was planned.** A planned case answers only the statement its trap covers |
| B4 | **Never escapes a function a Data Macro calls.** It returns a value on every fault, never raises, and a refusal function returns a non-empty sentence |
| B5 | **Leaves no transaction open.** Every fault path after `BeginTrans` rolls back first |
| B6 | **Does not loop.** No handler retries the failing statement with a bare `Resume` |

Code the tracer cannot follow is reported as B0, never passed. Keep generated code within what it
follows: no `GoSub`, no `Resume` outside a handler.

### 7.2 Layout

| Code | Rule |
|---|---|
| L1 | A planned case names its error through a `DbErr` member listed in `known-errors.md`; no bare number |
| L2 | Template code carries no error handler, logger call or error message box of its own |
| L3 | A deliberate raise uses a named constant in the stop (513–999) or refusal (1000–1999) range |
| L4 | **`GoSub` is never used**, for error handling or anything else. A developer's own code is theirs |
| L5 | **Rows are written by SQL**, never by a DAO recordset's `AddNew`, `Edit` or `Delete` (`query-style.md` section 1) |

A template names the functions its Data Macros call in its front matter (`data_macro_functions`),
and a template about error handling itself sets `error_handling_template: true`, which exempts it
from everything here but L4 and L5.

### 7.3 The build, on the code it writes

Run `check_vba` over every file before handing it over, naming the functions a Data Macro calls,
and fix what it finds. Then read every procedure:

1. Its role (5.1) is stated in the design spec, and its handler matches the role.
2. Every handler sits behind a `Cleanup:` that releases what the procedure opened.
3. Where logging was chosen, every error is logged once: in a reporting or answering handler or a 4.3
   trap, never in a propagating one.
4. Line numbers appear only where chosen, and only where a handler reports.

### 7.4 The proofs, on a check copy

The method adds these to every template's checklist; no template writes its own.

- **Each planned condition:** provoke it (insert the duplicate, leave the required field empty) and
  see the template's response. Then provoke a different error at the same statement and see it
  passed on.
- **A step's fault:** add `Err.Raise vbObjectError + 513` as the first line of one step, run the entry
  point, remove the line. One message; one log row where logging was chosen; nothing left open.
- **A Data Macro's function failing:** force a fault in it and save a row through a form. The save is
  refused, the sentence shows, the record stays on screen unsaved.

## 8. Replacing this standard

**To a shop replacing this file with its own:** the templates depend on three things here, and your
standard must keep them, in your own words and names:

1. Template code traps only the conditions it plans for, and passes on unchanged everything else.
2. Template code carries no error handling of its own; it is added after the code is written.
3. A function a Data Macro calls returns a sentence to refuse a save, and never raises.

Everything else is yours: the choices you ask, the handlers, the logger, the messages, the line
numbers. Where you change the forms in section 4, change the checks in 7.1 and 7.2 with them.

**To the AI generating code,** from here on.

## 9. What this rests on in Access

Each fact below is relied on above. Unverified facts are confirmed before this standard is frozen.

| Fact | Used in | Status |
|---|---|---|
| A sentence a Data Macro raises with `RaiseError` reaches code as error 3939 carrying that sentence; the macro's own number is not passed on | 4.4 | Verified 2026-12-02 |
| With no error handling, a fault inside a function a Data Macro calls still leaves the save refused and the record unsaved; VBA stops on its own run-time error message | 4.3, 3 | Verified 2026-12-02 |
| The numbers in `known-errors.md` | 4.5 | Verified where its Verified column says so |
| `Err.Raise` after `Resume` to a label, outside the handler, reaches the procedure's own `errHandler` when one is active | 4.1, 4.2, 5.2 | Verified 2026-12-02 |
| A log row written through its own workspace from inside a Data Macro's save is kept when the save is refused or rolled back, for saves by SQL and by bound form; through `CurrentDb` it is lost when code's SQL save is refused | 6.1, 6.2 | Verified 2026-12-02 |
| Code that writes through a DAO recordset to a table whose Data Macro calls VBA that uses the database can crash Access | 7.2 (L5) | Verified 2026-12-02 |
| A bound form shows Access's own dialog for a Data Macro refusal, and its Error event can replace the wording | 4.3 | Verified 2026-12-02 |
| `Erl` returns the last numbered line that ran, and 0 where none is numbered | 5.4 | Known (documented VBA behaviour) |
