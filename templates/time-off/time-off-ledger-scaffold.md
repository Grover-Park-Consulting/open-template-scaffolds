---
template: time-off-ledger-scaffold
title: Time Off Ledger — VBA Scaffold
domain: time-off
type: vba-scaffold
data_macro_functions: [TimeOffEntryCheck]
version: 0.9.0
status: review
status_fingerprint: "aa4f1895fb94"
implements: time-off-ledger-schema
requires_tables:
  - tlkpTimeOffCategory
  - tlkpEntryReason
  - tblEmployee
  - tblAccrualSchedule
  - tblTimeOffEntry
standards_layer:
  - error-handling
  - query-style
  - naming-conventions
  - design-principles
  - startup-conventions
target_module: modTimeOffRules, modTimeOffPosting
new_procedures:
  - CheckHook
  - ReadDb
  - ScalarValue
  - LockEmployee
  - TimeOffBalanceOn
  - TimeOffBalance
  - CompletedYears
  - AccrualHours
  - CountEarnedForPeriod
  - TimeOffEntryCheck
  - AppendEntry
  - PostOnePeriod
  - PostEarnedForPeriod
  - PostEarnedOnPurpose
  - PostDuePeriods
  - PostTimeTaken
  - CancelTimeOffEntry
  - ReplaceTimeOffEntry
platform_facts: [target-file, sql-insert-truncation, data-macro-rules.rules, data-macro-rules.existing, domain-function-transaction, row-lock-errors, recordset-append-crash, app-startup-autoexec.autoexec-build]
steps: [00-procedures, 01-open-and-confirm-tables, 02-rules-module, 03-posting-module, 04-checks]
warnings:
  - These procedures write real rows into the ledger, and the ledger is never edited or deleted once
    written, so a run that goes wrong cannot be undone by deleting what it wrote. A build against a
    database in real use is preceded by a backup copy of the file, and the developer is asked for one
    before anything is changed.
  - The function the Data Macro calls, TimeOffEntryCheck, and everything it calls must exist in the
    back end and in every front end. In a split database, two front ends holding different copies
    hold two people to different rules. Nothing keeps the copies in step, so a changed function has
    to be imported everywhere.
  - The checks, the lock and the replacement all depend on one rule about where a read comes from. A
    read that must see work a transaction has just done is made on the Database that transaction
    was begun on, never through a domain function. A build that breaks this compiles, runs, and
    returns a wrong answer without raising anything. See error-handling.md 4.2.
  - CheckHook is empty in the delivered database and only a check copy fills it in. Delivering it
    filled in would run test code on every posting.
  - Code writes ledger rows by SQL. This library does not support writing tblTimeOffEntry, or any
    table whose Data Macro calls code, through a DAO recordset (AddNew, Edit, Delete), because it was
    not safe in every case tested; and crashed Access when the macro's function used the database, as
    TimeOffEntryCheck does. A person typing into a form is not affected. Where the developer's own
    code writes the ledger through a recordset, tell them once that the route is not supported and
    the build cannot promise to work with it (query-style.md section 1).
related:
  - "time-off-ledger-outcome-first — the same ledger, produced by an open route in place of these skeletons. The promise is identical and each template says so. It carries the checks this one is validated against."
---

# Time Off Ledger — VBA Scaffold

**Status last determined:** 2026-12-02.

**Who reads this:** the AI assistant, building this alongside the developer who asked for it.

**If that developer is you:** this file holds the decisions already made on your behalf. You do not
have to read it to use the template.

## Intent

Realize the logic that `time-off-ledger-schema` defers to code: the checks a new entry must pass
(Business Rules 4 to 10), the balance (Rule 2), hours earned by length of service (Rule 3), and the
six ways entries get posted. This scaffold supplies the **procedure skeletons**: signatures,
recordset plumbing, control flow, the transaction and lock structure, and the error-handling frame.
It does not write the domain logic. Each procedure marks where that goes, sourced from the table
template's numbered Business Rules. House style is deferred to the standards layer.

Three layers, kept distinct throughout:

- **`[SCAFFOLD]`** — structure provided here.
- **`[STANDARDS]`** — house style, deferred to the standards layer.
- **`[BUSINESS LOGIC]`** — the domain rule you fill in, sourced from the table template's Business
  Rules.

**What this scaffold does not build.** The tables (`time-off-ledger-schema`), the Data Macro that
keeps a posted entry from changing and calls `TimeOffEntryCheck` (Business Rule 1 and the checks;
`time-off-ledger-outcome-first` states the routes and `templates/_materialization.md` has the
shape), and the open-time macro for posting. This is the VBA those pieces call.

## Prerequisites

| Object | Role |
|---|---|
| `time-off-ledger-schema` tables | The five tables the code runs against |
| A Data Macro on `tblTimeOffEntry` calling `TimeOffEntryCheck` | Where the checks run, on every route into the table |

**Where the database has no Data Macro on `tblTimeOffEntry`, ask before you present the design:** add
it to this build, as `time-off-ledger-outcome-first` step 3 builds it, or leave it out, in which case
nothing calls the checks and a posted entry can still be changed or deleted. Record the answer in the
design spec.

### Ask before building

**On the build route, where this is a database already in use, ask for a backup copy before changing
anything.** Two questions, in this order:

1. *"Is this a database you already use, or a new one you're trying this out on?"*
2. Where it is one they already use: *"Make a copy of the file before I start. Say when it's done and
   the build continues; say there's no copy and it stops."*

**Stop and build nothing if they say there is no copy.** A new database needs no copy. On the
handover route ask neither: you change nothing, and the handover method tells the developer to back up.

**On every route, ask whether the database already has an employee table.** Offer `Use mine`,
described as "The code reads the table you name; you add the hire-date, accrual-start and
inactive-date columns it needs", and `Create tblEmployee`, described as "A new minimal table from the
schema; you would then have two people tables". Preferred: `Use mine`. Do not infer it.

**One choice belongs to the developer and is never inferred:** when earned hours are posted. It is
item 7 under *Information and conditions you need to supply* in `time-off-ledger-outcome-first`.
Ask it as that template says.

### Where the code goes: it depends on how the database is built

**A single-file database.** Everything goes in that one file. There is nothing more to decide.

**A split database** (one file holding the tables, the back end, and a copy of a second file for
each person, the front end). Where the code goes follows from two facts:

- The Data Macro on `tblTimeOffEntry` calls `TimeOffEntryCheck`, and a Data Macro can call only a
  function that exists in the file where the change is made. So the rules code (the procedures up to
  and including `TimeOffEntryCheck`) must be in the back end.
- The posting procedures are called from whatever each person uses to post, so they go in each front
  end. They call the rules code, so each front end holds the rules code as well.

So the rules code is in the back end and in every front end, and the posting code is in the front
ends. Nothing keeps the copies in step: where the rules code changes, import it everywhere, or two
people are held to different rules.

## Standards Layer

- **Error handling** — the code carries its planned conditions (`error-handling.md` section 4: the
  transactions, refused writes, a second cancellation, and the 4.3 form for the function the Data
  Macro calls) and no handlers. Error handling and logging are added as separate steps when the
  developer chooses them (sections 3, 5 and 6), by each procedure's role in `00-procedures`. Nothing
  in a posting shows a dialog: the posting procedures answer with sentences.
- **Query style** — every `>>> ... per query-style.md <<<` marker is SQL written to the house query
  standard.
- **Naming** — procedure, variable and parameter names follow `naming-conventions.md`.
- **Design principles** — how these procedures divide is already settled here; a build that merges or
  splits them keeps every rule above.

**To the AI assistant: once the build is reported finished, and only then, mention each entry under
`related` in the front matter** (`_template-schema.md` §7.1), one line per entry, what it is and why.
This is not part of the build, never a gate, and never read before this point.

## Extra Options

*Named optional extensions, none of them filled in for an engagement.*

- **Role-based accrual, going below zero, a stored balance, date-range entries, holidays, carry-over
  and expiry**, all named in the schema's own *Extra Options*. This scaffold builds none of them.
  Each changes which procedures read or write what, and the outcome-first checks describe the base
  build only. Re-check every read against `error-handling.md` 4.2 if one is taken.
- **A schedule that posts by itself.** A Windows scheduled task opens the database, calls
  `PostDuePeriods`, and closes it. This scaffold builds what the task runs; the task is the
  developer's.

## Parked / future considerations (not in this design)

- **A procedure that finds the open-time macro and adds the posting to it** lives in
  `app-startup-scaffold` and `standards/startup-conventions.md`, not here.
