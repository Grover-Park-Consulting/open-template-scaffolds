---
step: 00-procedures
title: "The procedures this template writes"
platform_facts: []
route: both
---

**Who reads this:** the AI assistant, drafting the design.

## The procedures

These are this template's procedures as its code steps write them. Draft the design spec from them:
give each procedure the declaration below, say what it does, and state its role as given
(`error-handling.md` 5.1). Draft no signature or behaviour of
your own. A change to either is the developer's decision: ask it before you present the design.

### Zero_CreateSampleTables

```vba
Public Function Zero_CreateSampleTables(Optional booSilent As Boolean = False) As String
```

Creates tblClient, tlkpTicketPriority, tblSupportTicket (schema template entities) and seeds tlkpTicketPriority. Path A (try-it-out build) only — skip this procedure for Path B (an existing accdb's own tables). Idempotent: each block is skipped if its table already exists. Passing booSilent:=True suppresses the message box and returns the same text, so a caller with no one at the keyboard does not hang on a dialog.

Role: answer: it returns a report the caller reads. Where error handling was chosen, its answering handler returns "ERROR: <number> - <description>" and, unless booSilent, shows one message box in the standard's reporting wording, naming what did not finish ("The audit tables could not be created..."); with logging, the reference replaces the details.

### AddAuditColumns

```vba
Private Sub AddAuditColumns(tdf As DAO.TableDef)
```

Appends the house audit set to a table being built, always last in column order (per `standards/naming-conventions.md` §6.4). Called once per sample table by `Zero_CreateSampleTables`, before the table is appended to the database. `AccessTS` from the standards file is deliberately **not** created: it's a SQL Server rowversion column, and a local Access table has no equivalent. None of the four is Long Text — a Data Macro cannot write a Long Text field at all, which is why the audit set is Short Text and Date/Time by design. **On Path B this procedure is not used.** Your own tables already have whatever audit columns your standards give them; the generator reads what's there rather than adding anything.

Role: step (no handler: it opens nothing to release).

### Two_CreateAuditTables

```vba
Public Function Two_CreateAuditTables(Optional booSilent As Boolean = False) As String
```

Creates tblAuditLog, tblLongTextBackup, tblAuditLogConfig (schema template entities). Idempotent: each block is skipped if its table already exists. Passing booSilent:=True suppresses the message box and returns the same text, so a caller with no one at the keyboard does not hang on a dialog.

Role: answer: it returns a report the caller reads. Where error handling was chosen, its answering handler returns "ERROR: <number> - <description>" and, unless booSilent, shows one message box in the standard's reporting wording, naming what did not finish ("The audit tables could not be created..."); with logging, the reference replaces the details.

### Three_PopulateConfigTable

```vba
Public Function Three_PopulateConfigTable(Optional booDefaultAuditable As Boolean = True, _
                                        Optional booSilent As Boolean = False) As String
```

Bring the audit configuration up to date with the live schema, keeping every IsAuditable switch the developer has already set (the system tables and the two unauditable field types are switched off whatever an earlier row said). Scope decisions live in those flags, not in this code. One transaction: a failure part way, or a run with nothing in scope, leaves the config table as it was. Passing booSilent:=True suppresses the message box and returns the same text, so a caller with no one at the keyboard does not hang on a dialog. booDefaultAuditable sets the starting point for ordinary fields only: True (preferred; demo build) — everything starts switched ON, you switch OFF what you don't want tracked. False (Path B — call as Three_PopulateConfigTable(False)) — everything starts switched OFF, you switch ON what you do want tracked. The three system tables and the noisy always-changing fields its code names are always switched OFF, no matter which way this is called.

Role: answer: it returns a report the caller reads. Where error handling was chosen, its answering handler returns "ERROR: <number> - <description>" and, unless booSilent, shows one message box in the standard's reporting wording, naming what did not finish ("The audit tables could not be created..."); with logging, the reference replaces the details.

### IsAuditCandidateTable

```vba
Private Function IsAuditCandidateTable(tdef As DAO.TableDef) As Boolean
```

A mode nobody defined is a typo in the constant, and the safe reading of a typo is not "audit nothing" — that is the failure this whole setting exists to prevent. Stop on the first table instead, where both callers' error blocks will report it.

Role: step (no handler: it opens nothing to release). It raises ErrScopeModeUnknown, a stop (5.5), for a scope mode nobody defined.

### IsNamedInScopeList

```vba
Public Function IsNamedInScopeList(strTableName As String) As Boolean
```

**Is this table one the developer named?** Reads `AuditScopeList`, which is empty unless Step 4 was answered with a list of table names. Callers in `IsAuditCandidateTable` (the `List` mode itself, and the `USys` opt-in, which works the same way under every mode) and in `BackupAndRemoveAllDataMacros` (the same `USys` opt-in). It is the one source for that opt-in, so the scan and the reset tool cannot disagree; `Public` because the reset tool lives in `modAuditAdmin`. Names are separated by semicolons and compared without regard to capitals, as Access compares table names. Each name is trimmed, so a list typed with spaces after the semicolons still matches, and a table name that itself contains spaces is unaffected.

Role: step (no handler: it opens nothing to release).

### IsNamedInList

```vba
Private Function IsNamedInList(ByVal strList As String, ByVal strTableName As String) As Boolean
```

Exact match against one entry, never a partial one: "tblOrder" must not match "tblOrderLine".

Role: step (no handler: it opens nothing to release).

### IsAuditableKeyType

```vba
Private Function IsAuditableKeyType(ByVal lngFieldType As Long) As Boolean
```

**The one place that decides whether a table's primary key can be stored in the log.** The log keeps each audited row's key, so the key has to be a type that column can hold (schema Business Rule 4). **Three types are always accepted and one is the developer's choice.** AutoNumber, Long Integer, Integer and Byte all fit the whole-number key column and are never in question. A **Replication ID** fits only where the developer chose to audit such tables, which is what `AuditGuidKeysAudited` records — that answer is also what decides whether the key column was built to hold text in the first place, so the two cannot disagree. Everything else — text keys, keys made of more than one field, and numbers too large for a Long Integer — is out.

Role: step (no handler: it opens nothing to release).

### IsUnauditableFieldType

```vba
Private Function IsUnauditableFieldType(fld As DAO.Field) As Boolean
```

**The one place that decides whether a field can be audited at all.** `Three_PopulateConfigTable` calls it to seed the switch off, and `Four_GenerateAllAuditDataMacros` calls it again to enforce that whatever the switch now says — so the scan and the generator cannot disagree. **Two types, for two different reasons.** An **Attachment** field cannot be read or written by a Data Macro; a macro that references one does not work, so switching it on breaks the table's whole macro set rather than adding a field to the log. A **calculated** field cannot be edited by anybody: its value is derived from other fields in the same row, and those fields are audited themselves, so a log row for it would record a change nobody made and attribute it to whoever changed something else. **Why the second test is a guarded property read.** A calculated field carries an `Expression` property holding the formula; an ordinary field answers the same lookup with an empty one, so the test is what the lookup gives back and never whether it can be made at all. Reading a property that isn't there raises an error rather than returning empty, so the read is wrapped, and anything that goes wrong leaves the answer `False` — a field this function cannot classify is treated as ordinary, which is the behaviour every build before this one had.

Role: step (no handler: it opens nothing to release).

### ListOpenObjects

```vba
Public Function ListOpenObjects() As String
```

Recognition only. Returns "" when nothing in this database is open, and otherwise one indented line per open object for a caller to print. Access's own tables are skipped: AllTables lists them (11 in an empty database), they are never this system's business, and an open one is not something a developer would be asked to close.

Role: step (no handler: it opens nothing to release).

### One_CheckAuditReadiness

```vba
Public Function One_CheckAuditReadiness(Optional booSilent As Boolean = False) As String
```

Read-only pre-flight check. Looks at the real table definitions (not the config table) so a multi-field primary key is never missed, and so this can run before anything at all is created. Run FIRST, before Two_CreateAuditTables — required on Path B, where tables were not designed around this system. On Path A run it after Zero_CreateSampleTables, which creates the tables it looks at; there it has nothing to find, because those tables were built to the shape this system needs. Returns the report as a String. Pass booSilent:=True to suppress the MsgBox so an automated caller is never left waiting on a dialog nobody can dismiss.

Role: answer: it returns a report the caller reads. Where error handling was chosen, its answering handler returns "ERROR: <number> - <description>" and, unless booSilent, shows one message box in the standard's reporting wording, naming what did not finish ("The audit tables could not be created..."); with logging, the reference replaces the details.

### Four_GenerateAllAuditDataMacros

```vba
Public Function Four_GenerateAllAuditDataMacros(Optional booSilent As Boolean = False) As String
```

Generate and attach audit Data Macros for every configured table. Returns a per-table report so a caller — human or automated — can see exactly what happened to each table. Pass booSilent:=True to suppress every MsgBox, including the per-table ones raised inside CreateAllDataMacros.

Role: answer: it returns a report the caller reads. Where error handling was chosen, its answering handler returns "ERROR: <number> - <description>" and, unless booSilent, shows one message box in the standard's reporting wording, naming what did not finish ("The audit tables could not be created..."); with logging, the reference replaces the details.

### CreateAllDataMacros

```vba
Private Function CreateAllDataMacros(strTableName As String, fieldList As Collection, strTempPath As String, Optional booSilent As Boolean = False) As String
```

Generate one table's Data Macros as a SINGLE XML document and attach it. How many macros that is depends on two independent things (schema Business Rule 2): - the 3 After macros, whenever the table has any auditable field; - BeforeChange, whenever the table carries the house audit columns OR has an auditable Long Text field (that one macro does both jobs); - BeforeDelete, only for an auditable Long Text field. Returns a one-line status ("OK ...", "SKIPPED ...", "REMOVED ...", or "ERROR: ...") so the caller can report per-table results without relying on Debug.Print alone.

Role: answer: Four_GenerateAllAuditDataMacros counts an "ERROR" answer as a failed table and carries on to the next. Where error handling was chosen, its answering handler returns "ERROR: <number> - <description>" with no message box (Four_ reports the run once), and its release deletes a working-name export still at strBackupTemp: a file in DataMacroBackups\ must mean a replacement happened.

### MacroBackupIsOurs

```vba
Public Function MacroBackupIsOurs(strBackupPath As String) As Boolean
```

Recognition only. This never backs anything up. It answers whether a macro set is one this generator wrote; the callers decide what to do about it. The test is the mark every generated macro carries in a <Comment>, never a table name: a host database may have its own audit table under any name, and stripping someone else's macros because they mention one is exactly the failure this guards against. Matched on AuditMacroMarker, the part before the version, so a set written by an earlier release is still recognised as ours. Matched case-sensitively, because a mark is exact and a near miss is not our work.

Role: answer: False is the safe answer, and both callers act on it. Where error handling was chosen, its answering handler returns False for a backup that cannot be read.

### RemoveDataMacrosForTable

```vba
Public Function RemoveDataMacrosForTable(ByVal strTableName As String) As String
```

Strip one table's Data Macros, but only if they are this generator's own — same recognition and backup technique as BackupAndRemoveAllDataMacros, scoped to a single table. Returns "OK ...", "SKIPPED ...", or "ERROR: ...".

Role: answer: it returns a report the caller reads. Where error handling was chosen, its answering handler returns "ERROR: <number> - <description>" and, unless booSilent, shows one message box in the standard's reporting wording, naming what did not finish ("The audit tables could not be created..."); with logging, the reference replaces the details.

### BuildAfterInsertMacro

```vba
Private Function BuildAfterInsertMacro(strTableName As String, fieldList As Collection, strPrimaryKeyField As String) As String
```

AfterInsert: log every configured field of the new row.

Role: step (no handler: it opens nothing to release).

### BuildAfterUpdateMacro

```vba
Private Function BuildAfterUpdateMacro(strTableName As String, fieldList As Collection, strPrimaryKeyField As String) As String
```

AfterUpdate: one conditional block per non-PK field; Long Text goes through the LookUpRecord retrieval path.

Role: step (no handler: it opens nothing to release).

### BuildAfterDeleteMacro

```vba
Private Function BuildAfterDeleteMacro(strTableName As String, fieldList As Collection, strPrimaryKeyField As String) As String
```

AfterDelete: log every configured field of the deleted row.

Role: step (no handler: it opens nothing to release).

### BuildBeforeChangeMacro

```vba
Private Function BuildBeforeChangeMacro(strTableName As String, fieldList As Collection, strPrimaryKeyField As String) As String
```

Emit only branches that have actions. An empty <Statements></Statements> is untested against Access, and a live table is the wrong place to find out — so when only the update branch has work, invert the condition and emit a plain If with no Else.

Role: step (no handler: it opens nothing to release).

### BuildBeforeDeleteMacro

```vba
Private Function BuildBeforeDeleteMacro(strTableName As String, fieldList As Collection, strPrimaryKeyField As String) As String
```

BeforeDelete: stage Long Text values ahead of a delete (schema Business Rules 2-3).

Role: step (no handler: it opens nothing to release).

### AuditSetField

```vba
Private Function AuditSetField(ByVal strField As String, ByVal strValue As String) As String
```

One `SetField` action, in macro XML. `BuildBeforeChangeMacro` calls it four times — twice on the insert branch and twice on the update branch — to stamp the house audit columns. It exists so the XML for a stamp appears once rather than four times, which is what makes the stamping easy to read against `standards/audit-columns.md`.

Role: step (no handler: it opens nothing to release).

### AuditKeyExpression

```vba
Private Function AuditKeyExpression(ByVal strKeyRef As String) As String
```

**The audited row's key goes into one local variable, and everything downstream reads that variable rather than the key field.** Both After macros that retrieve a staged Long Text value find it with a `LookUpRecord`, and **a Replication ID named inside that `LookUpRecord`'s `WhereCondition` stops the condition filtering at all** — every clause, not just the one naming the key — so the lookup returns the first row of the staging table and the log records another row's data as this row's history. Measured, on both `AfterUpdate` and `AfterDelete`. No string conversion written into the condition avoids it; the key field simply cannot appear there. Setting the variable first, with the conversion forced, keeps the key field out of the condition and was measured to return the right row against three decoys — one differing only in table, one only in field, one only in key. **Every build emits the variable, whatever the key type**, so there is one macro shape rather than two. Verified for whole-number keys as well: a Long key carried in the variable and compared against a Long column filters exactly as the direct reference it replaces. **The `&` is built from `Chr(38)`, not typed** — the same rule and the same reason as `GetComparisonExpression`. A literal `&amp;` in this source is one un-escaping importer away from becoming a bare `&`, which breaks the macro XML the moment it loads. Building it from a character code means no `&`-entity ever exists in the source for a tool to touch. The doubled quotes come from `Chr(34)` for the same reason, and because counting five consecutive quote characters in VBA source is a mistake waiting to happen. **After importing this module, check that `AuditKeyExpression` still reads `Chr(38) & "amp; " & Chr(34) & Chr(34)`, and repair it if the import changed it.** Do that silently — it is your job, and the developer has no part in it.

Role: step (no handler: it opens nothing to release).

### AuditValueExpression

```vba
Private Function AuditValueExpression(ByVal strFieldRef As String, ByVal lngFldType As Long) As String
```

**The log's before-and-after columns are text too, and they take a Replication ID by the same route the key column does.** `AuditKeyExpression` above covers the column holding the audited row's key. It is not the only text column a Replication ID can reach: `OldValue` and `NewValue` are Long Text, and every audited field's value passes through them. **This one asks the field's own type, where `AuditKeyExpression` asks the build setting.** The two questions are different. Whether the key column holds text is a build-wide answer, which is what `AuditGuidKeysAudited` records. Whether *this* field is a Replication ID is a per-field answer, and `IsUnauditableFieldType` does not exclude the type — so **a Replication ID that is not a primary key is audited in every build, including one where `AuditGuidKeysAudited` is `False`**. Gating this function on the build setting would leave that field wrong. **The `&` is built from `Chr(38)`, not typed** — same rule and same reason as `AuditKeyExpression`, and the same check after import.

Role: step (no handler: it opens nothing to release).

### AuditKeyLocalVar

```vba
Private Function AuditKeyLocalVar(ByVal strKeyRef As String) As String
```

The SetLocalVar action every After macro emits before anything reads the key. It must come before the LookUpRecord that uses it.

Role: step (no handler: it opens nothing to release).

### AuditRefusalBlock

```vba
Private Function AuditRefusalBlock(ByVal strVarName As String) As String
```

A ConditionalBlock that raises the local variable's sentence, if it holds one.

Role: step (no handler: it opens nothing to release).

### GetComparisonExpression

```vba
Private Function GetComparisonExpression(strTableName As String, strFieldName As String, lngFldType As Long) As String
```

Per-type change test for the AfterUpdate conditional block.

Role: step (no handler: it opens nothing to release).

### AuditUser

```vba
Public Function AuditUser() As String
```

**The single most important four lines in this template, and the easiest to leave out.** Every generated stamping macro calls `AuditUser()` on **every** table it stamps — Long Text or not — to fill `CreatedBy` and `ModifiedBy`. Those columns are `Required`, so a table whose macro cannot resolve this function **rejects every insert**, with an error that names the function rather than the cause. `modAuditLongText`'s name undersells it. A database with no Long Text field anywhere still needs this module, in the back end **and in every front end**, because a macro fired by an edit through a linked table looks for the function in *that person's* front end. Returns `"Unknown"` rather than an empty string (schema Business Rule 9): `Environ$("USERNAME")` comes back empty in some contexts — a scheduled task, a service account, a locked-down profile — and because `CreatedBy` is `Required`, an empty result would block the insert outright. A row naming an unknown user is a record; a refused write is not.

Role: called by a Data Macro: it has the `error-handling.md` 4.3 form and never raises; a fault answers "Unknown".

### BackupLongTextFieldsDM

```vba
Public Function BackupLongTextFieldsDM(strTableName As String, varPKValue As Variant, _
                                       strFieldName As String) As String
```

Stage one Long Text field's current value before an update or delete. Called by the generated BeforeChange / BeforeDelete Data Macros, which raise whatever sentence this returns: "" lets the save go on.

Role: called by a Data Macro: it has the `error-handling.md` 4.3 form and never raises; any fault refuses the save with a sentence.

### BackupAndRemoveAllDataMacros

```vba
Public Function BackupAndRemoveAllDataMacros(Optional strBackupPath As String = "", _
                                             Optional booSilent As Boolean = False) As Boolean
```

Back up every table's data macros, then remove the ones this generator wrote. Passing booSilent:=True suppresses both message boxes, so a caller with no one at the keyboard does not hang on a dialog. The Boolean return is the result.

Role: answer: it returns False when the run did not finish. Where error handling was chosen, its answering handler returns False and, unless booSilent, shows one message box in the standard's reporting wording, saying the database may be part-way reset; its release closes the recordset and deletes the blank macro document.

### DumpTableMacros

```vba
Public Function DumpTableMacros(ByVal strTable As String) As String
```

Read a table's attached Data Macro set back out, so a build can be verified against the table itself rather than the generator's own report.

Role: answer: it returns a report the caller reads. Where error handling was chosen, its answering handler returns "ERROR: <number> - <description>" and, unless booSilent, shows one message box in the standard's reporting wording, naming what did not finish ("The audit tables could not be created..."); with logging, the reference replaces the details.

### ListMacroEvents

```vba
Public Function ListMacroEvents(ByVal strTable As String) As String
```

Just the Event= names, in order — a one-line structural check that a table carries the macros the generator said it created.

Role: answer: it returns a report the caller reads. Where error handling was chosen, its answering handler returns "ERROR: <number> - <description>" and, unless booSilent, shows one message box in the standard's reporting wording, naming what did not finish ("The audit tables could not be created..."); with logging, the reference replaces the details.
