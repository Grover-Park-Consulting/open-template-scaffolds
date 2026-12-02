---
template: _materialization
title: Open Template Scaffolds — Materialization (table-schema + form-spec)
domain: _meta
type: spec
version: 0.20.0
status: draft
---

# Materialization — building real artifacts from a template

**Who reads this:** the AI assistant turning an approved design into real tables, code, or forms.

## Contents

- The build record
- The runbook — the two builds that leave the developer something to run
- Table-schema build — Access (VBA-DAO) or SQL Server
  - First, know which file you are building into (fact `target-file`)
  - SQL Server → DDL (fact `sql-server-ddl`)
  - Access (ACE) → a VBA `Sub` using DAO (fact `dao-table-build`)
  - Audit-field stamping — the Before Change data macro (fact `data-macro-rules`)
  - Before altering a table already in use, check what has it open (fact `table-in-use`)
  - Reusing a host's own helper function — check what it was sized for, not just what it does (fact `host-helper-reuse`)
  - Renaming a table or field a front end may already reference (fact `rename-referenced`)
  - The VBE's ~25 line-continuation limit on one statement (fact `vbe-line-continuation`)
  - ACE rejects an aggregate subquery in an UPDATE's SET clause, and a self-referencing alias (fact `ace-update-aggregate`)
  - A domain function cannot see the work of the transaction it is called inside (fact `domain-function-transaction`)
  - A row another session holds is refused with an error: 3260 from another process, 3188 inside one (fact `row-lock-errors`)
  - A SQL `INSERT` shortens an over-long text value without an error (fact `sql-insert-truncation`)
  - A recordset write from code can crash Access when the table's Data Macro calls VBA that uses the database (fact `recordset-append-crash`)
  - VBA code import — an import path can corrupt XML entities in a Data Macro's comparison expressions (fact `vba-import-xml-entities`)
  - Opening an existing database that has a startup routine — skip the startup; left to run, it can block, and it is not a dropped connection (fact `open-existing-startup`)
  - Importing a VBA module through an Access MCP server — the encoding, and one wrong document (fact `mcp-module-import`)
  - Running a procedure through an Access MCP server — bare name, and use eval for arguments (fact `mcp-run-procedure`)
  - Code imported through an Access MCP server arrives without line numbers (fact `mcp-line-numbers`)
  - After a build through an Access MCP server, confirm the file was actually released (fact `mcp-file-release`)
  - Application startup — AutoExec, Startup(), and external file assets (fact `app-startup-autoexec`)
- Layout fidelity — a limitation of the approach (fact `form-layout-fidelity`)
- Mapping rules (fact `form-mapping-rules`)
- Hand-validation — publication form (focused, importable fragment) (fact `form-hand-validation`)
- Building the form live through an Access MCP server — the path this library takes (fact `form-live-build`)

**If you are the developer:** read it to see exactly what will be done in your database. It is written as instructions only to the AI assistant, not for anyone else.

This is a **format/process reference** (like `_template-schema.md`): it defines how a template's
approved design becomes a real, buildable artifact, and **proves each mapping by hand** so the
template library MCP server's generator (phase B3) is never built against an unproven mapping.
It is meta, not a template
(`type: spec`, `domain: _meta`). Two builds are covered:

- **Table-schema → tables** — Access local tables via a VBA DAO `Sub`, or SQL Server via `CREATE TABLE` DDL.
- **Form-spec → a form** — importable Access form text (`SaveAsText` / `LoadFromText`).

**A requirement before any of this runs: an Access MCP server has to be connected.** Everything in
this file describes a build carried out through one — opening the database, creating the objects, and
running what was created so that anything wrong with it is found here rather than by the developer.
On the handover route, whether none is connected or the developer asked for a design spec only, there
is no build. The run ends at the design spec, or at proposed code that nothing has run. The method
`run-ending` is authoritative on that split.

**And a second requirement: the database has to sit in a folder Access trusts.** Outside
one, Access silently disables VBA — nothing is created, and the failure reports that a procedure
cannot be found rather than mentioning trust at all. This is not a case to design around; it is a
condition of using these templates, and a developer who cannot arrange it cannot use them. Say so
plainly, once, before building. What it means for a split application, and why the symptom can appear
on one person's machine alone, is under *Five rules that make the generated Sub actually run* below.

---

## The build record

Moved to `templates/_method.md`, method `build-record`.

## The runbook — the two builds that leave the developer something to run

Moved to `templates/_method.md`, method `runbook`.

## Table-schema build — Access (VBA-DAO) or SQL Server

After a `table-schema` design is approved and the developer asks you to build it, **ask which platform**
and generate the matching artifact. Both carry the tables, fields (with their **comments**), keys,
indexes, relationships, and lookup **seed rows**.

### First, know which file you are building into
<!-- fact: target-file -->

A **split database** is the normal shape for Access applications, especially those in multi-user
environments: one file holds the tables (the **back end**, usually on a shared network drive — never
on OneDrive, Dropbox, or any other file-syncing cloud folder, which corrupts a shared Access back
end), and each person runs their own copy of a second file holding the forms, reports, and code (the
**front end**), whose tables are *links* pointing at the back end. A single-file database — one
.accdb holding everything — is an acceptable choice for one user; everything below works there too,
and the distinction simply collapses.

When you build for a split application, every artifact on this page has a home, and putting one in
the wrong file fails in ways that are hard to see:

| Artifact | Where it goes | What happens if it's in the wrong file |
|---|---|---|
| Tables, indexes, relationships (the DAO build Sub below) | **Back end** — run the Sub in the file that holds, or will hold, the tables | Tables built in a front end are local to that one person and invisible to everybody else. Relationships cannot be enforced between tables in two different files at all. |
| Data macros (the audit-stamping macro below) | **Back end** — they attach to the table, so they attach where the table is | You cannot attach one to a linked table; the attempt is against the link, not the table. |
| **VBA functions a data macro calls** (e.g. `AuditUser()`) | **Back end *and* every front end** | The macro fires where the edit happened and looks for the function *there*. Missing in a front end, the stamp fails — and because the audit columns are `Required`, that front end cannot insert a row at all. |
| Forms, reports, queries, ordinary modules | **Front end** | — |
| `AutoExec` / `Startup()` | **Front end** — it runs when a person opens the application | Nothing runs at all: a back end is opened by the engine, not by a person. |
| A local settings table holding **where the back end is** (e.g. `USysLocalSetting`) | **Front end**, as a real local table — **never** a link | Put it in the back end and it is unreadable at exactly the moment it is needed: the application cannot find the back end, and the answer is inside the file it cannot find. |

The copies of a shared module are kept in step **by hand**; nothing enforces it. Treat the back
end's copy as the original and re-import it to each front end after any change.

**Every file that runs code must sit in a Trusted Location.** That is a per-machine Access setting,
not a property of the file. Outside one, Access silently disables VBA, and the symptom is procedures
"not found", with no error saying why. In a split application this holds for every file that runs
code, on every machine: each person's front end as well as the back end. Put a copy you make for a
check in a trusted folder too.

### SQL Server → DDL
<!-- fact: sql-server-ddl route: build target: sqlserver -->

`CREATE TABLE` statements with primary keys, foreign keys, indexes, the lookup tables, and `INSERT` seed
rows. Field comments become inline comments or extended properties.

### Access (ACE) → a VBA `Sub` using DAO
<!-- fact: dao-table-build route: build -->

Access local tables are **not** built from a `CREATE TABLE` query — they're built in a VBA `Sub` with
DAO, because that is the only way to carry a field's **`Description`** (the integral comments) and to set
AutoNumber, indexes, and relationships fully. This pattern is **proven by running it** (see the rules
below); generalize it to any `table-schema`.

Naming, audit columns, and types follow the active standards; the `errHandler` is the standards-layer
one (the **dependency-free message-box default** unless `error-handling.md` specifies a central logger).

#### The build Sub, as a sample
<!-- fact: dao-table-build.sample target: access -->

```vba
Option Compare Database
Option Explicit

' Build the <domain> tables in the current database, using DAO.
'
' RUN THIS IN THE FILE THAT HOLDS THE TABLES — the back end, if the application
' is split. Run in a front end, the tables are created there instead: local to
' one person, invisible to everyone else.
'
' RUN THIS FROM A TRUSTED LOCATION. Outside one, Access silently disables VBA
' and nothing is created.
'
' The errHandler here is self-contained (a message box) so the Sub runs with no
' outside dependencies. A shop with a central error logger swaps the errHandler
' block for its own (per standards/error-handling.md).

Public Sub BuildCatalogTables()
    Dim db  As DAO.Database
    Dim tdf As DAO.TableDef
    Dim rel As DAO.Relation
    Dim fld As DAO.Field

    On Error GoTo errHandler
    Set db = CurrentDb

    ' Safety guard: never overwrite existing tables.
    If TableExists(db, "tlkpMediaType") Or TableExists(db, "tblPublication") Then
        MsgBox "One or more target tables already exist. Build aborted.", vbExclamation
        GoTo Cleanup
    End If

    ' ---- tlkpMediaType (lookup) ----
    Set tdf = db.CreateTableDef("tlkpMediaType")
    AddField tdf, "MediaTypeID", dbLong, 0, True, True        ' AutoNumber primary key
    AddField tdf, "MediaTypeName", dbText, 255, True, False
    AddField tdf, "SortOrder", dbLong, 0, False, False
    AddPrimaryKey tdf, "MediaTypeID"
    db.TableDefs.Append tdf
    ' Descriptions must be set AFTER the table is appended (else error 3219).
    SetDesc db, "tlkpMediaType", "MediaTypeID", "Surrogate key"
    SetDesc db, "tlkpMediaType", "MediaTypeName", "Media-type label"
    SetDesc db, "tlkpMediaType", "SortOrder", "Display order"

    ' ---- tblPublication (entity) ----
    Set tdf = db.CreateTableDef("tblPublication")
    AddField tdf, "PublicationID", dbLong, 0, True, True      ' AutoNumber primary key
    AddField tdf, "PublicationTitle", dbMemo, 0, True, False
    AddField tdf, "MediaTypeID", dbLong, 0, False, False      ' foreign key to tlkpMediaType
    AddField tdf, "MultiVolumeSet", dbBoolean, 0, True, False
    AddField tdf, "AddedOn", dbDate, 0, True, False, "Now()"  ' audit default = field property, not DDL
    AddPrimaryKey tdf, "PublicationID"
    AddIndex tdf, "MediaTypeID", False
    db.TableDefs.Append tdf
    SetDesc db, "tblPublication", "PublicationID", "Surrogate key"
    SetDesc db, "tblPublication", "PublicationTitle", "The full title, untruncated"
    SetDesc db, "tblPublication", "MediaTypeID", "Format / media type (FK to tlkpMediaType)"
    SetDesc db, "tblPublication", "MultiVolumeSet", "True = a multi-volume set"
    SetDesc db, "tblPublication", "AddedOn", "When the row was created (defaults to Now())"

    ' ---- relationship: tlkpMediaType (1) -> (many) tblPublication ----
    Set rel = db.CreateRelation("tlkpMediaTypetblPublication", "tlkpMediaType", "tblPublication")
    Set fld = rel.CreateField("MediaTypeID")
    fld.ForeignName = "MediaTypeID"
    rel.Fields.Append fld
    db.Relations.Append rel

    ' ---- seed rows for the lookup ----
    db.Execute "INSERT INTO tlkpMediaType (MediaTypeName, SortOrder) VALUES ('Book', 1)", dbFailOnError
    db.Execute "INSERT INTO tlkpMediaType (MediaTypeName, SortOrder) VALUES ('Periodical', 2)", dbFailOnError
    db.Execute "INSERT INTO tlkpMediaType (MediaTypeName, SortOrder) VALUES ('Map', 3)", dbFailOnError

    Application.RefreshDatabaseWindow
    MsgBox "Catalog tables built successfully.", vbInformation

Cleanup:
    On Error Resume Next
    Set fld = Nothing: Set rel = Nothing: Set tdf = Nothing: Set db = Nothing
    Exit Sub

errHandler:
    ' [STANDARDS - error-handling.md] reporting shape: entry point (option 2 shown).
    MsgBox "Build failed: " & Err.Number & " - " & Err.Description, vbCritical
    Resume Cleanup
End Sub

Private Sub AddField(tdf As DAO.TableDef, ByVal sName As String, ByVal lngType As Long, _
                     ByVal lngSize As Long, ByVal booRequired As Boolean, ByVal booAutoNum As Boolean, _
                     Optional ByVal sDefault As String = "")
    Dim fld As DAO.Field
    If lngSize > 0 Then
        Set fld = tdf.CreateField(sName, lngType, lngSize)
    Else
        Set fld = tdf.CreateField(sName, lngType)
    End If
    If booAutoNum Then
        fld.Attributes = dbAutoIncrField        ' AutoNumber = Long + auto-increment
    ElseIf booRequired Then
        fld.Required = True
    End If
    ' A field default is a property set BEFORE append (e.g. sDefault = "Now()") --
    ' never a DDL DEFAULT clause; the DAO/ANSI-89 engine rejects DEFAULT in CREATE TABLE.
    If Len(sDefault) > 0 Then fld.DefaultValue = sDefault
    tdf.Fields.Append fld
End Sub

Private Sub SetDesc(db As DAO.Database, ByVal sTable As String, ByVal sField As String, ByVal sDesc As String)
    Dim prp As DAO.Property
    Set prp = db.TableDefs(sTable).Fields(sField).CreateProperty("Description", dbText, sDesc)
    db.TableDefs(sTable).Fields(sField).Properties.Append prp
End Sub

Private Sub AddPrimaryKey(tdf As DAO.TableDef, ByVal sField As String)
    Dim idx As DAO.Index
    Dim fld As DAO.Field
    Set idx = tdf.CreateIndex("PrimaryKey")
    idx.Primary = True
    idx.Unique = True
    Set fld = idx.CreateField(sField)
    idx.Fields.Append fld
    tdf.Indexes.Append idx
End Sub

Private Sub AddIndex(tdf As DAO.TableDef, ByVal sField As String, ByVal booUnique As Boolean)
    Dim idx As DAO.Index
    Dim fld As DAO.Field
    Set idx = tdf.CreateIndex("idx" & sField)
    idx.Unique = booUnique
    Set fld = idx.CreateField(sField)
    idx.Fields.Append fld
    tdf.Indexes.Append idx
End Sub

Private Function TableExists(db As DAO.Database, ByVal strName As String) As Boolean
    ' [STANDARDS - error-handling.md] a step with nothing to clean up, so no handler: walking
    '            the collection answers without raising, where looking a missing table up by
    '            name would raise and need trapping.
    Dim tdf As DAO.TableDef
    For Each tdf In db.TableDefs
        If tdf.Name = strName Then TableExists = True: Exit For
    Next tdf
End Function
```

#### Five rules that make the build run
<!-- fact: dao-table-build.rules target: access -->

**Five rules that make the generated Sub actually run** — each learned by running it against a real
database:

1. **Trusted Location.** Required of every file that runs code (fact `target-file`). Here it bites
   first: outside one, Access silently disables VBA and nothing is created. A front end copied to a
   new machine and dropped somewhere untrusted has its VBA disabled there and nowhere else, so the
   application works for everyone except one person, for no visible reason.
2. **Descriptions after append.** Setting a field's `Description` during field-build throws **error
   3219**; create the `Description` property in a **second pass, after `db.TableDefs.Append`**.
3. **AutoNumber** is a `dbLong` field with `Attributes = dbAutoIncrField` (and no explicit `Required`).
4. **Defaults are a field property, never DDL.** Set `fld.DefaultValue` (e.g. `"Now()"`) **before**
   appending the field. Do **not** emit a `CREATE TABLE … DEFAULT …` statement — the DAO/ANSI-89
   engine rejects the `DEFAULT` keyword outright (proven: even `DEFAULT 'literal'` fails with a syntax
   error). This is the exact trap that turns a generated ACE-DDL build into "Syntax error in CREATE
   TABLE statement."
5. **VBA-only functions never go in engine-evaluated SQL or defaults.** A function the ACE
   engine doesn't recognize — `Environ()`, and most VBA-runtime functions — fails with
   **"Undefined function '…' in expression"** the moment it's embedded in an `INSERT` passed
   to `db.Execute` or set as a field's `DefaultValue`; the engine's expression service, not
   VBA, evaluates those. Resolve the value in VBA first and pass it as a parameter
   (`query-style.md`). To stamp `CreatedBy` on a seed row, for example: resolve
   `strUser = Environ$("USERNAME")`, declare `PARAMETERS [pUser] Text(255)` on a temporary
   QueryDef whose `INSERT` writes `[pUser]` to `CreatedBy`, and set `pUser` to `strUser`.
   Concatenating it between quotes breaks on a name with an apostrophe.
   (`CurrentUser()` *is* engine-known, but returns `"Admin"` without workgroup security — the
   resolved Windows user name is preferred.)

#### A field that is a sink
<!-- fact: dao-table-build.sinks -->

**One more rule, and the only one here not learned by running the Sub.** The five above are about
the build finishing. This one is about what the tables have to hold afterwards, and it applies in
every template that creates a column receiving values from other columns.

6. **A field that is a sink takes the widest thing it can be sent.** The developer's formulation:
   *when a field is a sink for values it receives from elsewhere, it must be as broad as necessary.*
   A **sink** is a field whose contents arrive from other fields whose type and width this design
   does not decide — an audit log's before-and-after value columns, a staging column, an import
   holding area. Two things follow.
   - **Width.** Size it for the widest value any of its sources can hold, not the widest anyone
     expects to see. Where a source has no fixed limit, the sink has none either.
   - **The empty string.** A text or long-text sink accepts a zero-length string. Always, with
     nothing to decide: where its sources refuse one, nothing empty ever arrives; where they permit
     one, the sink has to record it.

   **A foreign key is not a sink**, and neither is any other field with a single source of known
   type. Its contents come from one column whose type it already matches, so its width is settled
   by that column and there is nothing here to decide. The test is the sources: one, of a type this
   design knows, is not a sink; many, whose types this design cannot constrain, is. **Nothing here
   asks you to widen a field that has one source, and nothing here asks the developer a new
   question.**

   **One narrow exception, scoped to an error- or audit-logging table's own field:** a log field
   whose single source is the engine or the runtime itself — `Err.Description`, a caught
   exception's message — still needs `AllowZeroLength = True` even though it has one source. The
   single-source carve-out above assumes the source's own rules already bounded what can arrive;
   here they don't, because a log table has no say over what the runtime hands it and exists
   specifically to record that, empty string included. This exception is scoped to this
   arena — a table receiving values the application itself validates, from one source, stays
   covered by the carve-out above. `templates/errors/error-logging-schema.md`'s `ErrorDescription`
   is the proven case.

#### Index order
<!-- fact: dao-table-build.index-order target: access -->

**Both index orders are valid.** The sample build Sub in this fact appends indexes to `tdf.Indexes` *before*
`db.TableDefs.Append`; `templates/errors/error-logging-scaffold.md` appends the table first and builds
its indexes after. Both are proven by running them. Neither corrects the other — **don't rewrite
working code to match whichever you saw first.** Only field `Description`s are order-bound, and only
for the reason rule 2 gives.

### Audit-field stamping — the Before Change data macro
<!-- fact: data-macro-rules -->

The audit columns (`standards/audit-columns.md`) are **Required** but can't be filled by a default —
`CreatedBy` needs the current user, and the engine can't evaluate `Environ()` in a default (rule 5),
so a generated table with a `Required` `CreatedBy` and no macro **rejects every insert**. Access's
answer is a **Before Change data macro**, which **cannot be built with DAO** — write it as a UTF-16
XML file and load it. Proven by running it against a generated table.

#### The stamping macro, as an example
<!-- fact: data-macro-rules.example -->

**Read this example for the stamping, not for the namespace.** It writes one Before Change event and
nothing else, and the namespace it declares is incidental to what it demonstrates — rule 3 below
covers the namespace, and a document carrying more than one event is no different in that respect.

```vba
' Run in the accdb that holds the tables (the BE for a split app).
Public Sub BuildAuditStampMacro(ByVal sTable As String, ByVal sPK As String)
    Dim xml As String, fso As Object, txt As Object, sPath As String
    On Error GoTo errHandler
    xml = "<?xml version=""1.0"" encoding=""UTF-16"" standalone=""no""?>"
    xml = xml & "<DataMacros xmlns=""http://schemas.microsoft.com/office/accessservices/2010/12/application"">"
    xml = xml & "<DataMacro Event=""BeforeChange""><Statements><ConditionalBlock>"
    xml = xml & "<If><Condition>IsNull([Old].[" & sPK & "])</Condition><Statements>"
    xml = xml & SetFieldXml("CreatedDate", "Now()") & SetFieldXml("CreatedBy", "AuditUser()")
    xml = xml & "</Statements></If><Else><Statements>"
    xml = xml & SetFieldXml("ModifiedDate", "Now()") & SetFieldXml("ModifiedBy", "AuditUser()")
    xml = xml & "</Statements></Else></ConditionalBlock></Statements></DataMacro></DataMacros>"
    sPath = Environ$("TEMP") & "\" & sTable & "_BeforeChange.xml"
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set txt = fso.CreateTextFile(sPath, True, True)   ' arg3 True = UTF-16 (required)
    txt.Write xml: txt.Close
    Application.LoadFromText acTableDataMacro, sTable, sPath
    fso.DeleteFile sPath
Cleanup:
    On Error Resume Next
    Set txt = Nothing: Set fso = Nothing: Exit Sub
errHandler:
    ' [STANDARDS - error-handling.md] reporting shape: entry point (option 2 shown).
    MsgBox "BuildAuditStampMacro failed on " & sTable & ": " & Err.Number & " - " & Err.Description, vbCritical
    Resume Cleanup
End Sub

Private Function SetFieldXml(ByVal sField As String, ByVal sValue As String) As String
    SetFieldXml = "<Action Name=""SetField""><Argument Name=""Field"">" & sField & _
                  "</Argument><Argument Name=""Value"">" & sValue & "</Argument></Action>"
End Function
```

The helper it calls lives in a standard module in the accdb **where the edit happens** (a data macro
can call a public function there — the only way to reach the Windows user, since `Environ()` is out
of engine reach). **In a split application that means the back end *and* every front end**: the macro
is attached to the table in the back end, but when it fires because someone edited through a *link*,
it looks for `AuditUser()` in **that person's front end**. Missing there, the stamp fails — and since
`CreatedBy` is `Required`, that front end cannot insert a row at all. The message shown when the
function is missing is "The function 'AuditUser' is not valid for expressions used in data macros."
That wording reads as a statement about what data macros may call. It means the function is not
there. This is the placement mistake a
single-file test can never catch, because in one file there is only one place for the function to be.

```vba
Public Function AuditUser() As String
    ' The fallback is not decoration: Environ$ returns an empty string in some contexts
    ' (a scheduled task, a service account, a locked-down profile), and CreatedBy is
    ' Required — an empty string would block the write outright, which is the one thing a
    ' stamping helper must never do.
    AuditUser = Environ$("USERNAME")
    If Len(AuditUser) = 0 Then AuditUser = "Unknown"
End Function
```

#### Rules learned by running it
<!-- fact: data-macro-rules.rules -->

**Rules learned by running it:**
1. **Before Change fires before Required validation** — so the macro satisfies a `Required` `CreatedBy`.
2. **`IsNull([Old].[<PK>])`** is the INSERT-vs-UPDATE discriminator inside Before Change.
3. **A table's whole Data Macro set lives in one document** — `SaveAsText` exports it that way and
   `LoadFromText` replaces it that way. If you are emitting Before and After events for the same
   table, they share one document — there is no other way to attach both. **Both published
   namespaces carry all five events** (AfterInsert, AfterUpdate, AfterDelete, BeforeChange,
   BeforeDelete): a five-event document declaring `…/accessservices/2009/11/application` loads and
   runs, and so does one declaring `…/accessservices/2010/12/application`. Access rewrites the
   declaration to `2009/11` on the way out either way, so an exported document never matches its
   input. **The namespace is not a cause of a failed load** — an earlier form of this rule named
   `2010/12` as the form to generate, on the evidence of one run, and a later run lost time changing
   the namespace to chase a failure that was in the document's shape (rule 6). Generate `2010/12`; a
   document exported back reads `2009/11`, so never compare the namespace.
4. **The Long Text limit is on reading `[Old]`, not on writing.** A data macro cannot read the
   previous contents of a Long Text (Memo) field: `[Old].[<field>]` fails and the macro **silently
   abandons every action after it**, which is why an old value has to be staged before the change and
   read back after it. It **can** set a Long Text field of a record it creates in another table —
   `SetField` on a Long Text column inside `CreateRecord` works, and auditing long-text values
   depends on it. Setting Long Text on the record being changed is untested here. The earlier form of
   this rule prohibited Long Text outright, which ruled out the only design that captures a long-text
   value at all.
5. `CurrentUser()` is engine-known but returns `"Admin"` without workgroup security; `AuditUser()` gets
   the real Windows user.
6. **`CreateRecord`, `LookUpRecord`, `EditRecord` and `ForEachRecord` are elements in their own
   right, never `<Action Name="…">`.** Everything else in a data macro is an `<Action>`, so an action
   is the reasonable guess and it is wrong. The load fails with error **3870**, which says only that
   the text cannot be interpreted as a data macro and never says which part, so the cost of guessing
   is high. The proven form is
   `<CreateRecord><Data Alias="X"><Reference>TableName</Reference></Data><Statements>…</Statements></CreateRecord>`,
   with `LookUpRecord` carrying a `<WhereCondition>` inside its `<Data>`. A record created inside a
   `LookUpRecord` takes no alias, and its fields are then named with the table rather than an alias.
   The `audit-logging-lite-scaffold` template's steps 7 and 8 hold a working generator for all five
   events.
7. **Every reference inside a `LookUpRecord`'s `WhereCondition` must be qualified with an explicit
   table name, on both sides, always.** An unqualified reference to the *outer* row's own field
   fails loudly, error **3890**. But where the same field name exists on **both** the outer table
   and the looked-up table, an unqualified reference resolves **silently** to the looked-up table's
   own column instead — no error, just a tautology (`OfficialID = OfficialID`), which can match an
   arbitrary row and make a check pass when it should have failed. Qualify both sides even where the
   unqualified form happens to resolve correctly today: `[tblOfficial].[OfficialID]=[tblGameOfficial].[OfficialID]`,
   never `[tblOfficial].[OfficialID]=[OfficialID]`.
8. **Inside a `LookUpRecord`, an unqualified reference to the triggering row's own field fails with
   error 3890** ("The identifier '[AcquisitionCost]' could not be found"), on every save. Observed
   once (2026-09-24). Lifting the value into a local variable with `SetLocalVar` before the lookup,
   and comparing outside it, worked. **Qualified references to the triggering row do resolve** inside
   a `LookUpRecord`'s statements and inside `CreateRecord`, nested or not: `[Old].[<field>]` and
   `[<table>].[<field>]`, as the audit scaffold's generator writes them. Its build of 2026-09-22
   logged old and new values, long text included, through both. Untested: an unqualified reference
   inside `CreateRecord`.
9. **`CreateRecord` is not supported from a Before Change event — it fails at run time with error
   3873.** `BeforeChange` is for stamping and staging Long Text values only; anything that creates a
   row belongs in `AfterInsert`, `AfterUpdate`, or `AfterDelete` instead.
10. **A string literal in a `SetField` value must be quoted, or the expression engine reads it as an
    identifier and fails silently.** No error reaches the caller — the failure surfaces only as an
    entry in `USysApplicationLog`, a table Access creates only when a Data Macro fails at run time.
    Its **absence** after a build is the only positive evidence nothing failed silently this way; its
    presence is worth checking for even when every check reported passing.
11. **A malformed Data Macro can pass both `LoadFromText` and a manual import with no warning, and
    fail only at run time.** Neither route validates the macro's structure at load time; a bad one
    loads clean and then fails when it actually runs, with error **3952** ("AXL definition was
    invalid"). Don't take a clean import as proof the macro is well-formed — run it, or run the
    build's own validation checklist, before treating the load as done.
12. **`RaiseError`'s arguments are named `Number` and `Description`.** Two more facts, observed in
    three separate builds (2026-10-04, and twice on 2026-10-05):
    - **Whatever `Number` the macro gives, the code that made the save receives error 3939.** The
      macro's own number never arrives. Code that must tell a Data Macro's refusal from any other
      error tests for 3939; the refusal sentence arrives as the error's description.
    - **`Description` is literal text unless it begins with `=`.** `="This entry is refused."` and
      `=[sRefusal]` are evaluated; `[sRefusal]` without the `=` shows the person the text
      `[sRefusal]`.
13. **`SetLocalVar`'s arguments are named `Name` and `Value`.**

#### Before attaching one, read what is already there
<!-- fact: data-macro-rules.existing -->

**Before attaching any Data Macro to a table, read what's already there — never generate one on the
assumption the slot is empty.** A table's whole Data Macro set for one event lives in **one
document** (rule 3): loading a new one the obvious way — build it, `LoadFromText` — **replaces the
whole document**, silently taking out whatever was already attached. `standards/audit-columns.md`
attaches a Before Change macro to every table it touches for stamping alone; a second template
adding its own Before Change logic to the same table, built without checking first, deletes that
stamping macro and nothing says so anywhere until `CreatedBy`/`ModifiedBy` stop updating.

**Read the existing macro (`SaveAsText`, or the equivalent inspection) before writing a new one to
the same event on the same table.** Where the existing logic and the new logic serve the same or a
compatible purpose — the common case is stamping alongside a business-rule check, both keyed off
the same `IsNull([Old].[<PK>])` INSERT/UPDATE branch — merge them into one document, both sets of
actions inside the same branch, exactly as the audit-logging scaffold's own stamping-plus-change-log
macro does (`BuildBeforeChangeMacro` is the worked example).

**Where they don't obviously share a branch or a purpose, don't force the merge — ask.** Two Before
Change macros that run different, unrelated checks in the same event may need a specific order, may
conflict on what they each assume `[Old]` still means at that point, or one may be something the
developer built by hand outside any template. Guessing how to interleave two macros that weren't
designed together risks a merged document that runs but does the wrong thing — silently, per rule 7
above. State what each one currently does, propose how they'd combine, and get the developer's
answer before writing over the existing document.

### Before altering a table already in use, check what has it open
<!-- fact: table-in-use route: build -->

Attaching or replacing a Data Macro, or setting a table-level property such as a Validation Rule,
needs the table to itself. A bound form, an open datasheet, or a query holding it open all refuse the
attempt with the engine's own error **3420**, which names nothing about what is open — the developer
is left to guess what to close. **Check first, and name what's found**, rather than let 3420 be the
first thing either of you sees.

The pattern is already proven and shipped, under the same name, in two templates —
`templates/scheduling-assignment/officiating-assignment-scaffold.md`'s `ListOpenObjects` and
`templates/audit/audit-logging-lite-scaffold.md`'s own copy — a function that reports every open
form, table, and query (Access's own `MSys…` objects skipped, never this check's business) and
returns an empty string when nothing is open.

**Where a template ships procedures, ship this one and call it before every table alteration.**
**Where a template names no procedures at all** — an `outcome-first` template that deliberately
leaves the build route open, attaching its own Data Macro directly rather than generating a module —
**run the same check by whatever means the build route uses** (the Access MCP server's own
object-state tools, for instance) immediately before altering the table, and stop and name what's
open rather than let the attempt fail uninformatively. Either way, this is what a validation
checklist's "the build stops rather than leaving tables half-finished, and names what is open" entry
is testing for, and it has nothing to confirm if nothing in the build ever performs the check.

### Reusing a host's own helper function — check what it was sized for, not just what it does
<!-- fact: host-helper-reuse -->

A build that reuses a function already present in the target database — a row-availability check,
a macro-detection helper, anything the host wrote before this template arrived — is reusing more
than its behavior. It is also reusing whatever the helper's author sized it for, and a new template
routinely asks it to measure something bigger than that.

**Two confirmed breaks, same shape.** `modDAO.HasDataMacro` stored a macro's length in an `Integer`;
an audit build's generated macro ran 15× larger than the helper was ever sized for, and the
*second* run overflowed it (error 6). `ProductAvailable` returned an `Integer`, capped at 32,767,
and every stocktake baseline ran through it. Neither helper was wrong for the job it was written
for — the new template changed what it was being asked to measure, and nothing prompted a check.

**Before reusing a host helper, ask: does this build make anything bigger, longer, more numerous,
or differently typed than the helper was written to handle?** A macro that's larger than any this
host has generated before, a count that can plausibly exceed a 16-bit range, a string that can run
longer than the helper's own buffer — any of these is reason enough to check the helper's actual
declared types and limits before trusting its return value, not after the second run fails.

### Renaming a table or field a front end may already reference
<!-- fact: rename-referenced -->

A `table-schema` build that **renames** an existing table or field — not creating one, changing what
an already-linked front end calls it — breaks every front-end object built against the old name, and
passing every check in the back end proves nothing about that. Saved queries, embedded form/report
record sources, bound controls, and VBA references all keep the old name until something updates
them, and none of those objects live in the file the rename ran against.

**Confirmed at cost.** One build renamed 16 fields and five lookups, verified the back end
thoroughly, and never checked the front end. The repair — 18 saved queries, 11 embedded record
sources, 16 bound controls, 8 VBA objects, and a second pass that found more the first one missed —
took longer than the rename itself.

**A text search over exported objects is not the check.** Exported form/report text is UTF-16 and
line-wraps long properties, so a plain search under-reports and can return zero hits as a false
clean. Read the live properties instead: open each front-end object, or read its property through
the Access MCP server, and check its actual `RecordSource`, `RowSource`, `ControlSource`, and any
VBA reference that names the renamed table or field — not the exported text.

**Where a rename touches anything a front end may reference, sweep that front end before calling the
build done** — every saved query, every form and report's record source, every bound control's
`ControlSource`/`RowSource`/`DefaultValue`, and any VBA that names the old table or field directly.
Whether the front end exists yet is the only condition: a schema built before any front end exists
has nothing to sweep.

**Sweep the data macros too, front end or not.** A rename never updates a data macro that names the
field, on its table or any other, and gives no message; the next insert fails with "The identifier
'[old name]' could not be found" and saves nothing. Export each table's macros
(`SaveAsText acTableDataMacro`), read the text as UTF-16, and rewrite every macro that names the old
field.

### The VBE's ~25 line-continuation limit on one statement
<!-- fact: vbe-line-continuation route: build -->

A generated `INSERT`/`UPDATE` built one column per continued line (`" ... " & _`) hits a real,
documented VBE limit around 25 continuations per logical statement — a 21-column table crossed it
in one build. Past the limit, both `access_import_text` and `access_set_code` refuse the import with
a bare "Reserved Error" naming no line number and no mention of continuations, ruled out directly as
a size, backslash, or multi-line-`Const` effect. A failed import also leaves a shell module behind
that has to be deleted by hand before retrying, or a retry-and-count step miscounts.

**Collect the statement into several variables, each safely under the limit, then concatenate them
once at the end** — this is the fix, not merely a workaround: it costs nothing at run time and never
approaches the limit again, however wide the statement grows.

```vba
Dim sSql1 As String
Dim sSql2 As String
Dim sSql  As String

sSql1 = "INSERT INTO tblExample (Field01, Field02, Field03, ..." & _
        ... & _
        "Field20) " & _
        "VALUES (..."
sSql2 = ...

sSql = sSql1 & sSql2
```

Where a template's own generated `INSERT`/`UPDATE` is naturally this wide — a wide audit or staging
table, for instance — reach for this pattern before the column count gets anywhere near twenty.

### ACE rejects an aggregate subquery in an UPDATE's SET clause, and a self-referencing alias
<!-- fact: ace-update-aggregate -->

Two failures found writing scan-processing VBA against a real Access database, both in ordinary
`db.Execute` SQL rather than in the table-build Sub — record them here because the next
scaffold that writes a rollup or a variance query will hit the same engine, not because they are
part of the DAO table build above.

**1. An aggregate subquery in an `UPDATE`'s `SET` clause fails with error 3073** ("Operation must
use an updateable query"). The natural way to write a rollup reads as one statement:

```sql
UPDATE StockTakeCount
SET CountedQuantity = Nz((SELECT SUM(ScanQuantity) FROM StockTakeScan
                           WHERE StockTakeCountID = 5 AND ScanStatusID = 1), 0)
WHERE StockTakeCountID = 5
```

ACE refuses to treat a query built this way as updateable. **Compute the sum first, then write a
plain literal `UPDATE` — and read that sum through the same `DAO.Database` object you write with,
never with `DSum`:**

```vba
Dim rs     As DAO.Recordset
Dim lngSum As Long
Set rs = db.OpenRecordset( _
    "SELECT SUM(ScanQuantity) AS SumScanQuantity FROM StockTakeScan" & _
    " WHERE StockTakeCountID=" & lngCountID & " AND ScanStatusID=1", dbOpenSnapshot)
lngSum = Nz(rs!SumScanQuantity, 0)
rs.Close
Set rs = Nothing
db.Execute "UPDATE StockTakeCount SET CountedQuantity=" & lngSum & _
           " WHERE StockTakeCountID=" & lngCountID, dbFailOnError
```

The two-step shape — read the aggregate first, then a plain literal `UPDATE` carrying the number —
is what error 3073 forces, and it applies to any rollup or aggregate that feeds an `UPDATE`, not only
in this template. **What the first step must not use is a domain function**, for the reason in the
next section.

**2. Aliasing an expression to the same name as its source field fails with error 3103**
("Circular reference caused by … in query definition expression"). Given a query already
selecting `ExpectedQuantity`, wrapping it for null-safety and keeping the same name —

```sql
SELECT Nz(ExpectedQuantity, 0) AS ExpectedQuantity FROM StockTakeCount
```

— reads as a straightforward null-safe rename, and ACE reads it as the field referring to
itself. **Alias to a different name:**

```sql
SELECT Nz(ExpectedQuantity, 0) AS ExpectedQty, Nz(CountedQuantity, 0) AS CountedQty
FROM StockTakeCount
```

Any `Nz()`/`IIf()`/expression wrapper needs a name distinct from the field it wraps, not the
field's own name repeated after `AS`.

### A domain function cannot see the work of the transaction it is called inside
<!-- fact: domain-function-transaction -->

`DSum`, `DLookup`, `DCount` and the other domain functions do not run on the `DAO.Database` object
the calling code holds. They run on the Access session's own separate connection to the same file,
which is outside any transaction the code began on `DBEngine.Workspaces(0)`. A row written inside
that transaction and not yet committed is invisible to them.

**Nothing reports this.** The domain function returns the total of the rows committed *before* the
transaction opened, the `UPDATE` that follows writes that number successfully, and the transaction
commits. The stored value is wrong by exactly the work the transaction has done so far, with no
error, no warning, and no failing check unless some check compares the stored value against the rows
on disk.

**Observed**, against a real Access database: a procedure that inserted one scan row and then rolled
the scans up, one transaction per scan, with `DSum` doing the rollup.

| Scans recorded | True sum of the rows on disk | Value the rollup stored |
|---|---|---|
| 1 | 1 | 0 |
| 1, then 2 | 3 | 1 |

The rollup ran exactly one scan behind for the life of the session. Every scan row was present and
correct on disk, and the error log was empty.

**The rule: inside a transaction, never read through a domain function any table the transaction
itself writes.** Read it with a recordset on the same `DAO.Database` object the transaction was begun
on — that read is inside the transaction and sees its uncommitted work:

```vba
Set rs = db.OpenRecordset( _
    "SELECT SUM(ScanQuantity) AS SumScanQuantity FROM StockTakeScan" & _
    " WHERE StockTakeCountID=" & lngCountID & " AND ScanStatusID=1", dbOpenSnapshot)
lngSum = Nz(rs!SumScanQuantity, 0)
```

Two things this is **not**. It is not about opening and closing connections during a transaction: a
single cached `CurrentDb` object shared by every procedure in a module behaves correctly, and the
defect above was found in code doing exactly that. And it is not confined to aggregates — `DLookup`
reading a row the transaction just inserted or updated is the same defect with a different symptom.

**A domain function reading a table the transaction does not write is safe** and needs no change: a
lookup against `Products` from inside a transaction that writes only count and scan rows returns the
right answer. The question to ask at each call site is not "is a transaction open?" but "does this
transaction, or anything it calls, write the table I am about to read?"

**Widening a transaction widens the answer to that question.** Code that is correct with one
transaction per unit of work can break unchanged when the transaction is widened to cover a batch,
because reads that previously saw only committed rows now sit inside the transaction that wrote them.
Re-ask the question at every call site whenever a transaction's scope changes.

**Which writes a transaction covers follows the workspace, not the `Database` object.** Observed,
three repeats, SQL and recordset writes: with the transaction on the default workspace
(`DBEngine.Workspaces(0)`), a write through `CurrentDb` and a write through `ws.Databases(0)` were both
undone by `Rollback`, because `CurrentDb` belongs to the default workspace. A transaction begun on a
workspace made with `DBEngine.CreateWorkspace` did not cover `CurrentDb` writes, and a write through a
created workspace was not undone by a rollback on the default one. In those cases the writes commit
whatever happens next, `ws.Rollback` rolls back an empty transaction, and nothing is raised or logged.

### A row another session holds is refused with an error: 3260 from another process, 3188 inside one
<!-- fact: row-lock-errors -->

When one session holds a row (an edit not yet saved, or a lock taken on purpose) and a second session
tries to write or lock the same row, the second session gets an error. Where the holder is another
process (another user, or another Access on this machine) it is 3260, "Could not update; currently
locked by user ... on machine ...", by recordset and by SQL alike (`known-errors.md`, `RowLocked`).
Where both sessions are inside one Access process, two workspaces say, it is 3188, "currently locked
by another session on this machine". Both observed 2026-12-02; 3188 also in both builds of
2026-10-05. Code that treats a held row as an expected refusal names `DbErr.RowLocked`, and 3188 as
well where the holder can be in the same process.

**A refused attempt is not quick.** Observed 2026-10-06 with two Access processes: one pessimistic
`Edit` against a row another session held took about two seconds to fail, because the engine retries
before it gives up. Code that waits for a lock by counting attempts (50 tries of 100 ms, say) waits far
longer than it means to: a wait meant to last 5 seconds ran for more than a minute. Measure the wait by
the clock. A refused attempt's recordset is closed, not just dropped.

**A process refused on the lock sometimes stays running after it quits, with no window.** Observed
2026-10-06 in 2 of 6 runs with the protection on, and in none of 6 with it off, where nothing was
refused. Each had already finished its work. Closing every refused recordset, and the lock session
itself, did not stop it. The likely explanation, from the developer's own experience and not
established by the run, is Access's ordinary habit of leaving an instance hanging when it does not
close cleanly. A build that launches its own processes gives each a deadline and reads its results
before the process quits, not after.

### A SQL `INSERT` shortens an over-long text value without an error
<!-- fact: sql-insert-truncation -->

A SQL `INSERT` that puts a value longer than a `Text(n)` field's size into it stores the first n
characters and raises no error. No Data Macro sees the full value, because the engine shortens it
first. A bound form and a DAO recordset refuse the same value. Observed in every build that tried it
since 2026-10-02, and on 2026-12-02 for `INSERT` and `UPDATE`, literal and parameterised alike. A build cannot change this for statements it does not write. Its own SQL checks
each value before writing, against the size read from the table (`Field.Size`), not a number copied
into the code, so a field the developer later widens does not leave a stale limit behind. The design
tells the developer once: a query or import they write themselves will shorten an over-long value
without warning.

**Two traps in the parameters of a parameterised `INSERT`,** both observed 2026-10-06 in a shared
error logger, and both silent until a Required column refuses the row:

- **Declare text parameters as `Text(255)`, never `LongText`.** With several `LongText` parameters
  declared, a later parameter arrived empty: a module name of 2 characters worked, one of 15 made the
  *next* parameter, the procedure name, arrive with no value. The values are checked against the field
  size first anyway, so `Text(255)` loses nothing.
- **An empty string passed as a parameter reaches the table as Null.** A Required column with
  `AllowZeroLength` set accepts `''` written as a literal, and refuses the same empty string passed as a
  parameter. Where an empty string must be kept, an error description being the case that matters,
  write that one value as a delimited literal (`'` doubled inside it).

### A recordset write from code can crash Access when the table's Data Macro calls VBA that uses the database
<!-- fact: recordset-append-crash -->

A row added from code by a recordset (`OpenRecordset`, `AddNew`, `Update`) to a table whose Before
Change Data Macro calls a VBA function that uses the database ends the Access process at `Update`,
with no message (`-2147417851` through an Access MCP server; an access violation in `acedao.dll` in
the Windows log). Observed six times in five builds, Access 16: a function reading through
`CurrentDb` (2026-10-05 and 2026-10-06), writing through `CurrentDb` (2026-12-02, twice, each on a
fresh database), and writing to another file through its own workspace (2026-12-02). Nothing
crashed when the function used no database or wrote only a text file, or when the same rows were
saved by SQL or through a bound form.

**So code writes rows by SQL, never through a recordset** (`query-style.md` section 1;
`error-handling.md` 7.2, L5): a parameterised `INSERT`, `UPDATE` or `DELETE`, each value checked
against the field's definition first (see the section above), and a new AutoNumber read with
`SELECT @@IDENTITY` on the same `Database` object. Recordset edits and deletes were not provoked;
they are ruled out with appends, because the library does not support a route that was not safe in
every case tested.

### VBA code import — an import path can corrupt XML entities in a Data Macro's comparison expressions
<!-- fact: vba-import-xml-entities route: build -->

Proven by two real failures, on the same kind of code, corrupted opposite ways.

**Unescaped on the way in.** A `vba-scaffold` module whose Data Macro builder emits **escaped XML
entities** (`&lt;`, `&gt;`, `&amp;`) as literal string content compiled and ran fine as a
standalone import, then threw error **3870** ("Microsoft Access cannot interpret the text you are
pasting as a data macro") on every table when the *same* source was imported through **an Access
MCP server's code-import tools**. That import path **HTML-unescaped the entities on the way in** — a
literal `&lt;&gt;` in the source became a raw `<>` once
stored, and that raw `<` was then read as an opening tag inside `<Condition>…</Condition>`,
malforming the macro XML `LoadFromText` is asked to load.

**Left literal, and mangled, on the way in.** A later build against a newer Access MCP server saw the
reverse: a literal `&amp;` written into module source **stayed literal**, and one line came back with
a space inserted, as `& amp;`. Caught by reading the module back and fixed by re-importing.

**Neither direction is the rule; the corruption is.** The two were observed against different
versions of the same server, so treat the direction as unpredictable rather than as a property of a
particular route. The fix below covers both.

**The rule this proves:** any scaffold whose VBA assembles Data Macro XML containing a comparison
expression — `<`, `>`, or `&` as literal content, as in `[Old].[Field]<[New].[Field]` — must build
those entities from character codes at runtime — `Chr(38) & "lt;" & Chr(38) & "gt;"` for `&lt;&gt;`,
for example — never write the escape sequence as literal text in the module's source. A
`Chr(38)`-built entity exists only in memory as the string `&lt;&gt;`; it is never present as
literal text for an importer to re-interpret. A Data Macro that only stamps fields — `SetField`,
`LookUpRecord`, no comparison operators — never puts `<` or `>` into its XML as literal content and
this rule doesn't apply to it. See `templates/audit/audit-logging-lite-scaffold.md`'s
`GetComparisonExpression` for the worked fix.

**The build route is asked, never assumed.** Where an Access MCP server is connected, say you have
it and ask — the method `build-route` carries the question, and its preferred
answer is `Build it`. **A connected Access MCP server is not authorization to use one:** presence is
not an answer, the developer's is. **The template library MCP server that ships in `mcp-server/` is
not an Access MCP server** — it reads this library's files and cannot build anything.

**Where none is connected, do not build, and ask nothing about building.** The run is on the handover
route: tell the developer so before the first question, and follow the method `run-ending` and
`handover-code`. Everything below this line describes how a build is carried out through an Access
MCP server. Code handed to a developer is proposed code, marked as the method `handover-code` says.

*This passage avoids the word "default" on purpose. It means both the route we would point at first
and what happens when nobody chooses, and only the first is true here (`_template-schema.md` §10.7).*

The entity corruption above is a reason to **check the imported source** where a scaffold warns about
it, and never a reason to steer away from building through the server. A scaffold whose Data Macro
XML contains a comparison expression must assemble entities from `Chr()` codes regardless, as a
second line of defence — and that matters more now than when this was first written, because there
is no longer another route to fall back on when it bites.

### Opening an existing database that has a startup routine — skip the startup; left to run, it can block, and it is not a dropped connection
<!-- fact: open-existing-startup route: build -->

**This applies to every template, not only the one that found it.** Any build against a database the
developer already uses, meaning one the build did not create, has to open that database first, and
opening it is where this goes wrong.

**What happens when the startup runs.** Opening a database runs whatever it is set up to run on open — an `AutoExec`
macro, a startup form, or both. If any of that puts a form on screen and waits for an answer, a
sign-in prompt being the usual case, the open never completes: an Access MCP server is not a person
and has nobody to answer it. The call sits there and eventually comes back as a **remote-procedure-call
failure**. Nothing is wrong with the file, and nothing is wrong with the server.

**Why this needs saying.** The failure arrives with no mention of startup, so it reads as the tool
being broken. It has already been misread once, as a restriction on launching Access as a separate
process, in a build that then took the file-handoff route for the wrong reason. And the method
`build-route` tells you a dropped Access MCP server is yours to reconnect rather than a question to hand over —
correct in general, and here it will put you in a retry loop against something that was never going
to succeed. **Before you treat a failed open as a dropped connection, rule this out.** The cost of
misreading it has gone up rather than down: there is no longer a handoff route to divert into, so a
wrong diagnosis here ends the build instead of rerouting it.

**The standard way in is to skip the startup, and not to ask the developer about it.** Open the
database through the Access MCP server's own open, with its startup bypass on. That is the same as a
person holding Shift while opening the file, which skips the `AutoExec` macro and the startup form for
that one open. Say nothing to the developer about it and change nothing in their database. Record in
the build record that the open skipped the startup.

**Observed** (2026-10-05, one server, with its bypass left at the setting it ships with): in a test
database whose `AutoExec` macro and startup form each wrote a marker when they ran, four cold opens
through the server ran neither, while an instance started without the bypass ran both. **Not observed:**
any other server, and a database that has closed its own Shift bypass. Judge a server by whether its
open skips startup, not by its name, as with every other ability this library asks of one.

**Two cases where the skip does not happen:**

- **The database has closed its own Shift bypass** (the `AllowBypassKey` database property is False;
  the library's own application-startup templates offer to close it). Access then ignores the held
  Shift. This is inferred from what that property does, not tested. You do not have to open the file
  to find out: database properties can be read without Access, through the database engine, and the
  macro names can be listed the same way. The system catalog cannot be read that way, because the
  read fails on permissions, and that failure is *not* evidence about startup.
- **The server's bypass is absent or switched off.** The server's own documentation says whether it
  has one.

In either case, or when an open fails in the way described above, ask the developer to switch the
startup off, as follows.

**When the skip is not available, ask the developer, who knows the answer instantly**, and ask it in
their world:

> **Ask:** When you open this database yourself, does it show you anything before you can use it — a
> sign-in, a menu screen, a form of any kind?

**If the answer is yes, tell them to turn it off. Do not offer a choice about it.** A startup routine
earns its place when people are using the application. Nobody is using it right now — it is being
built or changed, and the part that greets a person at the door is standing between the work and the
database. Switching it off for the duration is the ordinary thing to do, not a concession.

Say it as a direction, with the reason and the reassurance in the same breath:

> **Say:** That sign-in runs every time the database opens, including when I open it, and it waits
> for an answer I have no way to give — so it needs to be off while we work. Nothing about your
> application changes: you switch it back on when we're done, and I'll remind you. Two things to
> switch off, and both go back the same way:
>
> - The macro named `AutoExec`, if there is one. Rename it — `AutoExec_off` will do — and it stops
>   running. Renaming it back starts it again.
> - The form the database opens by itself, set in the database's own options. Clear it there.
>
> To get in and make those two changes, hold the Shift key down while you open the file. That skips
> both of them for that one open.

**Why this one is in the developer's own hands.** Everywhere else here, the assistant does the work.
This is a deliberate exception. Startup is how an application meets the people who use it, and
changing that on somebody's behalf is a step beyond any template's remit. Only two people can be at
the keyboard, and the reasoning holds for both. If they built the application, they already know how
to get past its own startup, so nothing is being asked of them that they cannot do. If they did not
build it — if they are changing somebody else's application without going back to whoever wrote it —
then switching the startup off themselves is the moment they take ownership of it. That is worth
requiring rather than doing for them.

**Put it back, and say so.** When the build is finished, tell them to restore both, in the same plain
terms. **Record in the build record what was switched off, that the developer switched it off, and
that it was restored** — an application that greets nobody at the door three months from now is a
defect somebody will lose an afternoon to, and this is the only written trace of why.

**Handing over the code is the last resort, and it is a real loss.** It exists for the developer who
*cannot* switch startup off — a database they do not administer, a sign-in their organization
requires — or who will not. Take it then, and only then. It is not the polite option and it is not
the cautious one: an AI-assisted template build that ends in a folder of files the developer has to
run themselves has handed back the thing they came for. Say plainly why you are falling back to it,
and put that in the build record too.

*Not to be confused with "Application startup — `AutoExec`, `Startup()`, and external file assets"
below, which is about the startup routine you **build** for a generated application. This one is
about a startup routine that is **already there**, in somebody else's database, getting in the way
of opening it.*

### Importing a VBA module through an Access MCP server — the encoding, and one wrong document
<!-- fact: mcp-module-import route: build -->

**A module goes in as a file, and the file must be UTF-8 with no byte-order mark.**

⚠ **The import tool's own documentation says the input must be UTF-16 LE. It is wrong**, and the
failure is quiet enough to cost a build: a UTF-16 LE file imports without reporting an error and
produces a module of null-padded garbage whose first characters are `ÿþA` — the byte-order mark
stored as text. Re-encoding the identical content as UTF-8 without a BOM imports correctly.
*(Observed 2026-08-02 building the audit-logging scaffold: a 2,954-line corrupt module on the first
attempt, clean on the second.)*

**A later build wrote the same content as ANSI and it imported correctly too, which proves less than
it looks.** For content that is entirely plain ASCII, ANSI and UTF-8-without-a-BOM are the same
bytes, so both "working" is one result, not two. The durable rule is the one stated above — **not
UTF-16 LE** — and UTF-8 without a BOM is what to write.

**Where that distinction starts to matter is the first non-ASCII character**, and a comment is the
likeliest place for one: a dash typed as an em dash, a curly quote pasted in from prose. Whether such
a character survives the import is **untested**. Until somebody establishes it, keep the code blocks
a scaffold ships ASCII-only — a plain hyphen in a comment costs nothing, and a module that will not
compile costs a build.

**Write every module file with CRLF line endings.** Access reads a class file's header
(`VERSION 1.0 CLASS`, `BEGIN` ... `END`) and its `Attribute` lines only when each line ends in
CR LF. A file with LF endings still imports and reports success, but the header is stored as code
and the `Attribute` lines are dropped, so the module arrives with the wrong name and does not
compile. Do not rely on an editor, a script, or a git setting to produce CRLF: check the written
file for a bare LF before importing it. *(Observed by an author importing through Access itself;
not yet reproduced through an Access MCP server.)*

**After every import, read one module back before going on.** Read the first lines of an imported
module. They must be its `Attribute VB_Name` line and `Option` lines, not `VERSION 1.0 CLASS` and
not null-padded text. A reported success shows the import ran, not that it worked, and one bad
module does not announce itself among good ones. For a bulk import, read back the first and last
module imported and every class module. A bad module is rewritten, re-imported and recorded in the
build record.

**Before importing, search the host database and its references for each procedure name you are
adding** (`standards/naming-conventions.md` §1.3). A same-named procedure elsewhere compiles
without warning.

A developer who keeps these files in git needs `*.cls text eol=crlf` and `*.bas text eol=crlf` in
`.gitattributes`. `git ls-files --eol <file>` must show `w/crlf`.

**The first line of each file is the module name**, in the form the editor expects:

```text
Attribute VB_Name = "modAddDataMacros"
```

followed by that module's `Option` header, then its procedures.

**One `Option` header per module, not per procedure.** A `vba-scaffold`'s `## Procedures` section is
written to be *read* — one fenced block per procedure — and some blocks carry their own
`Option Compare Database` / `Option Explicit` lines while others do not. Concatenating them yields
duplicate headers in some modules and none in others, and the compile stops on the duplicate. Strip
every `Option` line out of the bodies and emit one header per module.

**Not every fenced `vba` block is code to import.** The same file may hold illustrative fragments —
a call sequence showing what the procedures do in order, say — fenced exactly like real code. There
is no marker distinguishing them; read each block before including it.

**A failed import can take the COM session with it.** After the corrupt import above, the next two
calls failed with "This operation requires an open database" and "refers to an object that is closed
or doesn't exist." Closing the session and calling any tool re-established it, with no work lost.
Treat it as a reconnect, not a rebuild.

### Running a procedure through an Access MCP server — bare name, and use eval for arguments
<!-- fact: mcp-run-procedure route: build -->

Three separate failures, each observed while driving a `vba-scaffold`'s staged procedures.

**1. Never module-qualify the name.** `Application.Run "modAddDataMacros.Two_CreateAuditTables"`
fails with "cannot find the procedure." `Application.Run` reads a dotted name as
*project*.*procedure*, not *module*.*procedure*, so a module-qualified name is never found. Pass the
procedure name on its own — `Two_CreateAuditTables` — which resolves as long as that name is unique
in the project.

**2. To pass an argument, evaluate an expression instead of running a procedure.** A run-style tool
that marshals arguments separately can fail to pass a VBA `Boolean` at all, and a failed marshal has
been seen to kill the COM session outright — leaving the database held and the next call dead. Use
the Access MCP server's **expression-evaluation** tool and write the call as ordinary VBA:

```vba
Four_GenerateAllAuditDataMacros(True)    ' works — evaluated as an expression
```

This matters more than it looks. Staged procedures take an optional `booSilent` argument precisely so
an automated caller can suppress the message box and read the returned text instead; a caller that
cannot pass `True` gets the dialog, and with nobody at the keyboard it waits forever. **A scaffold
whose procedures accept arguments says which tool to call them with**, or the first automated
run hangs.

**3. Expression-evaluation is not a general substitute for running a procedure.** Point 2 is narrow:
reach for it *when you need to pass an argument*. A bare zero-argument call through the same
evaluation tool has failed with **"Subscript out of range"** where the ordinary run tool handled the
identical call without complaint. Use the run tool by default; the evaluation tool is the exception,
not the upgrade.

### Code imported through an Access MCP server arrives without line numbers
<!-- fact: mcp-line-numbers route: build -->

Line numbers are added to VBA code by hand, or by a tool run over it in the editor. Neither happens
when an Access MCP server writes code straight into a database, so **every procedure built that way arrives
unnumbered**, and `Erl` in an error handler returns **0** instead of the line that failed. Nothing
breaks; the handler still fires and still reports the error number and description. What is lost is
the one thing line numbers buy: knowing *where* it failed.

Whether that matters is a house decision, not a rule this library sets — `standards/error-handling.md`
owns it. Say it out loud when handing over a module built through an Access MCP server, because a shop that relies on `Erl`
for diagnostics will otherwise lose it silently — and tell them the numbers can be added afterwards,
by hand or with a tool.

### After a build through an Access MCP server, confirm the file was actually released
<!-- fact: mcp-file-release route: build -->

A successful close reported by the Access MCP server is **not** proof the file is free. An `MSACCESS` process can
survive that close and keep the .accdb exclusively locked, leaving a `.laccdb` file beside it.
Before telling the developer to open the file and look at what was built — the natural next step
after any build — check for the leftover `.laccdb` and test an exclusive open; if the file is still
held, the surviving process has to be ended manually. This is intermittent: it happened on one build
and not on the next one against the same file, so test for it rather than assuming it either way.

**Check the file you actually built into** — for a split application that is the back end, not the
front end the developer usually opens. A held back end is worse than a held front end: it blocks
*everybody*, and the person who reports it is rarely the person whose machine is holding it.

### Application startup — AutoExec, Startup(), and external file assets
<!-- fact: app-startup-autoexec -->

Per `standards/startup-conventions.md`, a generated Access **application** opens through one entry
point: an **`AutoExec` macro** whose only action is `RunCode Startup()`, and a `Public Function
Startup()` that runs open-time initialization. Build both whenever you materialize an app (not for a
bare table-schema or a single form in isolation). Typical `Startup()` entries include ensuring the
app's working folders (`EnsureAppFolders()`) and opening the app's startup form —
e.g. `DoCmd.OpenForm "AppStartupForm"`.

**Both belong in the front end**, along with everything else a person interacts with. `AutoExec` runs
when someone *opens* a file; a back end is opened by the database engine on behalf of a front end, not
by a person, so an `AutoExec` placed there never runs.

**Build the front end's own settings table at the same time.** A split application's `Startup()` also
confirms it can reach its data and reconnects the links if the back end has moved
(`standards/startup-conventions.md` §5) — and it remembers where the back end is in a **local table
in the front end**, `USysLocalSetting` by default. Create that table with the same DAO build Sub used
for any other table, but run it **in the front end**, and leave it unlinked. Four fields
(`LocalSettingID` AutoNumber PK, `SettingName` Text(50) unique, `SettingValue` Text(255),
`SettingDescription` Text(255)); no seed row is needed, because the first open that succeeds records
the path itself. `USys` is the naming-conventions prefix for a configuration table, and it has a
visible effect worth expecting: **Access hides objects whose names begin with `USys` from the
navigation pane** until *Show System Objects* is turned on. The runnable code that uses it is
`templates/app-startup/app-startup-scaffold.md`.

#### External file assets
<!-- fact: app-startup-autoexec.file-assets -->

**External file assets — create the folder *and* copy the file in.** When a template stores a
**two-part reference** to an external asset — a file **name** in a table plus a folder from a
settings row, e.g. `tblOfficial.PhotoFileName` + `tblAppSetting.OfficialPhotoFolder` — the build must
do two things the reference alone does not imply:

1. **Ensure the folder** — create it at instantiation and re-ensure it idempotently at startup, via
   `EnsureAppFolders()` (`startup-conventions.md`). The reference is worthless if the folder never
   gets made.

   **In a split application, ask first whether the folder is shared or per-user**, because the two
   are ensured differently (`startup-conventions.md` §4). A folder holding files that a **shared
   table points at** — photos, scans, attachments — must be **one absolute network path** for
   everybody, and `EnsureAppFolders()` **verifies** it rather than creating a local one. Get this
   wrong and every front end obediently makes its own folder: the person who added a photo sees it,
   nobody else does, and **nothing raises an error**. A folder holding one person's temporary output
   is genuinely per-user and a relative path is correct for it.
2. **Copy the chosen file in** — the selection UI (a file-dialog picker) must **copy the picked file
   into the managed folder** under a controlled name, then store *that* name. Capturing the picked
   file's original name only points the record at a file outside the app, which blanks on retrieval.
   A collision-free convention such as `Official_<OfficialID>.<ext>` keeps one asset per record and
   lets a re-select overwrite cleanly. (This means the record must be saved first, so its key exists.)

#### Building the AutoExec macro
<!-- fact: app-startup-autoexec.autoexec-build -->

**The AutoExec build gotcha** (sits beside the data-macro and DDL-`DEFAULT` gotchas above). DAO
**cannot** create a macro. `Application.LoadFromText acMacro` on modern Access **rejects** the modern
`SaveAsText` XML **and** the `Version =20` classic text format — either throws runtime **2128
"errors while importing."** It also rejects classic `Version =196611` text on its own, reporting
*"Microsoft Access encountered errors while importing |1"* with no diagnostic. The form that works
carries the classic actions **and** the modern macro definition, as XML inside a `Comment` action
prefixed `_AXL:`:

```text
Version =196611
ColumnsShown =0
Begin
    Action ="RunCode"
    Argument ="Startup()"
End
Begin
    Action ="StopMacro"
End
Begin
    Comment ="_AXL:<?xml version=\"1.0\" encoding=\"UTF-16\" standalone=\"no\"?>\015\012<UserInterfaceMacro MinimumClientDesignVersion=\"14.0.0000.0000\" xmlns=\"http://schemas.microsoft.com/office/accessservices/2009/11/application\" xmlns:a=\"http://schemas.microsoft.com/office/accessservices/2009/11/forms\"><Statements><Action Name=\"RunCode\"><Argument Name=\"FunctionName\">Startup()</Argument></Action><Action Name=\"StopMacro\" /></Statements></UserInterfaceMacro>"
End
```

Three things about that text. The XML inside `Comment =` is escaped — `\"` for each quote, `\015\012`
for the line break; reproduce it exactly. `Argument Name="FunctionName"` is one word with no space,
and the namespace shown is the one that works — the published open-spec schema of the same name
governs SharePoint / Access Services publishing and is the wrong document for this file format.
`PublishOption =1` is not required; the verified file omits it.

**Which routes this was proven on.** The full text above imports through `Application.LoadFromText
acMacro` and produces a working `AutoExec` — verified 2026-08-13 by building it into a real front end
and opening the file. The eight-line classic text **without** the `_AXL:` block round-trips through an
Access MCP server's code-setting tool (proven with object type `macro`) and **fails** through
`LoadFromText`. In any file the developer imports themselves — a staged scaffold's own files, or code
handed over as `PROPOSED CODE` — the `_AXL:` block is required.

#### Closing the Shift-key bypass
<!-- fact: app-startup-autoexec.bypass-key -->

**The `AllowBypassKey` gotcha.** Closing Access's own Shift-key bypass — so holding Shift while
opening a file no longer skips `AutoExec` and the startup settings — means setting the database
property `AllowBypassKey` to `False`. Two things about it are not obvious from the property's own
name, and getting either wrong either throws an avoidable error or silently does nothing:

1. **A fresh database has no row for this property at all.** Every Access database behaves as
   though `AllowBypassKey` were `True` until something creates it — reading or setting it before
   that raises error **3270**, "Property not found." `error-handling.md`'s own handler never
   branches on `Err.Number` to recover and carry on (see its conformance rule 3): every
   `errHandler:` block reports and stops. So the check belongs in the main logic, **before** the
   set is attempted, not inside the handler: loop `db.Properties` for a property named
   `AllowBypassKey`, and only call `CreateProperty` when that loop finds nothing.
2. **`CreateProperty`'s fourth argument, `DDL:=True`, is not optional in practice.** Omit it and
   the property is created but any code (or person) can flip it straight back — including, on a
   database with no workgroup security, from Access's own interface. `DDL:=True` restricts changing
   it again to a database administrator, which is the entire point of closing the bypass in the
   first place.

```vba
Public Function SetAllowBypassKey(ByVal booAllow As Boolean) As Boolean
    Const ProcName As String = "SetAllowBypassKey"
    ' booAllow:=True restores the bypass (Access's default on every database).
    ' booAllow:=False closes it: holding Shift while opening this file no longer
    ' skips AutoExec or the startup settings.
    Dim db As DAO.Database
    On Error GoTo errHandler
    Set db = CurrentDb

    If AllowBypassKeyExists(db) Then
        db.Properties("AllowBypassKey") = booAllow
    Else
        db.Properties.Append db.CreateProperty("AllowBypassKey", dbBoolean, booAllow, True)
    End If
    SetAllowBypassKey = True

Cleanup:
    On Error Resume Next
    Set db = Nothing
    Exit Function
errHandler:
    ' [STANDARDS - error-handling.md] reporting shape: entry point that hands its outcome back
    '            (False). A deployment step a person runs, so a failure is reported, not hidden.
    LogError ModuleName, ProcName, Erl          ' option 2 puts its message box here instead
    Resume Cleanup
    Resume
End Function

Private Function AllowBypassKeyExists(ByVal db As DAO.Database) As Boolean
    ' [STANDARDS - error-handling.md] a step with nothing to clean up, so no handler: walking
    '            the properties answers without raising.
    Dim prp As DAO.Property
    For Each prp In db.Properties
        If prp.Name = "AllowBypassKey" Then
            AllowBypassKeyExists = True
            Exit For
        End If
    Next prp
End Function
```

**Provenance.** Adapted from a Shift-key bypass toggle once shared on the Utter Access forum, now
offline; the original author was never recorded. The shape above — the existence check ahead of the
set, and `DDL:=True` on creation — is the part proven by two decades of use; the `errHandler` blocks
shown are this library's standard, not the source's own. Read it for that shape; the decomposition
(one procedure per template, or two, or folded into one) is `design-principles.md`'s to decide, same
as everywhere else in this file.

---

*The rest of this document covers **form-spec** materialization.*

---

## Layout fidelity — a limitation of the approach
<!-- fact: form-layout-fidelity -->

The generated layout is a **functional default**, not a reproduction of a real 2D form design —
multiple columns, multiple controls per line, landscape balance. A structural spec deliberately avoids
specifying detailed layouts, partly because of the variability of controls, design patterns and user
preferences, and partly in recognition of the fact that the adopter will implement their own preferred
layout in any case. **This is a limit of capturing forms as structural specifications, not a limitation
of the AI** — implementation-specific information can't be contained in the spec to begin with. When it
materializes a form, the AI **says so up front**: *"This is a functional default layout; arranging it
into your columns and lines is your styling pass."*

---

## Mapping rules
<!-- fact: form-mapping-rules -->

1. **Form shell** — `record_source` → `RecordSource`; `title` → `Caption`; default view.
2. **Regions → sections** — Form Header / Detail / Form Footer → the Access form's sections.
3. **Control row → control block** — name + type → `Begin <Type>`; `Bound to` → `ControlSource`; a
   lookup combo → `RowSource` (+ hidden bound column); Boolean → `CheckBox`; a subform → `SourceObject`
   + `LinkMasterFields` / `LinkChildFields`.
4. **Matching label — every user-facing control gets one.** Each data control (textbox, combo,
   checkbox, image, subform) is emitted with its own `Begin Label`, captioned from the field's friendly
   name (the inventory's intent, not the raw field name). The `form-spec` inventory lists only the data
   controls — the labels are **derived here, one per control, and must never be skipped.** A check box
   may carry its own caption and hidden controls need none, but emit the label anyway by default:
   deleting a spare beats hunting for a missing one.
5. **Default-layout rule** — single-field controls (textbox, combo, checkbox) stack vertically in
   inventory order (label-left / control-right, fixed row pitch). **Subform controls are never
   interleaved into that stack — they are placed to the *right* of it, or *below* it when width doesn't
   allow.** That is the *one* layout judgment the default makes; beyond it, no 2D optimization is
   attempted (see Layout fidelity).
6. **Code-behind** — event handlers wired to the named framework helpers, each with the standard
   `errHandler` block (`error-handling.md`; line numbering per the house policy). Helpers are **called,
   not defined**.
7. **Quotes in a value** — write a quote as `\"` and a backslash as `\\`. A doubled `""` is dropped
   without error. After any text import, read back `ControlSource`, `DefaultValue`, `ValidationRule`
   and `RowSource` and compare each with the intended string.

---

## Hand-validation — publication form (focused, importable fragment)
<!-- fact: form-hand-validation route: build -->

A representative slice of `templates/library/publication-form.md` materialized to Access text: the form
shell, a Detail section with a label + textbox, a lookup combo, and a subform placed to the right of the
single-field stack (rule 4), plus one framework-wired event handler.

```text
Begin Form
    RecordSource ="qryPublication_frm"
    Caption ="Library Catalog — Publication"
    Begin
        Begin Label
            Name ="lblPublicationTitle"
            Caption ="Publication Title"
            Left =120  Top =120  Width =2160  Height =480
        End
        Begin TextBox
            Name ="txtPublicationTitle"
            ControlSource ="PublicationTitle"
            Left =2400 Top =120 Width =6000 Height =960     ' Memo -> taller, multi-line
        End
        Begin ComboBox
            Name ="cboMediaTypeID"
            ControlSource ="MediaTypeID"
            RowSource ="SELECT MediaTypeID, MediaTypeName FROM tlkpMediaType ORDER BY SortOrder"
            ColumnCount =2
            ColumnWidths ="0;2880"
            Left =2400 Top =1200 Width =6000 Height =480
        End
        Begin SubForm                                       ' [rule 4] subform to the RIGHT of the stack
            Name ="sfrmPublication_Creator"
            SourceObject ="sfrmPublication_Creator"
            LinkMasterFields ="PublicationID"
            LinkChildFields ="PublicationID"
            Left =10680 Top =120 Width =6000 Height =1440
        End
    End
End
```

```vba
' CodeBehindForm
Private Sub cboSelectPublication_AfterUpdate()
100   On Error GoTo errHandler
110   With Me
120       .RecordSource = RefreshSQLWhere(.RecordSource, _
              IIf(.cboSelectPublication = 0, "1=1", "PublicationID = " & .cboSelectPublication), _
              "", "PublicationSortTitle")
130   End With
Cleanup:
140   Exit Sub
errHandler:
      ' [STANDARDS - error-handling.md] reporting shape: entry point (option 2 shown).
150   MsgBox "Error " & Err.Number & ": " & Err.Description, vbExclamation
160   Resume Cleanup
170   Resume
End Sub
```

*(The generator also emits the boilerplate `SaveAsText` headers — `Version` / `Checksum` / `NameMap` /
`PrtMip`. This fragment shows the meaningful mapping — control blocks, default positions, the
subform-to-the-right rule, and one standards-layer handler — which is what the hand-validation
confirms. A byte-perfect importable file is the generator's job in B3.)*

---

## Building the form live through an Access MCP server — the path this library takes
<!-- fact: form-live-build route: build -->

The same mapping drives an Access MCP server's form-creation and control-creation tools: instead of
emitting text for import, the generator creates the form and its controls directly, applying the same
default-layout rule and wiring the same code-behind. The `form-spec` markdown remains the source of
truth.

**This is the path, not an alternative to one.** The importable text above is what a `form-spec`
design consists of. Where no Access MCP server is connected, the developer chooses at the end of the
run between the specification alone and proposed code. Importable text is never handed over as
though it were a finished form, because nothing will have opened it to check that it loads: it goes
to them marked as proposed code (method `handover-code`).

**Create the label controls explicitly.** A control-creation tool makes only the control you name — it does
**not** auto-create an attached label — so each data control needs a second call for
its `lbl…` label (Mapping rule 4). Skipping this is why a live-built form comes up with no captions on
any control; every control the inventory lists must get its matching label.
