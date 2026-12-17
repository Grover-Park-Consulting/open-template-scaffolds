# Naming Conventions — OTS Default Standards Layer

**Who reads this:** the AI assistant, applying these rules to what it generates or a shop deciding
what to replace with their own.

If you are building something from a template, you don't need to read this file unless you are curious.
However, we have included clarifying comments to help you interpret what it says, just in case.

**Building from a template?** This file decides what your tables, fields, queries, forms and
code are called, and which everyday words are never used on their own as a field name. The extra
columns every table carries are covered in [`audit-columns.md`](audit-columns.md), and what happens
when something goes wrong in [`error-handling.md`](error-handling.md).

You do not have to do anything with this information to use the templates. The rules apply to the code you receive
whether or not you read these files.

Using the standards as they are is the normal choice. If you came here because a template asked whether
you want to use these rules as they are or make them your own, you don't answer the question here.

*After you've read about the choice here, go back and answer it where it was asked.*

[`README.md`](README.md) lists all seven files if you want to see the others first.

> **This is the OTS default standards layer.** When you fork the library, replace this file
> with your own house naming rules; the same entities are then built under whatever conventions you
> put here. Nothing in a template body depends on these specific names — that's
> the point of the standards/template split. You can also add to them here; **do so carefully
> to avoid breaking the template.**
>
> Applies to **Microsoft Access** (local tables, queries, VBA objects) and **SQL Server**
> (tables, columns, programmable objects). Audit columns are covered in `audit-columns.md`;
> the VBA error-handling pattern in `error-handling.md`.

From here on, this file contains instructions for the AI.

**To the AI generating code:**

---

## 1. Database object naming

### 1.1 Access objects

| Object | Convention | Example |
|---|---|---|
| Local data/entity table | `tbl[Entity]` | `tblIndividual` |
| Lookup table | `tlkp[Entity]` | `tlkpPriority` |
| Junction table | `tbl[EntityA][EntityB]`, parent first | `tblAccessSiteOutlet` |
| ODBC-linked table | source table name, schema stripped (see note) | `tblHousehold` (from `dbo.tblHousehold`) |
| System/config table | `USys[Name]` | `USysAppConfig` |
| Main form | `frm[Entity]_[Purpose]` | `frmIndividual_Edit` |
| Subform | `sfrm[Entity]_[Purpose]` | `sfrmIndividual_Address` |
| Form record source | `qry[Entity]_frm` | `qryIndividual_frm` |
| Listbox source | `qry[Entity]_lst` | `qryIndividual_lst` |
| Combobox source | `qry[Entity]_cbo` | `qryPublisher_cbo` |
| General query | `qry[Purpose]` | `qryActiveMembers` |
| Pass-through query | `qspt[Purpose]` | `qsptSelectedFoodItem_lst` |
| Append / Update / Delete query | `qapd[Entity]` / `qupd[Entity]` / `qdel[Entity]` | `qapdInvoice` |
| Standard module | `mod[Purpose]` | `modAppSetup` |
| Callback/utility module | `bas[Purpose]` | `basRibbonCallbacks` |
| Class module | `[ClassName]` (PascalCase) | `AppConstants` |

Form and subform names lead with the **entity**, then an underscore, then the **purpose**
(`frm[Entity]_[Purpose]`) — so a form family groups together and multi-word names stay
unambiguous: `frmIndividual_Edit`, `frmIndividual_List`, `sfrmIndividual_Address`.

> **ODBC link names — strip the schema.** Link a SQL Server table under its bare table name
> (`dbo.tblHousehold` → `tblHousehold`); Access's namespace is flat, so the schema is dropped.
> **Collision tiebreaker** (two schemas exposing the same table name):
> - **`dbo` always keeps the bare name.** When the collision involves `dbo` and another schema,
>   `dbo`'s table links bare and the other appends its schema — `tblGenre` (from `dbo.tblGenre`)
>   and `tblGenre_Movies` (from `Movies.tblGenre`).
> - **Two non-`dbo` schemas:** neither gets the bare name; **both** append their schema —
>   `tblGenre_Movies` and `tblGenre_Catalog`.

### 1.2 SQL Server objects

| Object | Convention | Example |
|---|---|---|
| Data/entity table | `tbl[Entity]` (schema-qualified) | `dbo.tblProject` |
| Lookup table | `tlkp[Entity]` | `tlkpProjectArea` |
| Config table | `USys[Name]` | `USysAppConfig` |
| Junction table | `tbl[EntityA][EntityB]`, parent first | `tblAccessSiteOutlet` |
| View | `vw_[Purpose]` | `vw_RptProjectSummary` |
| Stored procedure | `usp_[Verb][Entity]` (never `sp_`) | `usp_AddUpdateBookcase` |
| Function | `fn_[Purpose]` (schema-qualified) | `dbo.fn_GetProjectSummary` |

Always schema-qualify table, view, procedure, and function references in views and stored procedures.

### 1.3 A procedure name must not repeat elsewhere in the database or its references

The compiler refuses two procedures with the same name in one module, and two modules with the same
name. The same procedure name in two *different* modules compiles without complaint, as does one that
matches a referenced library's. Nothing warns, and a call by bare name can run a procedure other than
the one intended. Access looks for a bare name in the current module, then the other modules in the
database, then each referenced library in the order of the References list.

Before importing, search the host database and its references for each procedure name you are about
to add. On a match, rename the new procedure or stop and ask. Call a procedure that exists in more
than one place with its module's name in front (`modName.ProcedureName`) or, for a referenced
library, the library's name in front.

### 1.4 A procedure that serves one form stays in that form, or carries its domain in its name

Put logic that only one form uses in that form's module, declared Private. Where it must be Public
in a standard module, put its domain at the front of its name and its module's (`OrderListFilterWhere`
in `modOrderList`), and the same for its Enum and the Enum's members. Give a general name only to a
helper that more than one domain uses, in a module of its own. A general name on single-form logic
compiles today and collides the day a second form needs the same kind of procedure.

---

## 2. Lookup tables

A lookup table is defined **functionally, not structurally**: its primary role is to supply the
controlled set of values for a foreign key referenced by other tables, typically surfaced in a
combo/list box for data entry.

1. **Functional test (primary):** is the table referenced by FK from other tables, its main use
   being "populate a combo/list of valid values"? If yes, it's a lookup — regardless of size or
   growth rate.
2. **Shape test (confirmatory):** the classic shape is `[Entity]ID` + a single descriptor (e.g.
   `BrandName`) + optionally `SortOrder` and/or `[Entity]InactiveDate`. Extra columns (audit
   fields, "insert-if-not-exists" support) do **not** disqualify it.
3. **Disqualifier:** a table holding transactional facts (dates, costs, quantities tied to
   *events*) is not a lookup, even if it carries a Name-like field.

Lookup tables take the `tlkp` prefix. User-extensible lookups that grow via "insert if not exists"
are still lookups.

**Every lookup table has a unique index on its name column.** Without one the database accepts a
second row named "Open", and every list built on the lookup shows both. The same applies to any
column, or pair of columns, that the design says must not repeat, such as a person and a date. The
rule is an index and not only a check in code, because a query, an import or another form reaches
the table without passing through the check. Where the rule holds for only some rows (one
*unclosed* review per person), an index cannot express it: enforce it in code, and say in the design
that it is held in code alone.

---

## 3. Junction tables

Junction tables appear in **both Access and SQL Server**. A junction table requires **three fields**
and **one unique index**.

- Terminology: **junction table** (not bridge/link/associative).
- **Primary key:** a surrogate — **AutoNumber** (Access) / **`INT IDENTITY`** (SQL Server) — named
  `[EntityA][EntityB]ID` (e.g. `AccessSiteOutletID` on `tblAccessSiteOutlet`).
- **Two foreign-key columns**, named by the `[Entity]ID` convention, carrying the related pair.
- **A unique index on the two foreign-key columns** — unique, not merely an index. This is what
  stops the same pairing being recorded twice; a non-unique index there accepts duplicates and
  never objects. On SQL Server it takes the `UIX_` name from §6.3.
- **Additional fields are allowed, and every one of them joins that unique index.** A column added
  to a junction changes what counts as a duplicate, so the index moves with it: a junction carrying
  an effective date is unique on the two foreign keys **and** the date, which lets a person be
  assigned to the same shift again later in their employment while still refusing a true duplicate.
- **What a junction must not carry is transaction data** — quantities, amounts, prices, or the
  details of an event that happened. Those belong to the event's own table, which may itself
  reference the junction. The test: does the column describe **the link**, or does it record
  **something that happened**?

Applying the test:

| Column on a junction | What it describes | Legitimate? |
|---|---|---|
| `EffectiveDate` / `EndDate` | When the pairing started and stopped | Yes — attributes of the link |
| `AssignmentRole` | What kind of association this is | Yes |
| `QuantityOrdered`, `UnitPrice` | An event's details | No — a transaction, belongs elsewhere |

---

## 4. Field / column naming

- **Primary key:** `[Entity]ID` — `IndividualID`, `ProjectID`. No `pk`/`fk` prefixes on columns.
- **Foreign key:** the `[ReferencedEntity]ID` of the PK it references — a FK to `tblProject.ProjectID`
  is `ProjectID` on the child. When ambiguous in a query, alias it (`p.ProjectID`); do not rename.
- **FK to a lookup table — qualify with the entity:** `ProjectStatusID`, `StepStatusID` — **never
  bare `StatusID`.** Consistency of the qualification pattern outranks the brevity of a bare FK name.
- All field names **PascalCase, no underscores**.

---

## 5. Qualified field names (the core rule)

**Never use an unqualified common English noun as a field name.** Always qualify with entity,
domain, or purpose. Two tiers:

**Tier 1 — Reserved words (hard prohibition).** Reserved in Access (Jet/ACE), T-SQL, or the
ODBC/ISO standard; bare use causes parser errors or ODBC failures on linked tables. **These are
examples, not a complete list — and no complete list exists.** The Access database engine, SQL
Server, and the ODBC standard each reserve a different set of words, and each of them adds more
over time. Do not use this as a checklist to clear a name against:
`Name`, `Date`, `Time`, `Timestamp`, `Description`, `Note`, `Text`, `Memo`, `Type`, `Value`,
`Number`, `Level`, `Key`, `Field`, `Group`, `Order`, `Index`, `Table`, `View`, `User`, `Schema`,
`Image`, `Password`, `Count`, `Size`.

**Tier 2 — Ambiguous common nouns (strong avoidance).** Not reserved, but semantically empty
without a qualifier (several are SQL Server future keywords): `Status`, `Category`, `Title`,
`Code`, `Label`, `Flag`, `Comment`, `Address`, `Amount`, `Total`, `Price`, `Active`, `State`,
`Role`, `Sequence`, `Result`, `Class`, `Source`, `Owner`, `Rank`, `Path`, `Reason`, `Body`,
`Subject`.

Qualify with entity or purpose: `ProjectStatus`, `ProductCategory`, `RecordLabel`,
`StreetAddress`, `CancellationReason`, `SortOrder`.

> **Test:** *Would a reader in a query result know what this field refers to without seeing the
> table name?* If no, qualify it.
>
> **Structural test:** *Is the field name a single word you would find in an ordinary dictionary?*
> If yes, treat it as reserved whether or not it appears above. Reserved words are drawn from
> exactly that set of words, so this catches the ones no list has yet.

You never need to establish whether a particular word is reserved, because the qualified name is
required either way. The lists explain **why** the rule exists; the two tests above are **how** it
is applied. **Both tiers are handled the same way — qualify, always.** They differ only in what
goes wrong if you don't: a parser or ODBC failure for Tier 1, ambiguity for Tier 2. That is why the
Tier 1 list being incomplete does not matter.

This applies to Access local tables and SQL Server columns equally — especially for SQL Server
tables linked into Access via ODBC, where both reserved-word lists are active at once.

---

## 6. Data types

### 6.1 Access (local tables)

Use the Access type vocabulary: `AutoNumber`, `Long`, `Integer`, `Byte`, `Single`, `Double`,
`Currency`, `Text(n)`, `Memo`, `Date/Time`, `Boolean`. (This matches the field-spec vocabulary in
`templates/_template-schema.md` §5.)

### 6.2 SQL Server

- **Strings:** `NVARCHAR` universally. Use a defined maximum (`NVARCHAR(100)`, `NVARCHAR(500)`)
  where a practical bound exists; `NVARCHAR(MAX)` for indeterminate free text (notes, descriptions).
- **Dates:** `DATE` (date only); `DATETIME` (the default here for date+time — Access-safe);
  `DATETIME2` only when Access will never touch the table.
- **Identity PK:** `INT` (raise to `BIGINT` only where the row count genuinely requires it).

### 6.3 Index & constraint naming (SQL Server)

| Object | Pattern | Example |
|---|---|---|
| Primary key | `PK_tableName` | `PK_tblProject` |
| Foreign key | `FK_childTable_parentTable_columnName` | `FK_tblStep_tblProject_ProjectID` |
| Unique constraint | `UQ_tableName_columnName` | `UQ_tblProject_ProjectName` |
| Check constraint | `CHK_tableName_columnName` | `CHK_tblStep_StepStatusID` |
| Default constraint | `DF_tableName_columnName` | `DF_tblProject_CreatedDate` |
| Unique index | `UIX_tableName_leadingColumn` | `UIX_tblProject_ProjectName` |
| Non-clustered index | `IX_tableName_leadingColumn` | `IX_tblStep_ProjectID` |

Composite indexes are named by leading column only.

### 6.4 Column ordering in `CREATE TABLE`

1. **Identity PK** (`[Entity]ID`) — always first.
2. **Business/data columns** — identifying before qualifying (`ProjectName` before `ProjectDescription`).
3. **Audit columns** — always last (see `audit-columns.md`).

---

## 7. VBA variable and constant names

A variable's name starts with a prefix for its type, then the value in PascalCase.

| Prefix | Type | Example |
|---|---|---|
| `str` | String | `strSQL`, `strWhere` |
| `lng` | Long | `lngIndividualID` |
| `int` | Integer | `intIndex` |
| `boo` | Boolean | `booEnabled` |
| `dt` | Date/Time | `dtMailedDate` |
| `dbl` | Double | `dblValue` |
| `db` | Database object | `db As DAO.Database` |
| `rst` | Recordset | `rst As DAO.Recordset` |
| `ws` | Workspace | `ws As DAO.Workspace` |
| `qdf` | QueryDef | `qdf As DAO.QueryDef` |
| `tdf` | TableDef | `tdf As DAO.TableDef` |
| `fld` | Field | `fld As DAO.Field` |
| `prp` | Property | `prp As DAO.Property` |
| `ctrl` | Control | `ctrl As Control` |
| `frm` | Form | `frm As Form` |
| `rpt` | Report | `rpt As Report` |
| `varX` | Variant (For Each loop) | `varX As Variant` |
| `m` | Private class field | `mForm` |

Every object variable carries its type's prefix. `boo` is the only Boolean prefix. Constants are PascalCase: `Private Const MaxRetries As Long = 3`. An Enum's members
take no prefix (`design-principles.md`, *Name the fixed numbers*).
