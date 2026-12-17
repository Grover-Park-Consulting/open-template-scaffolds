# Human-Facing Text Freeze

**Who reads this:** any AI assistant working in this repository, before editing any of the files
listed below. **Anyone else:** this records a standing rule George put in place on the library's
own wording — read it to see what it means for text you might otherwise expect to be touched
freely.

## The rule

> **On the `v2` branch, the freeze is lifted for every file, for as long as version 2 is being
> built.** George, 2026-11-28: "For V2, permanently lift the freeze on our documents while we're
> making significant improvements to it." Edits there still need George's approval of the text, as
> every edit does; they need no lift and no entry below. The freeze still applies on `main`. When
> version 2 is released, George decides which files are frozen again.

The files listed under **Frozen files** carry a soft freeze, set by George on 2026-08-26 after a
file-by-file readability pass. His own words at the time: *"I am very happy with the current
human-facing language we are using now. I believe, in fact, that we should freeze these files and
only allow revisions if you or I find an error that has to be corrected."*

**What this prohibits:** rewording, tightening, "improving," or retroactively restyling any of the
text in these files. If a style decision is made later — a better term, a cleaner sentence shape, a
new convention — **it does not travel backwards into these files.** Do not propose an edit to a
frozen file on the grounds that it now reads better, is more consistent with something else, or
could be tightened.

**What this allows:** correcting an outright error. George: *"we reserve the right to correct an
outright error if one ever surfaces."* The reason the freeze exists at all — in his words, *"It
means I can't have a brain fart and change something tomorrow"* — binds him as much as it binds
any assistant. A passing remark is not a lift. **Get explicit sign-off on the specific correction,
with the error stated, before editing.** Do not infer approval from silence, from the shape of a
task you were given, or from the fact that the fix seems obviously right.

**The line between an error and a preference:**

- **Error — worth raising.** Broken markup that changes what renders. An instruction that sends a
  reader somewhere wrong. A claim the files themselves don't support. A name that contradicts the
  same thing's name elsewhere. A cross-reference pointing at the wrong step or section. A typo.
- **Preference — do not raise it.** Shorter phrasing. A word you'd have chosen differently.
  Restructuring a paragraph. A voice inconsistency no reader would actually trip over.

**Two byte-identical blocks live inside the frozen set** — a fix to either must be applied to every
copy in the same pass, or not at all:

1. The shared header block across the eight `standards/` files, from `**Who reads this:**` through
   the closing line that names `README.md` as listing all seven — `standards/README.md` carries the
   same block minus that closing line, which would otherwise link to itself.
2. Everything from `### Instructions to the AI` to end of file, in both
   `prompts/BuildNewTables-StartHere.md` and `examples/northwind-stocktake/prompt.md`.

## Frozen files

The 2026-08-26 pass covered these 18 files:

- `README.md`
- `WELCOME.md`
- `standards/audit-columns.md`
- `standards/design-principles.md`
- `standards/error-handling.md`
- `standards/form-conventions.md`
- `standards/naming-conventions.md`
- `standards/query-style.md`
- `standards/startup-conventions.md`
- `standards/README.md`
- `templates/_template-schema.md`
- `prompts/BuildNewTables-StartHere.md`
- `mcp-server/README.md`
- `mcp-server/server.py` — name lines only, not the whole file
- `mcp-server/setup.ps1` — name lines only, not the whole file
- `templates/errors/error-logging-scaffold.md`
- `examples/northwind-stocktake/prompt.md`
- `examples/northwind-stocktake/output.md`

**`AGENTS.md` is not in this list,** nor are the one-line `CLAUDE.md` and `GEMINI.md` that point to it. It is project instructions, not part of the readability pass,
and has never needed a lift.

**The three `templates/audit/` files are not in this list either**, and whether they should be was
never settled explicitly — one lift was granted for them anyway on 2026-09-07, on the asker's own
reading that the freeze covered them. Treat them as outside the freeze unless George says otherwise
for a specific edit.

## Lifts already granted

Every lift so far was granted for a specific, stated edit — never as a standing exception. Recorded
so an assistant doesn't mistake old grounds for new permission:

- 2026-09-04 (×2): one addition to `templates/_template-schema.md` §1, one addition to
  `standards/error-handling.md` (a new closing section). Additions only, not rewording.
- 2026-09-07: `templates/audit/audit-logging-lite-outcome-first.md` and
  `audit-logging-lite-schema.md` — the Replication ID design, including a genuine reword of two
  entries, not just an addition. (These two files sit inside the unsettled audit-templates question
  above.)
- 2026-09-21 (×3 across two sessions same day): a `README.md` table-row rewrite (whole-row replace,
  justified by the row actively misleading the reader — not by preference); an addition to
  `templates/errors/error-logging-scaffold.md`; and a whole-row rewrite of
  `templates/_template-schema.md` §2's `warnings` row, granted because the *existing* wording was
  shown to cause a real misreading, not because a better wording was proposed.

- 2026-10-02 (×1): `standards/error-handling.md`. The "Substituting your own logger" instructions
  directed the very merge that produced a handler whose `Resume Cleanup` never ran (a re-raising
  host handler never returns). Replaced with a logger-or-handler test and a section on accepting a
  host's own handler, plus one sentence in "What a conforming build looks like". A correction of
  an error, not a rewording.

- 2026-10-02 (×1): `templates/_template-schema.md` §4.2 item 8. The wording "refused, not silently
  truncated" hid a route-dependent behavior: a bound form or recordset refuses an over-long value, and
  a SQL `INSERT` stores the first n characters without an error, which a build record showed passing
  the check on one route and failing it on the other. One sentence added, naming the route; the same
  sentence added to the five schema checks that repeat the rule. An addition, not a rewording.

- 2026-10-02 (×1): `standards/error-handling.md`, "Line numbering". Two bullets added: number only
  statements that can fail (a numbered declaration makes `Erl` report the declaration's number,
  shown by a probe), and read `Erl` on the handler's first statement (George's own long
  experience). The standard said nothing on either, and a build numbered a `Dim`. An addition, not a
  rewording.

- 2026-10-05 (×1): `standards/error-handling.md`, "Transaction guard" and conformance check 8. The
  stated reason (writes through `CurrentDb` escape a transaction begun on `Workspaces(0)`) was
  contradicted by a three-repeat test on 2026-10-04: coverage follows the workspace, not the
  `Database` object. Reason rewritten as an observed account; the `ws.Databases(0)` instruction
  stands. The same claim was corrected in `templates/stocktakescan/stocktake-scan-scaffold.md` and
  `stocktake-scan-outcome-first.md`, neither of which is frozen. A correction of an error, not a
  rewording.

- 2026-10-05 (×1): `README.md`, the Access MCP server paragraph. One addition: a sixth, optional
  ability (opening an existing database with its startup skipped), disclosed because the library now
  relies on it by default and a server without it falls back to asking the developer. The five
  required abilities are unchanged. The matching sentence was added to `CLAUDE.md`, which is not
  frozen. An addition, not a rewording.

- 2026-10-05 (×1): `standards/error-handling.md`, "Line numbering". One bullet added: the
  `Cleanup:` and `errHandler:` lines may be left unnumbered, and `Erl` then still reports the failing
  line. The section's skeleton numbers those lines and said nothing on leaving them out, while a
  build that left them unnumbered worked. An addition, not a rewording.

- 2026-10-06 (×1): `templates/_template-schema.md` §12.2, the build-record checklist rule. Two
  additions: a check marked not applicable is confirmed and recorded `Result: PASSED` (two cold
  builds each had to invent this, since the rule allowed only two outcomes), and a check that forces
  two writers to collide counts only if its protection-off control failed or was stopped by a named
  engine lock (two cold builds counted race checks whose controls could not fail). Additions, not
  rewording.

- 2026-10-06 (×1, later): `templates/_template-schema.md` §12.2 and §4.2 item 8. §12.2 gains one
  sentence: a check tests the routes the build made, and what the engine does on other routes is a
  fact, not a check. §4.2 item 8's route sentence is replaced: test every route the build writes by
  and only those, compare definitions before copying existing rows, and a SQL `INSERT` the build does
  not make is a platform fact. Grounds: the old wording let two checks test a door no build owns,
  producing a `NOT PASSED` no build could ever clear. A correction of an error.

- 2026-10-07 (×1): `standards/error-handling.md`, the "Trivial delegates" sentence. It exempted only
  a one-liner that calls another procedure, while the practice (and George's standing rule) also
  exempts a one-line helper that cannot realistically fail; a build's header comment claimed "every
  procedure" had a handler and was inaccurate beside two such helpers. Reworded to "Trivial
  one-liners" with both cases. A correction of an error.

- 2026-10-08 (×1): `README.md`, the Access MCP server paragraph. One sentence corrected (it said a
  connected server meant a yes-or-no question on using it; the approval question now offers three
  endings, one of them the design only), and one paragraph added: why the library does not build
  through an assistant's own command line driving Access (George's ruling, safety). Grounds: a ruling
  made that day and a sentence the method change made false. A correction and an addition.

- **2026-10-06, wholesale, for the architecture review (George).** Every frozen file may be edited
  while the review that delivers platform facts to a build at the moment of use is open. Grounds: a
  redesign of how knowledge reaches a build touches the schema, the README and the server together,
  and per-edit lifts would fragment it. Each edit still goes through George's approval. The freeze is
  restored, file list unchanged, when the review closes, and the closing date is added here.

- **2026-10-08, under the wholesale lift above, confirmed by George for the `get_template` unbundling
  (master template, step files, parts delivered one per call).** Grounds: the server's answer
  changes shape, so `templates/_template-schema.md` and `README.md` would describe it wrongly. The
  plan is `.claude/drafts/get-template-unbundling-draft-2026-10-08.md`; each edit's text is shown to
  George before it is committed.

- **2026-10-08, under the wholesale lift above, approved by George for fix 3 of the proving-run
  fixes.** `templates/_template-schema.md` §13's parts list gains the `standards-gate` part, which
  every run now receives second, after the master. Grounds: the server's parts changed, so the list
  would describe them wrongly. An addition and a renumbering, not a rewording.

- **2026-10-13, approved by George for the handover route (the `design` route renamed, and the
  design-spec-only / proposed-code / build endings).** Grounds: each sentence below describes a run
  that ends at the design, or code headed `UNVERIFIED`, which the method no longer says. The exact
  text was shown to George before editing; he supplied the heading in item 4. (1) `README.md` lines
  26, 113 and 215: what a run without an Access MCP server ends in. (2) `README.md` line 219: the
  heading is now "Why we don't support having your AI simply build through your computer's command
  line using COM automation" (George's wording), and the last sentence names proposed code and the
  design spec alone. (3) `mcp-server/README.md` line 12: same correction. (4) `templates/_template-schema.md`
  §3 (the form-text paragraph, `UNVERIFIED` becomes `PROPOSED CODE`) and §13's parts list item 6
  (`build-method` or `handover-method`). `mcp-server/server.py` changed in docstrings, the route
  error and `get_method` only, no name lines.

- **2026-10-15, approved by George: division is the method for every template.** One paragraph
  ("Every template is divided.") added to `templates/_template-schema.md` §13, before the parts list.
  Grounds: §13 describes division as a measure for large templates, which the rollout plan
  (`.claude/drafts/rollout-plan-division-2026-10-15.md`) replaces with one rule for all. An addition,
  not a rewording.

- **2026-10-15, approved by George: `templates/errors/error-logging-scaffold.md` divided** into a master
  and step files under the same rule. Text moved verbatim by line range; the only new text is the front
  matter (`version`, `steps`, `platform_facts` split) and one-line leads on the steps. Grounds: every
  template is divided. A restructuring, not a rewording.

- 2026-10-19 (×1 session, six files): George approved, item by item, additions drawn from his rebuilt
  lessons database. `standards/design-principles.md`: new section, *Name the fixed numbers* (Enums).
  `standards/form-conventions.md`: combo and list boxes take a named query as row source; new
  patterns All or One selector, Field help (optional), Locking by record state (optional).
  `standards/startup-conventions.md`: a subsection, the build writes the startup settings itself.
  `standards/error-handling.md`: Option 2's example loses its line numbers (the handler never reads
  `Erl`) with a note on the unused name constants, and the first line-numbering bullet follows. The
  Option 2 example is a correction, since its numbers did nothing; the rest are additions.

- 2026-10-29 (×1 session, three frozen files): George approved, item by item, additions drawn from a
  chapter on classes in a code library. `standards/naming-conventions.md`: new §1.3, a procedure name
  must not repeat elsewhere in the database or its references. `standards/design-principles.md`: new
  section, *Classes — when a class is justified*. `standards/startup-conventions.md`: §1 list line
  changed and new §6, the front end checks it is paired with the right back end. All additions.
  (`templates/_materialization.md`, not frozen, also gained the CRLF and read-back rules.)

- 2026-10-30 (×1), approved by George: `templates/_template-schema.md` §2 gains the
  `status_fingerprint` key and its `validate` rule (rule 8); `templates/errors/error-logging-scaffold.md`
  gains the key in its front matter (every template gains it). Grounds: a template edited after its
  status was set kept a stale status, and nothing flagged it. An addition, not a rewording.

- 2026-10-31 (×1), approved by George: `templates/_template-schema.md` §2's `status_fingerprint`
  row, and the `Status last determined` sentence in `templates/_maturity-criteria.md` §5, name the
  `template_status.py` command that writes the fingerprint, version, date and status. Grounds: the
  hand-copied fingerprint, date and version were bookkeeping a tool can do. Replaces the old
  wording of those two passages; no other text moves.

- **2026-11-18, wholesale for the AccessCodeLib adoption, approved by George.** Additions to
  `standards/query-style.md` (§4: SQL with parameters on a temporary QueryDef, locale-independent
  literals replacing the `#mm/dd/yyyy#` bullet, whole-last-day date ranges; §5: an empty value adds
  no condition), `standards/error-handling.md` (the propagating shape copies `Err` first and names
  itself in `Err.Source`; its example, the recovery idiom and condition 3 change to match), and
  `standards/README.md` (a new *Sources* section). Grounds: George chose to adopt these methods from
  AccessCodeLib (access-codelib.net, BSD 3-Clause) with the source credited in the code itself. The
  propagating-shape change also corrects an error: a test on 2026-11-18 showed the old example
  raising error 5 in place of the real error when its cleanup releases a class. Also approved the
  same day: `templates/errors/error-logging-scaffold.md`, the second `warnings` entry now names
  three values copied before the guard (`Err.Source` added), because the logger records the source
  path in a new `ErrorSource` column. A correction the change made necessary, not a rewording.

- **2026-11-19 (×1): `standards/README.md`, the `naming-conventions` row, approved by George.** Two
  words added: "VBA variable". Grounds: `naming-conventions.md` gained §7 (VBA variable and constant
  names) in the 2026-11-16 standards merge, and the row's description left it out.

- **2026-11-19 (×1): `standards/error-handling.md`, "Transaction guard" and its two later
  references, approved by George.** The guard flag `bInTrans` renamed `booInTrans`, with the same
  rename in both scaffolds' code (a name change only; no status review opened). Grounds: `boo` is
  the one Boolean prefix across the standards. Same day `standards/naming-conventions.md` §7
  dropped its "older prefixes" sentence.

- **2026-11-19 (×1): `templates/_template-schema.md`, the `platform_facts` row, approved by George.**
  Two sentences added: a child id (`parent.child`) and the `target` marker. Grounds: the server
  delivers facts in pieces and by platform since `ab565ad`, and the row described only whole facts.

- **2026-11-22 (×1): `templates/_template-schema.md` §13's parts list, approved by George.** The
  `lessons` part added as item 3 (the server has delivered it after the gate since the lesson store
  shipped; the list left it out), later items renumbered, and `design-standards` notes it carries the
  standards as the gate settled them. Grounds: the list described the parts wrongly. An addition and a
  renumbering, not a rewording.

- **2026-11-22 (×1 session, two files), approved by George: rules keyed on purpose, not on a
  keyword or a name.** `standards/error-handling.md`: option 2's line-number sentence, line-numbering
  bullet 1 and conformance condition 6 now key line numbers and `Erl` on whether the procedure's
  handler is designed to report where the error happened. Condition 6 had said every procedure with
  an `errHandler:` is numbered, contradicting option 2 and the bullet (missed in the 2026-10-19 lift).
  `standards/audit-columns.md`: the five columns go on tables a build creates or changes that hold
  the application's data, decided by what the table holds, never its `tbl`/`tlkp` prefix (which fails
  silently on unprefixed or suffix-named tables); administration tables and logs are exempt;
  attaching Data Macros is not a change; adding the columns to an untouched existing table is offered,
  not done. The reader-facing line 9 and the `USys` note follow. Corrections of errors.

- **2026-11-23 (×1), approved by George: the AI assistant names a template's mechanisms.**
  `templates/_template-schema.md` §13 parts list item 3. It said the `lessons` part carries what
  earlier builds learned about the mechanisms the template uses; no template could declare its
  mechanisms, so the part delivered only the lessons every build gets. The part now also carries the
  mechanism table, and the assistant names the template's mechanisms and calls `get_lessons`.
  Grounds: the list described the part wrongly.
- 2026-11-26, approved by George ("copy as recommended, lift the freeze"):
  `templates/_template-schema.md` §8.5 gains rule 6 (VS6) and §13 states that outcome-first
  templates receive their table template's design steps, that `build-standards` now carries
  `query-style` only, and that a divided `vba-scaffold` has a `00-procedures` design step.
  `templates/errors/error-logging-scaffold.md`: `00-procedures` added to `steps`,
  plus the version, date and fingerprint lines `template_status.py` writes; nothing else.
  Grounds: the 2026-11-24 trials found design-shaping text arriving after approval in 8 runs.
  Additions, and one corrected list.
- 2026-11-26, approved by George: `templates/_template-schema.md` §9, one sentence on form text,
  "headed `PROPOSED CODE`" becomes "marked as proposed code (method `handover-code`)". Grounds: the
  method no longer heads form text with that line, which its format cannot carry.
- 2026-11-26, approved by George ("approve the text of the standard"): `standards/error-handling.md`
  revised as a whole: one table choosing every handler from the procedure's role and the kind of
  error; refusals (`IsRefusal`), the answering and refusing shapes, deliberate raises by number range,
  `LogError` quiet option and reference, what never reaches a handler, the proofs, conditions 3 and
  10–14; constants in PascalCase (`ModuleName`, `ProcName`) by George's one-convention ruling.
  Grounds: the 2026-11-26 library-wide error review (`.claude/drafts/error-review-2026-11-26.md`).
- 2026-11-26, the same approval, carried through: `templates/_template-schema.md` §8.3 (every
  `errHandler` written in full and naming its shape, replacing "shown once and referenced"), §8.5
  rule 7 (VS7), §13 (the design step names each procedure's error-handling shape);
  `templates/errors/error-logging-scaffold.md` (its query-style line: the logger writes by a
  parameterised `INSERT`, never a recordset append). Grounds: the revised standard.
- 2026-11-26, approved by George (scaffold code to the standards): `templates/errors/error-logging-scaffold.md`,
  only the version, date and fingerprint lines `template_status.py` writes; its step files carry the
  code changes.
- 2026-11-27, approved by George: `standards/audit-columns.md`, the opening line ("the five extra
  columns" becomes "the extra columns") and the audit-set paragraphs: a table a build creates gets the
  columns; one it only adds fields or Data Macros to does not, unless the developer chooses them when
  asked. Removes "Changing a table means changing its fields." Grounds: three 2026-11-24 runs read
  the old text two ways on stocktake's `Products`.
- 2026-11-27, approved by George: `templates/_template-schema.md` §4.2's opening (removes the claim
  that a `vba-scaffold` or `form-spec` defers its checklist to an outcome-first template), §9.5 rule 6
  and new §9.6, the `form-spec` checklist in a `route: both` step. Grounds: the 2026-11-24 form runs
  had no checks to hand over, and step 2 of both form templates contradicted the method.
- 2026-12-17, approved by George: `standards/naming-conventions.md`, new §1.4, a procedure that serves
  one form stays Private in it or carries its domain in its name. Grounds: in 4 of Josef Pötzl's 6
  OTS runs, one form's logic went into public procedures with general names. An addition.

**None of these lifts generalize.** A lift granted for one file, one row, or one addition is not
evidence the freeze is loosening generally — get a fresh ruling for the next edit, every time.

## If you think you've found an error in a frozen file

1. State what's wrong and why it's an error, not a preference, using the test above.
2. Show the specific text — quote it, don't summarize it or point at a section number.
3. Wait for explicit approval before editing. Silence, a broad task assignment, or the fix seeming
   obvious are not approval.
