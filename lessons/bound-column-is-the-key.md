---
id: bound-column-is-the-key
mechanism: form-building
kind: guardrail
confidence: Observed
status: active
lesson: Decide first what a combo or list box's value means to the application. Where it identifies a record, the value is that record's key, so the bound column is whichever column of the row source holds the key, found by name and never assumed from position; the key is first by convention only. Read other columns only to extract a value from the selected row, never to identify the record. Check by choosing a row as a user does and confirming the value finds that row's record. Platform facts. The BoundColumn property counts columns from 1, and 0 makes the value the selected row's position in the list (ListIndex), never a column's value. Column(n) counts from 0. Saved form text writes one less than the property, with no line for the first column and -1 for the row position. A tool that reads a control from the exported form text reports the text's number, not the property's, so confirm the bound column by reading the control's BoundColumn property from the open form. A value set in code bypasses the binding, so a check that sets it passes when the binding is wrong.
applies_when: A build creates or changes a combo or list box whose value a filter, a lookup, or a key field uses, by property or through saved form text.
evidence: Tested by tool on 2026-12-17 with a three-column row source (key, name, code), key first. Saved form text wrote property 1 as no line, 2 as "BoundColumn =1", 3 as "=2" and 0 as "=-1"; loading "=0" gave property 1, "=1" gave 2, "=2" gave 3. Bound to the key, selecting the third row and setting Value = 3 in code both filtered correctly. Bound to the name, selecting the row gave the name as Value; a filter built for the key raised error 3075, and behind a number check applied no filter at all, while setting Value = 3 in code passed. Bound to 0, selecting the third row gave Value = 2 and the filter silently returned another employee's records. In Josef Pötzl's experiment, three agent builds bound an employee combo to the name; every check in those builds set the value in code and passed. Josef Pötzl reported on 2026-12-28 that the MCP-Access tool access_get_control returned "BoundColumn =1" for a combo whose property was 2; the source of MCP-Access 0.7.68 confirms that it reads the exported text. In his two follow-up runs, one each, the form written as text had both combos wrong until the agent read the properties from the open form, and the form built directly in Access had both right the first time. Newcomers to Access also bind to the shown name on purpose, a second cause with the same symptom.
environment:
- Access, Microsoft 365, 32-bit, tested by tool 2026-12-17.
sources:
- Josef Pötzl's agent experiment, report section 5.2, point 4 (https://github.com/AccessCodeLib)
- George, binding to the shown value on purpose (a common newcomer choice); the key, not column order, decides the binding
- George, test database BoundColumn_2026-12-17
- Josef Pötzl, Access World Forums, 2026-12-28, the control-reading tool and the two follow-up runs
confirmations:
- tool test 2026-12-17
- Josef Pötzl, two runs, 2026-12-28
contradictions: []
---
