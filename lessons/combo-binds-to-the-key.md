---
id: combo-binds-to-the-key
mechanism: form-building
kind: guardrail
confidence: Observed
status: active
lesson: A combo or list box whose value identifies a record must have the record's key as its bound column. Decide the BoundColumn by finding the key in the row source, never by a column's position; the key is first by convention only. Three counts differ. The BoundColumn property counts columns from 1, and 0 stores the selected row's position in the list (ListIndex), never a column's value. Column(n) counts from 0. Saved form text writes one less than the property; no line or 0 for the first column, 1 for the second, -1 for the row position. Read another column by Column(n) only to extract a value from the selected row, never to identify the record. Check a binding by selecting a row the way a user does, then looking up the record by the control's Value and comparing it with the row selected; a check that sets Value in code passes even when the binding is wrong.
applies_when: A build creates or changes a combo or list box whose value a filter, a lookup, or a key field uses, by property or through saved form text.
evidence: Tested by tool on 2026-12-17 with a three-column row source (key, name, code), key first. Saved form text wrote property 1 as no line, 2 as "BoundColumn =1", 3 as "=2" and 0 as "=-1"; loading "=0" gave property 1, "=1" gave 2, "=2" gave 3. Bound to the key, selecting the third row and setting Value = 3 in code both filtered correctly. Bound to the name, selecting the row gave the name as Value; a filter built for the key raised error 3075, and behind a number check applied no filter at all, while setting Value = 3 in code passed. Bound to 0, selecting the third row gave Value = 2 and the filter silently returned another employee's records. In Josef Pötzl's experiment, three agent builds bound an employee combo to the name; every check in those builds set the value in code and passed. Newcomers to Access also bind to the shown name on purpose, a second cause with the same symptom.
environment:
- Access, Microsoft 365, 32-bit, tested by tool 2026-12-17.
sources:
- Josef Pötzl's agent experiment, report section 6.2 (https://github.com/AccessCodeLib)
- George, binding to the shown value on purpose (a common newcomer choice); the key, not column order, decides the binding
- George, test database BoundColumn_2026-12-17
confirmations:
- tool test 2026-12-17
contradictions: []
---
