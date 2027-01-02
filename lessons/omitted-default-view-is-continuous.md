---
id: omitted-default-view-is-continuous
mechanism: form-building
kind: guardrail
confidence: Observed
status: active
lesson: "Intent. A form opens in the view its use calls for: one record at a time, or a list of records, with no message. Platform facts. In saved form text, a missing DefaultView line means Continuous Forms; 0 is Single Form, 2 is Datasheet and 5 is Split Form. Importing text without the line raises no error. Continuous Forms view doesn't support subforms. When a user opens such a form, Access shows a message, then opens it as Single Form. The saved form stays Continuous unless that change is saved. Opened through automation, the form may show no message, and the open form's DefaultView reads 0. Read in Design view, it gives the saved value, 1. Test. The saved DefaultView, read in Design view, is the intended one. Opened in Access as a user opens it, the form shows no message."
applies_when: A build writes or edits a form as text.
evidence: "In an agent build of Josef Pötzl's order dashboard task, a form with subforms was written as text without DefaultView. It was saved as Continuous Forms, and George found on 2026-12-26 that it did not open as delivered; the agent had reported no problem. Tested by tool on 2027-01-02 in a new database. Access wrote 0, 2 and 5 for Single Form, Datasheet and Split Form, and no line for Continuous Forms. A form imported without the line, by LoadFromText and by an Access MCP server's import tool, read 1 in Design view, with no error. With a subform, the same text opened under automation with no message and DefaultView read 0 while it was open; closed without saving, it read 1 again. In Access started normally, as the startup form and from VBA, it showed \"A form with a subform object can't have its DefaultView property set to Continuous Forms\" and \"Microsoft Access will reset the property to Single Form\", then opened; OpenForm raised no error. The same form with DefaultView 0 showed no message. The test form opened after the message, so why the original did not open is not fully explained."
environment:
- Access, Microsoft 365, 32-bit, tested by tool 2027-01-02.
sources:
- Josef Pötzl's order dashboard task, agent build run by George 2026-12-26 (https://github.com/AccessCodeLib)
- George, hand test 2026-12-26
- tool test 2027-01-02 (DefaultView_2027-01-02)
confirmations:
- tool test 2027-01-02
contradictions: []
---
