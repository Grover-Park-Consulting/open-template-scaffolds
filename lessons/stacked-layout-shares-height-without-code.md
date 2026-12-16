---
id: stacked-layout-shares-height-without-code
mechanism: form-building
kind: guardrail
confidence: Observed
status: active
lesson: Controls in a stacked control layout (Arrange > Stacked) share a form's extra height without code. Every control in the layout anchored Stretch Down or Stretch Down and Across grows by an equal share, and the labels in the layout stay above their controls. Free-standing controls cannot do this, because each one anchors to the form's edges, and stretched together they overlap. Where stacked controls should share the height, put them in a stacked layout and anchor them; do not write Form_Resize code for it, which adds a procedure that can raise an error at the customer's site. Controls outside the layout do not move with it, and a stretching control can cover them.
applies_when: A form has two or more controls stacked vertically that should share extra height when the window grows.
evidence: In an agent build, the agent wrote Form_Resize code to split the height among three stacked list boxes, saying anchoring could not do it. The developer pointed out that a control layout can. George checked it by hand on 2026-12-16 in a test database. Three list boxes with labels were placed in a stacked layout and anchored Stretch Down, then Stretch Down and Across. They shared the height equally, the labels stayed above their lists, and nothing inside the layout overlapped. A control placed outside the layout was covered by a stretching list. Building the layout by tool (through the layout entries in form text) is not yet tested.
environment:
- Access, Microsoft 365, 32-bit, checked by hand 2026-12-16.
sources:
- Josef Pötzl's agent experiment, run 7 (https://github.com/AccessCodeLib)
- George, test database StackedAnchor_2026-12-16
confirmations:
- hand check 2026-12-16
contradictions: []
---
