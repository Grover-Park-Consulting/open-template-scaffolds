---
id: stacked-layout-shares-height-without-code
mechanism: form-building
kind: guardrail
confidence: Observed
status: active
lesson: Controls in a stacked control layout (Arrange > Stacked) share a form's extra height without code. Every control in the layout anchored Stretch Down or Stretch Down and Across grows by an equal share, and the labels in the layout stay above their controls. Free-standing controls cannot do this, because each one anchors to the form's edges, and stretched together they overlap. Where stacked controls should share the height, put them in a stacked layout and anchor them; do not write Form_Resize code for it, which adds a procedure that can raise an error at the customer's site. Controls outside the layout do not move with it, and a stretching control can cover them. When form text builds the layout, give each stretching control a `HeightStretch` value; the values set the shares (33 on each of three gives equal shares). Without them the first control takes all the extra height. Check the result on the open form, since a control's height read in code stays at its design value.
applies_when: A form has two or more controls stacked vertically that should share extra height when the window grows.
evidence: In an agent build, the agent wrote Form_Resize code to split the height among three stacked list boxes, saying anchoring could not do it. The developer pointed out that a control layout can. George checked it by hand on 2026-12-16 in a test database. Three list boxes with labels were placed in a stacked layout and anchored Stretch Down, then Stretch Down and Across. They shared the height equally, the labels stayed above their lists, and nothing inside the layout overlapped. A control placed outside the layout was covered by a stretching list. Built by tool on 2026-12-17 in a fresh database by importing form text; with `HeightStretch` 33 on each list the shares were equal; without it the first list took the extra height and the third went off screen; 50/25/25 split it about 2 to 1 to 1. Code read the design height in Form view throughout.
environment:
- Access, Microsoft 365, 32-bit, checked by hand 2026-12-16.
- Access, Microsoft 365, 32-bit, built by tool (form text imported through an Access MCP server) 2026-12-17.
sources:
- Josef Pötzl's agent experiment, run 7 (https://github.com/AccessCodeLib)
- George, test database StackedAnchor_2026-12-16
confirmations:
- hand check 2026-12-16
- tool build 2026-12-17 (StackedByTool_2026-12-17)
contradictions: []
---
