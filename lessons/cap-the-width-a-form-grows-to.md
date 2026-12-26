---
id: cap-the-width-a-form-grows-to
mechanism: form-building
kind: guardrail
confidence: Observed
status: active
lesson: Decide the widest a list or form is useful, from what its columns need, and stop widening there. Give space beyond that to height, or leave it empty. A minimum width is not enough; set the maximum too. Check with tabbed documents, in a window whose `InsideWidth` is over 33,500 twips, and confirm that no error appears and the width stops where decided. Platform facts. The typed members `Width`, `Left`, `Top` and `Height` hold at most 32,767 twips (about 22.75 inches). Setting a larger value raises error 6, Overflow; reading a larger one returns 32,767 with no error. `InsideWidth` is not limited this way, so a width calculated from it can overflow. With tabbed documents, a form opens at the full width available in the Access window, whatever its design width, and setting `InsideWidth` in code does not change it. That width in twips is pixels × 1,440 ÷ the display's dpi, so it depends on resolution and scaling, not on the monitor's physical size; a 3840-pixel screen at 125% is 46,080 twips. With overlapping windows, a form that is not maximized opens at its design width. From Access 16.0.20430.20146, forms can be up to 2,000 inches (2,880,000 twips) wide, and `Properties("Width").Value` sets and reads the full value; likewise `Left`, `Top` and `Height`. Hold these values in Long. Earlier versions cannot open a form saved larger than the old limits. A control anchored to stretch across raises no error, but has no maximum and widens as far as the window does.
applies_when: A form's lists or other controls widen with the window, by code or by anchoring, or VBA sets or reads a control's size or position.
evidence: In an agent build, Form_Resize code set a filter box and three lists to the window's inside width, with a minimum and no maximum. On George's 28-inch monitor (3840 × 2160 at 125% scaling), with tabbed documents, on 2026-12-26 the calculated width was 38,664 twips and the form failed with Overflow. The agent's own checks had not opened a window that wide. Reproduced by tool the same day at an inside width of 39,060. In Form view, the typed members raised error 6 for a control's Width and Left and for the section's Height; the Properties collection accepted the same values and read them back as Long, while the typed members then read 32,767. The same layout code with every size set through Properties ran cleanly at 39,060. In that copy, designed at 14,400 twips, only the document window setting was then changed; with tabbed documents `InsideWidth` was 24,060 in a 2,400-pixel Access window and 39,060 in a 3,650-pixel one, and with overlapping windows it was 14,400 in both. A second build that used anchoring raised no error at 39,312, but its list stretched across nearly the whole window, far wider than its columns needed. George's ruling was that the form should not have been set that wide in any event; the size limit comes second.
environment:
- Access, Microsoft 365, 32-bit, build 16.0.20729, tested by hand and by tool 2026-12-26.
sources:
- George, hand test on a 28-inch monitor and the observation about tabbed documents 2026-12-26
- Microsoft Access blog, Build bigger forms in Microsoft Access (https://techcommunity.microsoft.com/blog/accessblog/build-bigger-forms-in-microsoft-access/4562683)
- Josef Pötzl's order dashboard task, two agent builds run by George 2026-12-26 (https://github.com/AccessCodeLib)
confirmations:
- hand test 2026-12-26
- tool test 2026-12-26 (NWT1_FE_width1235)
contradictions: []
---
