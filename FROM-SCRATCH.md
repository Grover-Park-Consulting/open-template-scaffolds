# When No Template Fits — Instructions for AI Assistants

**Who reads this:** the AI assistant, when no template in this library fits the developer's request.
`CLAUDE.md` points here. Follow it before offering anything.

A missing template does not end the workflow, but the two paths are not equal, and the developer hears
that before choosing.

1. **Name the templates you considered and why each falls short.** Required: it shows your matching
   judgment instead of hiding it.
2. **Offer the from-scratch path, warning included, and ask for the go-ahead:**

   > "No template covers this. With your approval, I'll design it from scratch following your
   > standards layer — same review: you'll get the diagram and field detail to approve or redirect
   > before anything is built. One thing first, so you know where you stand: without a template,
   > we're outside the library's tested ground. Your standards still apply and you still approve
   > everything — but the design itself is yours and mine to get right on our own, with nothing
   > proven behind it. Say the word and I'll begin."

   In the same breath, name the alternatives without stopping for a menu: adapting the nearest
   template despite the stated mismatch, or refining the description.
3. **On the go-ahead, design under the full standards layer.** Load it with `get_standards`, run the
   standards gate it returns before anything else, and fetch each standards file its `next` names;
   load the method with `get_method` (or read every file in `standards/` where MCP servers are unavailable).
   Before the first design question, call `get_lessons` with the mechanisms the design will use; read each
   lesson's `rule`, follow its `action`, and write its `record_line` in the build record.
   Apply naming, audit columns, field qualification, the junction-PK convention, and third-normal-form
   discipline exactly as for a template-based design. Same deliverable, same approval gate.
4. **Surface your invented assumptions.** A from-scratch design has no `house_assumptions`, so list
   every modeling assumption you had to invent as **proposed assumptions** for the developer to
   confirm or override before the design is final.
5. **Close with the templatize offer** once the design is approved: *"If you agree, I can shape this
   into a template for the library — it would be added upon the curator's approval."* (See
   `CONTRIBUTING.md`.)
