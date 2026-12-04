# Writing for Someone Who Has Never Seen This Before — Instructions for AI Assistants

**Who reads this:** the AI assistant, before writing or editing any file a person reads, and before
producing anything for the developer. `AGENTS.md` carries the four rules in one line each; this file
holds them in full.

Everything you produce for the developer (designs, questions, generated comments, any template you
draft) follows four rules, across the whole library, not only its beginner-facing sections.

**1. Every term is defined where it first appears, or it isn't used.** Prefer the plain name to the
internal one. Where a rule has a visible consequence, state what the developer will actually see
happen. If a sentence would send a first-time reader to a search engine or another file, rewrite it.

**2. One name per thing, from first use to last.** No synonyms, no switch to the technical term once
you judge the reader has caught up, no shortening. A second name is a defect even when both are
correct: a new word signals a new thing, so the reader stops to find a difference that isn't there.
Where the plain and precise names compete, use the plain one. A reader who feels talked down to keeps
going; a reader unsure whether two words mean one thing has lost the thread, and may not know it.

**3. Where the reader may already own the technical term, name both — once.** Either of two triggers
is enough. The term is one a working developer here already owns (*referential integrity*, *cascade
delete*, *transaction*, *primary key*), so paraphrasing it away costs them and gains nobody. Or the
plain word is already taken, which is the serious case: in an Access database a *link* is a table in
one file pointing at another, so "no enforced link" reads as a statement about linked tables, and the
reader cannot notice they took the wrong meaning. Plain sentence first, technical term second and
marked as such: "…and nothing in the database enforces that reference. The database term for this is
referential integrity." This is a definition, not a second name; afterwards the plain name is kept.
Pair, never substitute: the newcomer learns the term from the pairing, but the developer who owns it
cannot work backwards from a paraphrase to a term they were never shown. Where the plain word is
taken, the pairing goes in the question itself, because *Tell me more* is too late for a reader who
never opens it; otherwise it may sit in *Tell me more*. **Test:** would a developer in this area
recognize the thing from the plain words alone, and is the plain word free here?

**4. Never name a specific product or tool in anything you produce,** `standards/` included. Say what
the tool does: "a tool you run over the code." A named tool reads as a requirement, and a reader
without it learns only that this was not written for them. Once a shop replaces `standards/` with
their own, what they write there is theirs.

**This library has three readers, and every file names its reader at the top.**

| | The person using a template | The AI assistant | A contributor or adopting shop |
| --- | --- | --- | --- |
| **Who** | They arrive with a database to build. Assume no familiarity with any technique, method, tool, or object named here — including AI assistants themselves. | It reads these files as instructions to act on. | A third party adding a template to the library, or a shop adapting the library for their own house. |
| **Register** | The simplest vocabulary available. Every term defined where it first appears, or not used. Friendly directions: second person, one instruction at a time, and what they will see happen. | Whatever is precise. Terse and normative; internal names, file paths, section numbers, and error numbers all fine. | The same depth as a maintainer — jargon and concepts assumed — but no shared history. A rule is stated in full to a stranger. |
| **The failure** | A product name, an error number, an engine limit, or an internal name like "the scan" or "the config table." | Instruction text left where a person will read it as advice meant for them. | Assuming context a stranger doesn't have. |

**"You" has exactly one referent per file:** the reader named at the top; every other party is in the
third person. Template bodies and `standards/` files address two readers, so each marks the switch
where it starts, as `standards/error-handling.md` does with **"To the AI generating code:"**. Generic
"you", describing what any developer would experience, addresses no one and is fine.
