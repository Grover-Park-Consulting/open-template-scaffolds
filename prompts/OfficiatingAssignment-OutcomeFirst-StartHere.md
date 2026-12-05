Before anything else, read `AGENTS.md` in the Open Template Scaffolds folder and follow it; it governs this run.

Build the active-official check, team and game-time validation, derived play level and age, the
applicable pay rate, and the photo file/folder handling into my sports officiating database using the
outcome-first route.

Outcome: an assignment can never reference an official who isn't active, a game can never be saved
against itself or with its end time before its start, a game's play level always reflects its home
team with nothing to recompute by hand, an official's age is always current and never stored, the pay
rate resolved for an assignment is always the one in force on the game's date, and picking a photo for
an official always lands in one shared, confirmed folder under a name that can't collide with anyone
else's.

Outcome-first route: the template sets the finished condition and ships no code; you choose the
structure and write it, under my standards. (Scaffold is the other route: the procedures come
written, with the parts that depend on my setup marked for me to decide with you.)

Resources, relative to the Open Template Scaffolds folder:
templates/scheduling-assignment/officiating-assignment-outcome-first.md (the template),
templates/scheduling-assignment/officiating-assignment-schema.md (paired tables),
standards/ (my conventions), README.md and templates/_template-schema.md for the rest.

A build is successful when all validation checks run and pass.
