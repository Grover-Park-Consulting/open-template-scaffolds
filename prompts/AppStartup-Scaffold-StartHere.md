Before anything else, read `AGENTS.md` in the Open Template Scaffolds folder and follow it; it governs this run.

Build application startup and back-end relinking into my Access database using the scaffold route.

Outcome: my front end opens by itself and finds its data file — reconnecting to it without saying
anything if it moved, or asking me where it went if it can't find it on its own, and refusing a file
that isn't this application's data. Where the data file is kept behind a database password, I'm asked
for it once, while this is being set up, and never again after that. Once the data can be reached, my
application's shared and per-person folders are confirmed or created, and then my startup screen opens.

Scaffold route: the template ships the procedures already written. The parts that depend on my
setup are marked in the template. Do not fill any of them in on your own: show me each one, say
what you would put there and why, and wait for my answer. My standards tell you the rules to apply
to what I approve; they do not decide the marked parts for you. (Outcome-first is the other route:
the template sets
the finished condition and no code, and you choose the structure yourself.)

Resources, relative to the Open Template Scaffolds folder:
templates/app-startup/app-startup-scaffold.md (the template), standards/ (my conventions),
README.md and templates/_template-schema.md for the rest.

A build is successful when all validation checks run and pass.
