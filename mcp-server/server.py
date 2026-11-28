"""Open Template Scaffolds — the template library MCP server (thin).

A dependency-light Model Context Protocol server that exposes the library's
markdown templates to MCP-capable AI clients. The tool surface is built across
phase B3; this scaffold provides the foundation plus `list_templates` as a
proof of life.
"""

import re

try:
    # FastMCP ships as its own package from version 2 on.
    from fastmcp import FastMCP
except ImportError:
    # mcp 1.x bundled it; mcp 2.0 removed it. Kept so an existing install
    # that predates the split keeps working without a reinstall.
    from mcp.server.fastmcp import FastMCP

from library import (_METHOD_BUILD, _METHOD_EVERY_RUN, _METHOD_HANDOVER, GATE_PATH,
                     RESPONSE_LIMIT, ROUTES, SETTLED_NOTE, _sha, compose, iter_standards,
                     iter_templates, read_method, read_platform_facts, resolve_facts,
                     serialized_size,
                     settled_block, validate_library)

_STANDARD_ORDER = ("Fetch this before you draft any part of the design. Do not draft from what you "
                   "already know of these rules: the developer's copy may differ from the library's.")

mcp = FastMCP("open-template-scaffolds")

_META_KEYS = ("template", "title", "domain", "type", "status")


def _meta(front: dict) -> dict:
    """Project a template's front-matter to the metadata clients see."""
    return {key: front.get(key) for key in _META_KEYS}


def _intent(body: str) -> str:
    """Return the text of a template's '## Intent' section (empty if absent)."""
    out, capturing = [], False
    for line in body.splitlines():
        if line.lstrip().lower().startswith("## intent"):
            capturing = True
            continue
        if capturing and line.lstrip().startswith("## "):
            break
        if capturing:
            out.append(line)
    return " ".join(out).strip()


@mcp.tool()
def list_templates() -> list[dict]:
    """List the library's templates with their key metadata.

    Returns one entry per domain template (infrastructure files excluded).
    """
    return [_meta(front) for _, front, _ in iter_templates()]


_RANK = {"Likely": 0, "Possible": 1, "Unlikely": 2}

# A whole-phrase hit outranks any word-level hit inside the same tier.
_PHRASE = 1000

# Filler words carry no signal about what a template is for, and matching on them
# would rate every template against every sentence.
_STOPWORDS = frozenset(
    """a about all also an and any anything are as at be been being by can do does each every
    everything for from get got has have help how i in into is it its just like made make me
    more most much my need none nothing of on only or over please so some something that the
    their them then there these thing things this to up use using very want was what when
    where which who why will with would you your""".split()
)


def _terms(q: str) -> list[str]:
    """The searchable words of a query: three characters or more, no filler, no repeats.

    A trailing "s" is dropped so a plural finds its singular — "changes" becomes
    "change", which then matches "changed" as well.
    """
    seen, out = set(), []
    for w in re.findall(r"[a-z0-9]+", q):
        if len(w) < 3 or w in _STOPWORDS:
            continue
        if len(w) > 3 and w.endswith("s"):
            w = w[:-1]
        if w not in seen:
            seen.add(w)
            out.append(w)
    return out


def _word_hits(terms: list[str], haystack: str) -> list[str]:
    """Which terms start a word in `haystack`.

    Anchored at the start of a word, open at the end: "log" finds "logging" but
    not "catalog", and "old" does not find "scaffold". Matching an unanchored
    substring rates templates highly on accidental fragments.
    """
    return [t for t in terms if re.search(r"\b" + re.escape(t), haystack)]


def _relevance(q: str, front: dict, body: str):
    """Rate how query `q` (already lowercased) matches a template.

    The whole query is tried first, as a phrase. When that finds nothing, the
    query's individual words are tried, so a caller who describes a need in
    their own words is not told the library has nothing.

    Returns (relevance, matched_in, strength), or None when `q` matches nowhere.
    `strength` orders results inside a tier; it is not reported to the caller.

      - Likely   -> the phrase is in the template's identity (name / title /
                    domain), or every word of the query was found and at least
                    one of them in the identity.
      - Possible -> a whole-word phrase hit in the Intent, or at least half the
                    query's words found (the template is about it).
      - Unlikely -> an incidental substring of the phrase in the Intent (e.g. a
                    cross-reference to another template), or a minority of the
                    query's words.
    """
    identity = " ".join(str(front.get(k, "")) for k in ("template", "title", "domain")).lower()
    if q in identity:
        return "Likely", "name/title/domain", _PHRASE
    intent = _intent(body).lower()
    if re.search(r"\b" + re.escape(q) + r"\b", intent):
        return "Possible", "intent", _PHRASE

    # Word-level pass, so a caller who describes the need in their own words is
    # not told the library has nothing.
    terms = _terms(q)
    if terms:
        in_id = _word_hits(terms, identity)
        in_intent = _word_hits(terms, intent)
        matched = set(in_id) | set(in_intent)
        if matched:
            where = "name/title/domain + intent" if (in_id and in_intent) else (
                "name/title/domain" if in_id else "intent")
            note = f"{where} ({len(matched)} of {len(terms)} words)"
            if len(matched) == len(terms) and in_id:
                return "Likely", note, len(matched)
            if len(matched) * 2 >= len(terms):
                return "Possible", note, len(matched)
            return "Unlikely", note, len(matched)

    if q in intent:
        return "Unlikely", "intent (incidental)", 0
    return None


@mcp.tool()
def search_templates(query: str = "", domain: str = "", type: str = "") -> list[dict]:
    """Find templates by free-text query, domain, and/or type.

    Filters combine with AND: `domain` and `type` match the front-matter
    case-insensitively (exact); `query` is matched against the template's name,
    title, domain, and Intent.

    Every result carries a `relevance` rating — **Likely**, **Possible**, or
    **Unlikely** — plus a `matched_in` note saying where it hit, so the caller
    can weigh the weaker candidates rather than have them hidden or silently
    acted on. Results come back strongest-first. This tool only surfaces and
    rates candidates; whether any of them actually fit is the developer's call,
    not the tool's.

    With no free-text query, results are exact filter matches (rated Likely).
    When nothing matches at all, returns an empty list.
    """
    q = query.strip().lower()
    dom = domain.strip().lower()
    typ = type.strip().lower()
    results = []
    for _, front, body in iter_templates():
        if dom and dom != str(front.get("domain", "")).lower():
            continue
        if typ and typ != str(front.get("type", "")).lower():
            continue
        if q:
            rated = _relevance(q, front, body)
            if rated is None:
                continue
            relevance, matched_in, strength = rated
        else:
            relevance, matched_in, strength = "Likely", ("filter" if (dom or typ) else "all"), _PHRASE
        results.append(
            (_RANK[relevance], -strength,
             {**_meta(front), "relevance": relevance, "matched_in": matched_in})
        )
    # Strongest tier first, and inside a tier the entry that matched most of the query.
    results.sort(key=lambda r: (r[0], r[1]))
    return [r[2] for r in results]


def _route_or_raise(route: str) -> str:
    r = route.strip().lower()
    if r not in ROUTES:
        raise ValueError(f"route must be 'handover', 'build' or empty, not '{route}'.")
    return r


def _method_sections(ids: list[str]) -> tuple[list[dict], list[str]]:
    sections, _ = read_method()
    found = [{k: sections[m][k] for k in ("id", "heading", "content")} for m in ids if m in sections]
    return found, [m for m in ids if m not in sections]


@mcp.tool()
def get_template(template: str, route: str = "", have_method: bool = False) -> dict:
    """Return the first part of a chosen template: its master.

    Looks up `template` by its front-matter id (case-insensitive). Fetch a
    template one part at a time: this call gives the master, and every later
    part comes from `get_part`. Do none of a part's work before its answer
    arrives. Parts are small so that no answer is too large to be shown in
    full. This call returns the master: the full `front_matter`, the master `body`,
    the method the template's own features add, `parts` (every part of the run
    in order, with when to fetch each), `served`, and `next`, the call to make
    next and when. Fetch every later part with `get_part`, following `next`.

    The standards are not in this answer; they arrive as parts of their own
    (`design-standards`, `build-standards`), separately from the template, so a
    standard can be swapped without touching the template. Platform facts
    arrive as parts too: those the design depends on in `design-facts`, and
    those the code uses with the step that uses them.

    Pass `route="handover"` for a run where no Access MCP server is connected
    or the developer asked for a design spec only: the master lists the design
    phase, and the developer then chooses Proposed code or Design spec only.
    Pass `route="build"` for a run that builds, or leave it empty (the same as
    build). Pass
    `have_method=True` when `get_method` already ran in this run, so the method
    every run receives is not sent twice.

    This is a read/compose tool; it builds nothing. Anything named that has no
    match is reported under `standards_missing`, `platform_facts_missing` or
    `method_missing` rather than silently dropped. Raises ValueError for an
    unknown template id or route (use `list_templates` or `search_templates`
    to find valid ids).
    """
    return compose(template, "master", _route_or_raise(route), have_method)


@mcp.tool()
def get_part(template: str, part: str, route: str = "", target: str = "") -> dict:
    """Return one part of a template, named in the `parts` list `get_template` returned.

    Fetch the parts in order, each when its `when` says, by following the
    `next` in every answer. Do none of a part's work before its answer
    arrives, even if you already know how from another template or file.
    A part holds what the run needs at that point and
    nothing else: the standards the design follows, the platform facts it
    depends on, how the build is conducted, the standards the code follows, or
    one build step with the platform facts that step uses.

    A step's answer also lists `standards_in_force`: each standard that governs
    it, the part that carried its full text, and that standard's sections. If
    that text is no longer in front of you, fetch the part again before writing
    anything it governs.

    Every answer carries `served` (template, part, version and a short hash).
    Quote one line per part in the build record, with when it arrived; a part
    never fetched then shows.
    `next` is null after the last part. Pass the same `route` as the run's.
    Pass `target="access"` or `target="sqlserver"` once the developer has said
    which platform the tables are built on: platform facts for the other
    platform are then left out. Leave it empty until then; everything is sent.
    `next` carries `target` once given; pass it on.
    Raises ValueError for an unknown template, part, route or target.
    """
    return compose(template, part, _route_or_raise(route), target=target)


@mcp.tool()
def get_method(route: str = "", stage: str = "opening") -> dict:
    """Return the method a run follows: how it is conducted, from `templates/_method.md`.

    Call it first in every run, with `stage="opening"` (the default): it returns
    the method every run receives. The method for the chosen ending arrives
    later: for Build it, as the `build-method` part of a template; for
    Proposed code, as the `handover-method` part (route `handover`); on a run
    with no template (the from-scratch path), from this tool with
    `stage="build"` or `stage="handover"`. Read-only; builds nothing.

    Returns `{method: [{id, heading, content}], route, stage}`, plus
    `method_missing` when a mapped id has no section. Raises ValueError for an
    unknown route or stage.
    """
    rt = _route_or_raise(route)
    st = stage.strip().lower()
    if st == "opening":
        ids = list(_METHOD_EVERY_RUN)
    elif st == "build":
        ids = list(_METHOD_BUILD)
    elif st == "handover":
        ids = list(_METHOD_HANDOVER)
    else:
        raise ValueError(f"stage must be 'opening', 'build' or 'handover', not '{stage}'.")
    method, method_missing = _method_sections(ids)
    result = {"method": method, "route": rt, "stage": st}
    if method_missing:
        result["method_missing"] = method_missing
    return result


@mcp.tool()
def get_standards(standard: str = "") -> dict:
    """Return the active standards layer on its own — no template required.

    Plain version: this hands the AI the house rules by themselves. It exists
    for the from-scratch path: when no template fits and the developer approves
    a from-scratch design, that design must still follow the standards layer —
    naming, audit columns, error handling, query style, form conventions. This
    tool loads the layer without going through a template.

    With no argument it returns the standards gate, which a from-scratch run asks
    before anything else, and the names of the standards files, with `next`
    naming the first; it does not send every file at once, which would be too
    large to arrive whole. Pass a `standard` name (e.g. "naming-conventions")
    for that one file; its answer's `next` names the file after it. Any README
    in `standards/` is skipped — it maps the folder; it isn't a standard.
    Read-only: this builds nothing and changes nothing; the
    never-build-before-approval boundary is unaffected.

    Returns `{gate, gate_rule, served, names, count, next}` with no argument, and
    `{standards: [{name, content}], count, next}` for one name. Raises ValueError
    when a given name matches no standards file (the message lists what exists).
    """
    name = standard.strip().lower()
    entries = [{"name": n, "content": c} for n, c in iter_standards()]
    names = [e["name"] for e in entries]

    def _next(after: int) -> dict | None:
        if after + 1 >= len(names):
            return None
        return {"call": "get_standards", "standard": names[after + 1], "when": _STANDARD_ORDER}

    if not name:
        gate = GATE_PATH.read_text(encoding="utf-8")
        return {"gate": gate,
                "gate_rule": ("Run this gate before you ask the developer anything else, from this "
                              "text, not from what you know of it or have read elsewhere."),
                "settled": settled_block(), "settled_note": SETTLED_NOTE,
                "served": {"part": "standards-gate", "sha": _sha(gate)},
                "names": names, "count": len(names), "next": _next(-1)}
    lowered = [n.lower() for n in names]
    if name not in lowered:
        raise ValueError(
            f"No standards file named '{standard}'. "
            f"Available: {', '.join(names)}."
        )
    i = lowered.index(name)
    return {"standards": [entries[i]], "count": 1, "next": _next(i)}


@mcp.tool()
def get_lessons(mechanisms: list[str]) -> dict:
    """Return what earlier builds learned about the given mechanisms, with no template.

    Plain version: the library keeps short lessons about how Access and the build
    process behave, tagged by mechanism (for example error-handling, schema-migration).
    A run with a template receives its lessons as the template's `lessons` part. A run
    with no template, such as a from-scratch design, calls this once before the first
    design question, with the mechanism names it expects to use. Names are matched
    to the library's mechanism table, by canonical name or alias, ignoring case.

    Lessons for the mechanisms marked `always` are included whatever you pass. Read
    `rule` and follow it, and write `record_line` in the build record. The answer is
    `{status, note, lessons, mechanisms_unknown, held_back, rule, record_line}`: each
    lesson has an `action` (apply, state or ask). When the list is empty or a name is
    unknown, the answer also carries `mechanisms_available`, every mechanism name with
    its description. If the lesson store cannot be read,
    `lessons` is empty and `record_line` says why; that never stops a build. Read-only.
    """
    from lessons_sync import deliver

    return deliver(mechanisms)


@mcp.tool()
def get_facts(facts: list[str]) -> dict:
    """Return the named platform facts, with no template. For a run on the no-template build route.

    Plain version: a run with a template receives its platform facts as parts of the
    template. A build with no template has no parts, so it asks for the facts it needs
    by id, when the method (`get_method` with `stage="build"`) says each is needed.
    This tool only reads the named sections of `templates/_materialization.md`; it
    does not choose facts, order them, or remember what was fetched.

    Returns `{platform_facts: [{id, heading, content}], facts_missing, served}`. An id
    that matches no fact is listed under `facts_missing`. Raises ValueError when the
    answer would pass the response limit, naming the ids to ask for in separate calls.
    Read-only.
    """
    found, missing = resolve_facts(facts)
    out = [{k: f[k] for k in ("id", "heading", "content")} for f in found]
    result = {"platform_facts": out, "facts_missing": missing,
              "served": {"part": "platform-facts", "sha": _sha(*[f["content"] for f in out])}}
    if serialized_size(result) > RESPONSE_LIMIT:
        raise ValueError("These facts together are too large for one answer. Ask for them in separate "
                         "calls: " + ", ".join(f["id"] for f in out))
    return result


@mcp.tool()
def set_lessons_store(path: str = "default") -> dict:
    """Record the folder where the developer's lessons database lives.

    Plain version: the lessons database holds the developer's approvals and their own
    lessons, so it needs a folder that stays put. The first lessons answer says when none
    has been chosen; ask the developer, then call this with their answer. An empty path or
    "default" chooses the default folder; otherwise give a full folder path. The folder is
    created if needed and checked for write access; a cloud-synced folder is accepted with a
    warning. The database itself is built on the next lessons call. Returns
    `{store, created, warnings, sync}`; `sync` is the status of that first build. Raises
    ValueError when the folder cannot be used.
    """
    from lessons_sync import ensure_index, set_lessons_store as choose

    result = choose(path)
    result["sync"] = ensure_index()["status"]
    return result


@mcp.tool()
def validate(template: str = "") -> dict:
    """Check whether a template is *built correctly* — structure only.

    Plain version: this is a "is this template put together right?" checker, like
    a spell-check for a blueprint. It confirms the required sections are present,
    the tables named at the top match the ones described below, a form says which
    data it edits, and nothing is mislabeled or missing.

    Two limits, on purpose: it never opens your real database (that's
    `check_compatibility`), and it cannot tell you whether a template is the
    *right* one for your project — a template can be perfectly well-formed and
    still be the wrong fit. Passing means *well-built*, never *suitable for you*;
    that judgment stays yours.

    With a `template` id it checks just that one; with no argument it checks the
    whole library (the CI-gate mode). Returns `{ok, checked, results}` where each
    result is `{template, ok, errors}` and `errors` names the rule that failed.
    Infrastructure files (`type: spec`) are skipped. Raises ValueError if a given
    id matches nothing.
    """
    return validate_library(template)


@mcp.tool()
def check_vba(files: list[str] | None = None, code: str = "",
              data_macro_functions: list[str] | None = None, template_mode: bool = False) -> dict:
    """Check the error handling in VBA you have written, by tracing what it does.

    Give the paths of `.bas` (or other text) files, or the code itself. Every procedure is
    traced with an error at each statement that can raise one, and the result says where an
    error would disappear, change, be answered at the wrong statement, leave a transaction
    open, or loop. Name in `data_macro_functions` every function a Data Macro calls: each must
    refuse the save with a sentence on every fault, and never raise. `template_mode` true
    checks template code, which must carry no error handling of its own; false (the default)
    checks code after the error-handling and logging steps.

    The rules are `standards/error-handling.md` section 7. Run it before handing code over,
    and fix what it finds. Returns `{ok, findings}`; each finding is `CODE: Procedure: message`.
    Code it cannot follow is reported as B0, never passed.
    """
    import vba_behaviour
    from pathlib import Path
    parts = [code] if code else []
    parts += [Path(f).read_text(encoding="utf-8", errors="replace") for f in files or []]
    text = "\n".join(parts)
    findings = vba_behaviour.check_code(text, template_mode=template_mode,
                                        data_macro_functions=data_macro_functions or ())
    return {"ok": not findings, "findings": findings}


@mcp.tool()
def check_compatibility(template: str, db_path: str) -> dict:
    """Check whether a real database already has what a template builds on.

    Plain version: does your actual Access database already contain the tables
    and columns this template expects to find (its `requires_tables` /
    `requires_fields`)? This is the one tool that opens your real database — and
    it only *looks*: it reads the list of table and column names, never your
    data, and never changes anything.

    Two limits, on purpose: "compatible" means the expected pieces are *present*,
    never that this is the *right* template for your project (that judgment stays
    yours). And it is Windows/Access-only — it needs the Microsoft Access ODBC
    driver plus `pyodbc` (the optional `requirements-compat.txt`). When those are
    missing, or the file can't be opened, it returns `available: false` with a
    reason instead of failing — the rest of the server keeps working.

    Looks `template` up by its front-matter id (case-insensitive). A template
    that declares no `requires_*` has no host dependencies, so it is trivially
    compatible. Returns `{available, template, db_path, tables, fields, ok}`
    where `ok` is true only when the check ran and nothing is missing. Raises
    ValueError when no template has the given id.
    """
    from compat import check_db

    tid = template.strip().lower()
    for _, front, _ in iter_templates():
        if str(front.get("template", "")).lower() == tid:
            result = check_db(db_path, front.get("requires_tables"), front.get("requires_fields"))
            result["template"] = front.get("template")
            result["db_path"] = db_path
            if result.get("available"):
                result["ok"] = not (result["tables"]["missing"]
                                    or result["fields"]["missing"]
                                    or result["fields"]["table_absent"])
            else:
                result["ok"] = False
            return result
    raise ValueError(
        f"No template with id '{template}'. "
        "Use list_templates or search_templates to find valid ids."
    )


if __name__ == "__main__":
    mcp.run()  # stdio transport
