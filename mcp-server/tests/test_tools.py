"""Tests for the MCP tool surface in server.py (except check_compatibility —
see test_compat.py).

FastMCP wraps each @mcp.tool() function; unwrap() reaches the plain function so
tests exercise exactly what a client call reaches, without a running server.
"""

import re
import sys
import unittest
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import isolate_lessons  # noqa: F401  (keeps these tests off the developer's real lesson store)
import library
import server


def unwrap(tool):
    return tool.fn if hasattr(tool, "fn") else tool


list_templates = unwrap(server.list_templates)
search_templates = unwrap(server.search_templates)
get_template = unwrap(server.get_template)
get_part = unwrap(server.get_part)
get_standards = unwrap(server.get_standards)
get_method = unwrap(server.get_method)
validate = unwrap(server.validate)
serialized_size = library.serialized_size
iter_templates = library.iter_templates

META_KEYS = ("template", "title", "domain", "type", "status")


class TestListTemplates(unittest.TestCase):
    def test_returns_metadata_for_every_domain_template(self):
        result = list_templates()
        self.assertGreaterEqual(len(result), 5)
        for entry in result:
            for key in META_KEYS:
                self.assertIn(key, entry)
        slugs = [e["template"] for e in result]
        self.assertEqual(len(slugs), len(set(slugs)), "duplicate slugs surfaced")


class TestSearchTemplates(unittest.TestCase):
    def test_identity_hit_is_likely_and_sorted_first(self):
        results = search_templates(query="stocktake")
        self.assertTrue(results)
        self.assertEqual(results[0]["relevance"], "Likely")

    def test_no_match_returns_empty_list(self):
        self.assertEqual(search_templates(query="qqqzzz-nothing"), [])

    def test_domain_and_type_filters(self):
        for entry in search_templates(domain="library"):
            self.assertEqual(entry["domain"], "library")
        for entry in search_templates(type="table-schema"):
            self.assertEqual(entry["type"], "table-schema")

    def test_relevance_tiers(self):
        front = {"template": "a-b", "title": "Title", "domain": "dom"}
        body = "## Intent\n\nAbout warehouse counting.\n\n## Entities\n"
        self.assertEqual(server._relevance("dom", front, body)[0], "Likely")
        self.assertEqual(server._relevance("warehouse", front, body)[0], "Possible")
        self.assertEqual(server._relevance("hous", front, body)[0], "Unlikely")
        self.assertIsNone(server._relevance("zebra", front, body))

    def test_words_match_when_the_whole_phrase_does_not(self):
        """A need described in the caller's own words still finds the template."""
        front = {"template": "a-b", "title": "Title", "domain": "dom"}
        body = "## Intent\n\nAbout warehouse counting.\n\n## Entities\n"
        rated = server._relevance("counting warehouse stock", front, body)
        self.assertIsNotNone(rated, "individual words must match when the phrase cannot")
        self.assertEqual(rated[0], "Possible")
        self.assertIn("2 of 3 words", rated[1])

    def test_word_match_anchors_at_the_start_of_a_word(self):
        """"log" must not match "catalog", nor "old" match "scaffold"."""
        front = {"template": "catalog-schema", "title": "Catalog", "domain": "library"}
        body = "## Intent\n\nA scaffold for catalogs.\n\n## Entities\n"
        self.assertIsNone(server._relevance("log old", front, body))

    def test_plural_query_finds_the_singular(self):
        front = {"template": "a-b", "title": "Title", "domain": "dom"}
        body = "## Intent\n\nRecords every change to a row.\n\n## Entities\n"
        rated = server._relevance("changes", front, body)
        self.assertIsNotNone(rated, "'changes' must find 'change'")


def walk(template, route=""):
    """Every answer a run fetches, master first, by following `next`."""
    got = [get_template(template, route=route, have_method=True)]
    while got[-1].get("next"):
        got.append(get_part(template, got[-1]["next"]["part"], route=route))
    return got


class TestLessons(unittest.TestCase):
    def test_every_template_lists_the_lessons_part_right_after_the_gate(self):
        for path, front, body in iter_templates():
            if front.get("template"):
                parts = [p["part"] for p in get_template(front["template"], route="handover")["parts"]]
                self.assertEqual(parts[:3], ["master", "standards-gate", "lessons"], front["template"])

    def test_the_lessons_part_arrives_with_a_rule_and_a_record_line(self):
        got = get_part("stocktake-schema", "lessons")
        self.assertEqual(got["part"], "lessons")
        self.assertTrue(got["lessons"])
        self.assertIn("Read every lesson", got["rule"])
        self.assertTrue(got["record_line"].startswith("Lessons consulted: "))
        self.assertEqual(len(got["served"]["sha"]), 12)
        self.assertTrue(got["next"]["when"].startswith("Fetch "))

    def test_the_lessons_part_asks_the_assistant_to_name_the_mechanisms(self):
        got = get_part("stocktake-schema", "lessons")
        names = {m["name"] for m in got["mechanisms_available"]}
        self.assertIn("data-macro", names)
        self.assertIn("get_lessons", got["mechanisms_rule"])
        always = {"error-handling", "vba-generation", "build-verification"}
        self.assertEqual({l["mechanism"] for l in got["lessons"]} - always, set())

    def test_get_lessons_tool_answers_without_a_template(self):
        got = unwrap(server.get_lessons)(["ace-sql", "not-a-mechanism"])
        self.assertIn("no-count-distinct", {l["id"] for l in got["lessons"]})
        self.assertEqual(got["mechanisms_unknown"], ["not-a-mechanism"])
        self.assertIn("record_line", got)


class TestGetFacts(unittest.TestCase):
    """The no-template route's fact fetch. Its surface is pinned so that growth is a reviewed change."""

    TOOLS = {"list_templates", "search_templates", "get_template", "get_part", "get_method",
             "get_standards", "get_lessons", "get_facts", "set_lessons_store", "validate",
             "check_compatibility", "check_vba"}

    def test_returns_named_facts_and_lists_unknown_ids(self):
        got = unwrap(server.get_facts)(["target-file", "no-such-fact"])
        self.assertEqual([f["id"] for f in got["platform_facts"]], ["target-file"])
        self.assertEqual(got["facts_missing"], ["no-such-fact"])
        self.assertIn("served", got)

    def test_target_file_carries_the_trusted_location_rule(self):
        got = unwrap(server.get_facts)(["target-file"])
        self.assertIn("Trusted Location", got["platform_facts"][0]["content"])

    def test_oversize_request_is_refused_with_the_ids_to_split(self):
        every = list(library.read_platform_facts()[0])
        with self.assertRaises(ValueError) as caught:
            unwrap(server.get_facts)(every)
        self.assertIn("separate calls", str(caught.exception))

    def test_every_fact_the_build_method_names_exists_and_fits_in_one_call(self):
        method = library.read_method()[0]["build-route"]["content"]
        section = method.split("### Building it with no template")[1].split("### Building it part by part")[0]
        facts = library.read_platform_facts()[0]
        for line in section.splitlines():
            if not line.startswith("- before"):
                continue
            ids = re.findall(r"`([a-z0-9-]+)`", line)
            self.assertTrue(ids)
            for fid in ids:
                self.assertIn(fid, facts)
            unwrap(server.get_facts)(ids)

    def test_the_tool_surface_is_exactly_the_known_set(self):
        import asyncio
        listing = getattr(server.mcp, "list_tools", None) or server.mcp.get_tools
        tools = asyncio.run(listing())
        names = set(tools) if isinstance(tools, dict) else {t.name for t in tools}
        self.assertEqual(names, self.TOOLS)

    def test_get_facts_takes_only_facts(self):
        import inspect
        self.assertEqual(list(inspect.signature(unwrap(server.get_facts)).parameters), ["facts"])


class TestGetTemplate(unittest.TestCase):
    def test_master_is_the_first_part_and_names_the_rest(self):
        result = get_template("stocktake-schema")
        self.assertTrue(result["body"].strip())
        self.assertEqual(result["part"], "master")
        self.assertNotIn("standards", result)
        self.assertNotIn("platform_facts", result)
        self.assertEqual(result["parts"][0]["part"], "master")
        self.assertEqual(result["next"]["part"], result["parts"][1]["part"])
        self.assertEqual(result["served"]["template"], "stocktake-schema")
        self.assertEqual(len(result["served"]["sha"]), 12)

    def test_every_next_is_an_order_and_every_step_carries_the_rule(self):
        # Run 3 (2026-10-08): a `when` worded as a schedule was read as information. Each `when`
        # must be an order ("Fetch ...") and each build step must carry the rule on the work.
        for template in ("time-off-ledger-outcome-first", "audit-logging-lite-scaffold"):
            for answer in walk(template, route="build"):
                if answer.get("next"):
                    self.assertTrue(answer["next"]["when"].startswith("Fetch "),
                                    f"{template} {answer['part']}: {answer['next']['when']}")
                if answer["part"].startswith("step-"):
                    self.assertIn("Do this step's work now", answer["rule"])
        for path, front, body in iter_templates():
            if front.get("template"):
                parts = get_template(front["template"], route="handover")["parts"]
                self.assertEqual(parts[1]["part"], "standards-gate", front["template"])
        gate = get_part("time-off-ledger-outcome-first", "standards-gate", route="build")
        self.assertIn("The Standards Gate", gate["gate"])
        step3 = walk("time-off-ledger-outcome-first", route="build")
        when3 = next(a["next"]["when"] for a in step3 if a["part"] == "step-2")
        self.assertIn("every action in step 2 is done", when3)
        self.assertIn("even if you already know how", when3)

    def test_design_shaping_text_arrives_before_approval(self):
        # Trials 2026-11-24: text that changes the design arrived after approval in 8 runs.
        design = walk("error-logging-outcome-first", route="handover")
        names = [s["name"] for a in design for s in a.get("standards", [])]
        self.assertIn("error-handling", names)
        self.assertIn("schema-step-1", [a["part"] for a in design])
        checks = next(a for a in design if a["part"] == "schema-step-1")
        self.assertEqual(checks["schema"], "error-logging-schema")
        startup = walk("app-startup-outcome-first", route="handover")
        self.assertIn("startup-conventions", [s["name"] for a in startup for s in a.get("standards", [])])
        scaffold = [a["part"] for a in walk("stocktake-scan-scaffold", route="handover")]
        self.assertIn("step-1", scaffold)

    def test_gate_part_returns_the_settled_block_or_null(self):
        import tempfile
        block = "## How the standards were settled\n\nSettled 2026-08-03.\n\n| a | b |\n"
        with tempfile.TemporaryDirectory() as tmp:
            std = Path(tmp)
            with patch.object(library, "STANDARDS_DIR", std):
                self.assertIsNone(library.settled_block())
                (std / "README.md").write_text("# Standards\n\ntext\n", encoding="utf-8")
                self.assertIsNone(library.settled_block())
                (std / "README.md").write_text(
                    "# Standards\n\n" + block + "\n## Other\n\nmore\n", encoding="utf-8")
                self.assertEqual(library.settled_block(), block.strip())
                for answer in (get_part("stocktake-scan-outcome-first", "standards-gate"),
                               get_standards()):
                    self.assertEqual(answer["settled"], block.strip())
                    self.assertIn("Do not read", answer["settled_note"])
                (std / "README.md").unlink()
                answer = get_part("stocktake-scan-outcome-first", "standards-gate")
                self.assertIsNone(answer["settled"])

    def test_unknown_id_raises(self):
        with self.assertRaises(ValueError):
            get_template("no-such-template")
        with self.assertRaises(ValueError):
            get_part("stocktake-schema", "no-such-part")

    def test_following_next_delivers_every_standard_and_fact(self):
        for t in list_templates():
            parts = walk(t["template"])
            front = parts[0]["front_matter"]
            stds = [s["name"] for p in parts for s in p.get("standards", [])]
            layer = front["standards_layer"]
            self.assertEqual(sorted(stds), sorted(layer + (["known-errors"] if "error-handling" in layer else [])),
                             t["template"])
            # Several children of one fact arrive as one entry whose id lists them.
            facts = {i for p in parts for f in p.get("platform_facts", []) for i in f["id"].split(", ")}
            self.assertTrue(set(front["platform_facts"]) <= facts, t["template"])
            self.assertEqual([p["part"] for p in parts],
                             [q["part"] for q in parts[0]["parts"]], t["template"])
            self.assertIsNone(parts[-1]["next"])
            for p in parts:
                self.assertNotIn("platform_facts_missing", p, t["template"])
                self.assertNotIn("standards_missing", p, t["template"])

    def test_handover_route_lists_the_design_phase_then_offers_the_code(self):
        parts = walk("error-logging-schema", route="handover")
        ids = [p["part"] for p in parts]
        self.assertNotIn("build-method", ids)
        self.assertNotIn("handover-method", ids)
        self.assertIn("after_design", parts[-1])
        facts = {f["id"] for p in parts for f in p.get("platform_facts", [])}
        self.assertIn("target-file", facts)
        self.assertNotIn("dao-table-build", facts)
        code = get_part("error-logging-schema", "handover-method", route="handover")
        self.assertIsNotNone(code["next"], "choosing Proposed code chains on through the code parts")
        self.assertIn("handover-code", [m["id"] for m in code["method"]])
        chain = []
        answer = code
        while answer.get("next"):
            self.assertEqual(answer["next"]["route"], "handover")
            chain.append(answer["next"]["part"])
            answer = get_part("error-logging-schema", answer["next"]["part"], route="handover")
        self.assertNotIn("build-method", chain)
        self.assertTrue(any(c.startswith(("build-standards", "build-facts", "step-")) for c in chain))

    def test_build_route_never_chains_through_the_handover_method(self):
        ids = [p["part"] for p in walk("error-logging-schema", route="build")]
        self.assertIn("build-method", ids)
        self.assertNotIn("handover-method", ids)

    def test_method_arrives_where_it_is_used(self):
        ids = lambda r: [m["id"] for m in r["method"]]
        design = get_template("time-off-ledger-outcome-first", route="handover")
        self.assertIn("run-ending", ids(design))
        self.assertNotIn("access-gate", ids(design))
        self.assertNotIn("handover-code", ids(design))
        self.assertIn("explore-options", ids(design))
        self.assertIn("handover-code", ids(get_part("time-off-ledger-outcome-first",
                                                    "handover-method", route="handover")))
        lean = get_template("time-off-ledger-outcome-first", route="build", have_method=True)
        self.assertNotIn("run-opening", ids(lean))
        self.assertIn("access-gate", ids(get_part("time-off-ledger-outcome-first", "build-method")))
        wizard = [p for p in walk("error-logging-scaffold")
                  if "wizard" in [m["id"] for m in p.get("method", [])]]
        self.assertEqual(len(wizard), 1, "the wizard method arrives once")
        with self.assertRaises(ValueError):
            get_template("time-off-ledger-outcome-first", route="sideways")

    def test_every_route_gets_build_record_and_between_questions(self):
        for r in ("handover", "build"):
            got = [m["id"] for m in get_method(r)["method"]]
            self.assertIn("build-record", got, r)
            self.assertIn("between-questions", got, r)
            self.assertIn("run-ending", got, r)
            self.assertIn("backup-question", got, r)
        self.assertNotIn("quiet-build", [m["id"] for m in get_method("handover")["method"]])
        with self.assertRaises(ValueError):
            get_method("design")

    def test_get_method_build_stage_for_a_run_with_no_template(self):
        opening = [m["id"] for m in get_method("build")["method"]]
        self.assertIn("run-opening", opening)
        self.assertNotIn("access-gate", opening)
        result = get_method("build", stage="build")
        self.assertIn("access-gate", [m["id"] for m in result["method"]])
        self.assertNotIn("method_missing", result)
        handover = get_method("handover", stage="handover")
        self.assertEqual([m["id"] for m in handover["method"]], ["handover-code"])
        self.assertNotIn("method_missing", handover)
        with self.assertRaises(ValueError):
            get_method(stage="later")

    def test_build_facts_and_steps_name_the_standards_in_force(self):
        parts = walk("stocktake-schema", route="build")
        last = [p for p in parts if p["part"].startswith(("build-facts", "step-"))]
        self.assertTrue(last)
        for p in last:
            names = {s["name"] for s in p["standards_in_force"]}
            layer = parts[0]["front_matter"]["standards_layer"]
            self.assertEqual(names, set(layer) | ({"known-errors"} if "error-handling" in layer else set()))
            for s in p["standards_in_force"]:
                self.assertTrue(s["sections"], s["name"])
            self.assertIn("fetch that part again", p["standards_note"])

    def test_unresolved_standard_reported_not_dropped(self):
        with patch.object(library, "STANDARDS_DIR", library.STANDARDS_DIR / "nowhere"):
            result = get_template("stocktake-schema")
        self.assertEqual(result["standards_missing"],
                         result["front_matter"]["standards_layer"])


class TestSteps(unittest.TestCase):
    PILOTS = ("audit-logging-lite-scaffold", "time-off-ledger-outcome-first",
              "time-off-ledger-scaffold")

    def test_every_part_of_a_divided_template_fits(self):
        for t in self.PILOTS:
            for route in ("handover", "build"):
                for p in walk(t, route=route):
                    self.assertLessEqual(library.serialized_size(p), library.RESPONSE_LIMIT,
                                         f"{t} {p['part']} ({route})")

    def test_steps_arrive_in_order_with_their_facts(self):
        parts = walk("time-off-ledger-scaffold", route="build")
        steps = [p for p in parts if p["part"].startswith("step-")]
        # Step 1 is the design step (00-procedures); the build starts at step 2.
        self.assertEqual([p["step"] for p in steps], [1, 2, 3, 4, 5])
        self.assertIn("dao-table-build", [f["id"] for f in steps[1]["platform_facts"]])
        self.assertTrue(all(p["served"]["part"] == p["part"] for p in parts))
        self.assertNotIn("dao-table-build", parts[0]["front_matter"]["platform_facts"])

    def test_a_design_step_arrives_before_the_design(self):
        design = [p["part"] for p in walk("time-off-ledger-outcome-first", route="handover")]
        self.assertIn("step-1", design)
        self.assertNotIn("step-2", design)
        build = [p["part"] for p in walk("time-off-ledger-outcome-first", route="build")]
        self.assertLess(build.index("step-1"), build.index("build-method"))

    def test_the_wizard_method_comes_with_the_wizard_step(self):
        parts = walk("audit-logging-lite-scaffold")
        holders = [p["part"] for p in parts if "wizard" in [m["id"] for m in p.get("method", [])]]
        self.assertEqual(holders, ["step-2"])  # step-1 is the design step, 00-procedures

    def test_validate_reports_step_problems(self):
        path = next(p for p, f, _ in library.iter_templates()
                    if f["template"] == "time-off-ledger-scaffold")
        front, body = library.split_front_matter(path.read_text(encoding="utf-8"))
        broken = dict(front, steps=list(front["steps"]) + ["99-missing"],
                      platform_facts=list(front["platform_facts"]) + ["dao-table-build"])
        errs = library.validate_steps(path, broken, body, library.read_steps(path, broken))
        self.assertTrue(any(e.startswith("ST1") and "99-missing" in e for e in errs))
        self.assertTrue(any(e.startswith("ST3") for e in errs))
        unlisted = dict(front, steps=list(front["steps"])[:-1])
        errs = library.validate_steps(path, unlisted, body, library.read_steps(path, unlisted))
        self.assertTrue(any("is not listed" in e for e in errs))

    def test_step_files_are_not_templates(self):
        self.assertFalse(any(".steps" in str(p) for p, _, _ in library.iter_templates()))


class TestGetStandards(unittest.TestCase):
    def test_default_returns_the_gate_then_every_standard_in_turn(self):
        result = get_standards()
        names = result["names"]
        self.assertEqual(result["count"], len(names))
        self.assertIn("naming-conventions", names)
        self.assertEqual(names, sorted(names))
        # The gate comes first, and the files follow one per call, so no answer spills.
        self.assertIn("The Standards Gate", result["gate"])
        self.assertEqual(result["next"]["standard"], names[0])
        seen, answer = [], result
        while answer.get("next"):
            answer = get_standards(answer["next"]["standard"])
            seen.append(answer["standards"][0]["name"])
            self.assertTrue(answer["standards"][0]["content"].strip())
            self.assertLess(serialized_size(answer), 45000)
        self.assertEqual(seen, names)
        self.assertLess(serialized_size(result), 45000)
        self.assertNotIn("readme", [n.lower() for n in names])

    def test_single_fetch_is_case_insensitive(self):
        result = get_standards("Naming-Conventions")
        self.assertEqual(result["count"], 1)
        self.assertEqual(result["standards"][0]["name"], "naming-conventions")

    def test_unknown_name_raises_listing_available(self):
        with self.assertRaises(ValueError) as ctx:
            get_standards("no-such-standard")
        self.assertIn("naming-conventions", str(ctx.exception))


class TestValidateTool(unittest.TestCase):
    def test_whole_library_mode(self):
        result = validate()
        self.assertTrue(result["ok"])
        self.assertGreaterEqual(result["checked"], 5)

    def test_unknown_id_raises(self):
        with self.assertRaises(ValueError):
            validate("no-such-template")


if __name__ == "__main__":
    unittest.main()
