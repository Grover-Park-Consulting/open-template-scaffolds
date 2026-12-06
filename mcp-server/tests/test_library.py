"""Tests for library.py — parsing helpers and the validate() rule set.

Run from the repo root:  python -m unittest discover -s mcp-server/tests
Fixture strategy: tests/fixtures/broken holds one deliberately broken template
per validation rule (the B3-13 proof pattern, made permanent); the live corpus
under templates/ must always pass in full.
"""

import sys
import unittest
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import library
from library import (iter_standards, iter_templates, read_standard,
                     split_front_matter, validate_library, validate_template)

FIXTURES = Path(__file__).resolve().parent / "fixtures"
BROKEN = FIXTURES / "broken"
DUPES = FIXTURES / "duplicate_slugs"

# filename stem -> the rule prefix its validation errors must include
EXPECTED_RULE = {
    "fm1_missing_title": "FM1",
    "fm2_bad_slug": "FM2",
    "fm3_extends_no_requires": "FM3",
    "fm5_bad_requires_field": "FM5",
    "fm6_bad_house_assumption": "FM6",
    "fm7_unknown_fact": "FM7",
    "fm_unknown_standard": "FM4",
    "core_missing_intent": "CORE",
    "ts1_undeclared_table": "TS1",
    "ts2_unknown_type": "TS2",
    "ts3_unknown_fk": "TS3",
    "ts5_audit_column": "TS5",
    "ts6_unqualified_field": "TS6",
    "vs4_missing_error_handling": "VS4",
    "fs1_missing_record_source": "FS1",
}


class TestSplitFrontMatter(unittest.TestCase):
    def test_splits_front_matter_and_body(self):
        front, body = split_front_matter("---\ntemplate: x\n---\n\n# Body\n")
        self.assertEqual(front, {"template": "x"})
        self.assertTrue(body.startswith("# Body"))

    def test_no_front_matter_returns_empty_dict(self):
        front, body = split_front_matter("# Just a body\n")
        self.assertEqual(front, {})
        self.assertEqual(body, "# Just a body\n")


class TestIterTemplates(unittest.TestCase):
    def test_skips_infrastructure_and_readme(self):
        with patch.object(library, "TEMPLATES_DIR", DUPES):
            names = [p.name for p, _, _ in iter_templates()]
        self.assertEqual(sorted(names), ["dup.md", "team-dup.md"])
        self.assertNotIn("_infra-file.md", names)
        self.assertNotIn("README.md", names)


class TestStandardsHelpers(unittest.TestCase):
    def test_read_standard_found_and_missing(self):
        self.assertIsNotNone(read_standard("naming-conventions"))
        self.assertIsNone(read_standard("no-such-standard"))

    def test_iter_standards_sorted_no_readme_nonempty(self):
        entries = list(iter_standards())
        names = [n for n, _ in entries]
        self.assertIn("naming-conventions", names)
        self.assertEqual(names, sorted(names))
        self.assertNotIn("readme", [n.lower() for n in names])
        for name, content in entries:
            self.assertTrue(content.strip(), f"standard '{name}' is empty")


class TestValidateTemplateRules(unittest.TestCase):
    def test_each_broken_fixture_fails_on_its_rule(self):
        for path in sorted(BROKEN.glob("*.md")):
            with self.subTest(fixture=path.stem):
                expected = EXPECTED_RULE[path.stem]
                front, body = split_front_matter(path.read_text(encoding="utf-8"))
                errors = validate_template(front, body, path.stem)
                self.assertTrue(errors, "expected at least one error")
                self.assertTrue(
                    any(e.startswith(expected) for e in errors),
                    f"expected an error starting with '{expected}', got: {errors}",
                )

    def test_every_fixture_has_an_expectation(self):
        stems = {p.stem for p in BROKEN.glob("*.md")}
        self.assertEqual(stems, set(EXPECTED_RULE), "fixture/expectation drift")


class TestDataMacroAnsiWrite(unittest.TestCase):
    ANSI = ('```vba\nOpen sPath For Output As #1\nPrint #1, "<DataMacros xmlns=""x""></DataMacros>"\n'
            'Close #1\n```\n')
    UTF16 = ('```vba\nSet t = fso.CreateTextFile(sPath, True, True)\n'
             't.Write "<DataMacros xmlns=""x""></DataMacros>"\n```\n')
    LOG = '```vba\nOpen sPath For Append As #1\nPrint #1, sEntry\n```\n'

    def test_ansi_datamacro_write_fails(self):
        self.assertTrue(any(e.startswith("DM1") for e in library.datamacro_ansi_errors(self.ANSI)))

    def test_utf16_write_and_plain_text_log_pass(self):
        self.assertEqual(library.datamacro_ansi_errors(self.UTF16 + self.LOG), [])


class TestDesignDeclarations(unittest.TestCase):
    """VS6: a scaffold's design step declares each procedure as its skeleton does."""
    FRONT = {"type": "vba-scaffold", "new_procedures": ["DoIt", "Other"]}
    CODE = ("```vba\nPublic Function DoIt(ByVal lID As Long, _\n"
            "                     ByVal s As String) As Long\nEnd Function\n```\n")

    def steps(self, design):
        return [{"front": {"route": "both"}, "body": design}, {"front": {}, "body": self.CODE}]

    def test_matching_declaration_passes_and_missing_one_fails(self):
        design = "```vba\nPublic Function DoIt(ByVal lID As Long, ByVal s As String) As Long\n```\n"
        errors = library._design_declaration_errors(self.FRONT, self.steps(design))
        self.assertEqual(errors, ["VS6: procedure 'Other' has no declaration in a 'route: both' step"])

    def test_drifted_declaration_fails(self):
        design = "```vba\nPublic Function DoIt(ByVal lID As Long) As Long\n```\n"
        errors = library._design_declaration_errors(self.FRONT, self.steps(design))
        self.assertTrue(any("declared differently" in e for e in errors))


class TestErrorHandlingChecks(unittest.TestCase):
    """EH: template code is checked by behaviour; a template about error handling is exempt."""
    CODE = ("```vba\nPrivate Function Probe() As Boolean\n    On Error GoTo errHandler\n"
            "    DoIt\nCleanup:\n    Exit Function\nerrHandler:\n    Resume Cleanup\nEnd Function\n```\n")

    def test_template_code_with_a_handler_fails(self):
        errors = library._error_handling_errors({}, self.CODE)
        self.assertTrue(any(e.startswith("EH L2") for e in errors))

    def test_error_handling_template_is_exempt(self):
        self.assertEqual(library._error_handling_errors({"error_handling_template": True}, self.CODE), [])


class TestFormChecks(unittest.TestCase):
    """FS6: a form-spec's checklist is a design step."""
    FRONT = {"type": "form-spec"}
    BODY = "## Validating the build\n\n| # | Check |\n"

    def test_checks_in_design_step_pass(self):
        steps = [{"front": {"route": "both"}, "body": self.BODY}, {"front": {}, "body": "x"}]
        self.assertEqual(library._form_checks_errors(self.FRONT, steps), [])

    def test_checks_missing_or_in_build_step_fail(self):
        for steps in ([{"front": {}, "body": "x"}], [{"front": {}, "body": self.BODY}]):
            self.assertEqual(library._form_checks_errors(self.FRONT, steps),
                             ["FS6: no 'route: both' step holds '## Validating the build'"])


class TestValidateLibrary(unittest.TestCase):
    def test_live_corpus_all_pass(self):
        result = validate_library()
        self.assertTrue(result["ok"], f"live corpus failed: {result['results']}")
        self.assertGreaterEqual(result["checked"], 5)
        for r in result["results"]:
            self.assertTrue(r["ok"], f"{r['template']}: {r['errors']}")

    def test_single_template_by_id(self):
        result = validate_library("stocktake-schema")
        self.assertEqual(result["checked"], 1)
        self.assertTrue(result["ok"])

    def test_unknown_id_raises(self):
        with self.assertRaises(ValueError):
            validate_library("no-such-template")

    def test_duplicate_slugs_flagged_on_both(self):
        with patch.object(library, "TEMPLATES_DIR", DUPES):
            result = validate_library()
        self.assertFalse(result["ok"])
        self.assertEqual(result["checked"], 2)
        for r in result["results"]:
            self.assertTrue(
                any("not unique" in e for e in r["errors"]),
                f"{r['template']}: {r['errors']}",
            )


class TestPlatformFacts(unittest.TestCase):
    def test_sections_found_and_bounded(self):
        facts, dupes = library.read_platform_facts()
        self.assertEqual(dupes, [])
        self.assertIn("recordset-append-crash", facts)
        crash = facts["recordset-append-crash"]["content"]
        self.assertTrue(crash.startswith("### A recordset write"))
        self.assertNotIn("### VBA code import", crash)
        # A section containing code fences still ends at the next heading, not inside a fence.
        dao = facts["dao-table-build"]["content"]
        self.assertIn("```", dao)
        self.assertNotIn("### Audit-field stamping", dao)

    def test_duplicate_id_flagged(self, tmp=None):
        import tempfile
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "_materialization.md"
            p.write_text("# M\n\n### One\n<!-- fact: x -->\na\n\n### Two\n<!-- fact: x -->\nb\n", encoding="utf-8")
            with patch.object(library, "MATERIALIZATION", p):
                facts, dupes = library.read_platform_facts()
                errs = validate_template({"platform_facts": ["x"]}, "", "x")
        self.assertEqual(facts["x"]["content"], "### One\n<!-- fact: x -->\na")
        self.assertEqual(dupes, ["x"])
        self.assertTrue(any(e.startswith("FM8") for e in errs), errs)

    def test_every_mapped_method_has_a_section(self):
        methods, dupes = library.read_method()
        self.assertEqual(dupes, [])
        every = set(library.method_for({"type": "outcome-first", "related": ["x"]}, "## Wizard\n", ""))
        every |= set(library.method_for({"type": "vba-scaffold"}, "", ""))
        self.assertEqual(sorted(every - set(methods)), [])

    def test_fm9_requires_platform_facts(self):
        front = {"type": "table-schema"}
        self.assertTrue(any(e.startswith("FM9") for e in validate_template(front, "", "x")))
        with patch.object(library, "REQUIRE_PLATFORM_FACTS", False):
            self.assertFalse(any(e.startswith("FM9") for e in validate_template(front, "", "x")))


class TestRelatedKey(unittest.TestCase):
    """Schema section 2 rule 7: every `related` entry is `Target — rationale`, and its Target
    resolves to another template's slug or to a file under standards/."""

    def fm10(self, *entries):
        return [e for e in validate_template({"related": list(entries)}, "", "x") if e.startswith("FM10")]

    def test_template_slug_and_standards_file_pass(self):
        self.assertEqual(self.fm10("app-startup-scaffold — worth building next.",
                                   "standards/error-handling.md — worth a second look."), [])

    def test_missing_rationale_fails(self):
        self.assertTrue(self.fm10("app-startup-scaffold"))
        self.assertTrue(self.fm10("app-startup-scaffold — "))

    def test_unknown_slug_fails(self):
        errs = self.fm10("no-such-template — would be nice.")
        self.assertTrue(errs)
        self.assertIn("no-such-template", errs[0])

    def test_missing_standards_file_fails(self):
        errs = self.fm10("standards/no-such-file.md — would be nice.")
        self.assertTrue(errs)
        self.assertIn("standards/no-such-file.md", errs[0])

    def test_one_error_per_bad_entry(self):
        self.assertEqual(len(self.fm10("app-startup-scaffold — fine.", "nope — bad.", "x")), 2)

    def test_live_corpus_has_no_fm10(self):
        for path, front, body in iter_templates():
            with self.subTest(template=path.stem):
                errs = validate_template(front, body, path.stem)
                self.assertEqual([e for e in errs if e.startswith("FM10")], [])


class TestDocumentedKeys(unittest.TestCase):
    """Every front-matter key a template uses is documented in a key table of _template-schema.md."""

    def fm11(self, front):
        return [e for e in validate_template(front, "", "x") if e.startswith("FM11")]

    def test_documented_keys_read_from_the_schema(self):
        keys = library.documented_keys()
        for k in ("template", "related", "implements", "target_module", "record_source"):
            self.assertIn(k, keys)

    def test_undocumented_key_fails(self):
        errs = self.fm11({"template": "x", "made_up_key": 1})
        self.assertEqual(len(errs), 1)
        self.assertIn("made_up_key", errs[0])

    def test_documented_keys_pass(self):
        self.assertEqual(self.fm11({"template": "x", "implements": "y", "related": []}), [])

    def test_live_corpus_uses_only_documented_keys(self):
        for path, front, body in iter_templates():
            with self.subTest(template=path.stem):
                self.assertEqual(self.fm11(front), [])


class TestFrontMatterRulesMapToCodes(unittest.TestCase):
    """The numbered front-matter rules in _template-schema.md section 2 and the codes validate emits
    describe the same checks: a documented rule with no code, or a code with no documented rule,
    fails here instead of waiting to be noticed."""

    START = "**Rules the `validate` tool enforces on front-matter:**"
    END = "**Scope of `validate`"

    def rules(self):
        text = (library.TEMPLATES_DIR / "_template-schema.md").read_text(encoding="utf-8")
        block = text[text.index(self.START):text.index(self.END)]
        import re
        items = re.split(r"\n(?=\d+\. )", block)[1:]
        return [(item.split(".", 1)[0], set(re.findall(r"`([A-Z]{2,4}\d+)`", item))) for item in items]

    def emitted(self):
        import re
        src = Path(library.__file__).read_text(encoding="utf-8")
        return set(re.findall(r"\"((?:FM|FP)\d+): ", src)), set(re.findall(r"\"([A-Z]{2,4}\d+): ", src))

    def test_every_rule_names_a_code(self):
        for number, codes in self.rules():
            with self.subTest(rule=number):
                self.assertTrue(codes, f"rule {number} names no validate code")

    def test_every_named_code_exists(self):
        _, every = self.emitted()
        for number, codes in self.rules():
            with self.subTest(rule=number):
                self.assertEqual(codes - every, set())

    def test_every_front_matter_code_is_documented(self):
        fm, _ = self.emitted()
        named = set().union(*(c for _, c in self.rules()))
        self.assertEqual(fm - named, set())

    def test_no_bare_fm_code(self):
        src = Path(library.__file__).read_text(encoding="utf-8")
        self.assertEqual(src.count('"FM: '), 0, "bare 'FM:' codes in library.py")


class TestAllRuleListsMapToCodes(unittest.TestCase):
    """Every rule list in _template-schema.md names the codes validate reports, and every code
    library.py reports is named in one of them. The EH family (error-handling.md section 7) is
    mapped separately: its codes are built at run time."""

    FAMILIES = ("FM", "FP", "TS", "VS", "FS", "OF", "ST", "SZ", "CORE", "MT", "DM", "EH")
    # (start marker, end marker, numbered?) for each list
    LISTS = [
        ("**Rules the `validate` tool enforces on front-matter:**", "**Scope of `validate`", True),
        ("## 3. Body sections", "\n## 4.", False),
        ("### 4.1 `validate` rules for `table-schema`", "### 4.2", True),
        ("### 8.5 `validate` rules for `vba-scaffold`", "### 8.6", True),
        ("### 9.5 `validate` rules for `form-spec`", "### 9.6", True),
        ("### 12.3 `validate` rules for `outcome-first`", "### 12.4", False),
        ("**Rules `validate` enforces:** every listed step", "\n\n", False),
    ]

    def schema(self):
        return (library.TEMPLATES_DIR / "_template-schema.md").read_text(encoding="utf-8")

    def block(self, text, start, end):
        i = text.index(start)
        j = text.find(end, i + len(start))
        return text[i:j if j >= 0 else len(text)]

    def codes_in(self, text):
        import re
        fam = "|".join(self.FAMILIES)
        found = set(re.findall(rf"`((?:{fam})\d*)`", text))
        found |= set(re.findall(rf"\b((?:{fam})\d+)\b", text))
        return found

    def emitted(self):
        import re
        src = Path(library.__file__).read_text(encoding="utf-8")
        fam = "|".join(self.FAMILIES)
        return set(re.findall(rf"\"((?:{fam})\d*)[: ]", src))

    def test_every_numbered_rule_names_a_code(self):
        import re
        text = self.schema()
        for start, end, numbered in self.LISTS:
            if not numbered:
                continue
            for item in re.split(r"\n(?=\d+\. )", self.block(text, start, end))[1:]:
                with self.subTest(list=start[:40], rule=item.split(".", 1)[0]):
                    self.assertTrue(self.codes_in(item), "names no validate code")

    def test_every_documented_code_is_reported(self):
        text = self.schema()
        documented = set().union(*(self.codes_in(self.block(text, s, e)) for s, e, _ in self.LISTS))
        self.assertEqual(documented - self.emitted(), set(), "documented, but validate never reports it")

    def test_every_reported_code_is_documented(self):
        text = self.schema()
        documented = set().union(*(self.codes_in(self.block(text, s, e)) for s, e, _ in self.LISTS))
        self.assertEqual(self.emitted() - documented, set(), "reported, but no rule list names it")


class TestStatusFingerprint(unittest.TestCase):
    MASTER = ("---\ntemplate: t\nstatus: stable\n{fp}steps: [a]\n---\n\n# T\n\nBody.\n\n"
              "**Status last determined:** 2026-10-30.\n")

    def make(self, d, master=None, step="Step text.\n"):
        p = Path(d) / "t.md"
        p.write_text(master or self.MASTER.format(fp=""), encoding="utf-8", newline="")
        (Path(d) / "t.steps").mkdir(exist_ok=True)
        (Path(d) / "t.steps" / "a.md").write_text("---\nstep: a\n---\n" + step, encoding="utf-8")
        front, _ = split_front_matter(p.read_text(encoding="utf-8"))
        return p, front, library.read_steps(p, front)

    def test_status_lines_do_not_change_it_but_text_does(self):
        import tempfile
        with tempfile.TemporaryDirectory() as d:
            p, front, steps = self.make(d)
            base = library.template_fingerprint(p, steps)
            p.write_text(self.MASTER.format(fp="status_fingerprint: abc\n")
                         .replace("stable", "review").replace("2026-10-30", "2027-01-01"), encoding="utf-8")
            self.assertEqual(library.template_fingerprint(p, steps), base)
            p.write_text(self.MASTER.format(fp="").replace("Body.", "Body!"), encoding="utf-8")
            self.assertNotEqual(library.template_fingerprint(p, steps), base)

    def test_line_endings_do_not_change_it(self):
        import tempfile
        with tempfile.TemporaryDirectory() as d:
            p, front, steps = self.make(d)
            base = library.template_fingerprint(p, steps)
            p.write_bytes(self.MASTER.format(fp="").replace("\n", "\r\n").encode("utf-8"))
            self.assertEqual(library.template_fingerprint(p, steps), base)

    def test_a_step_file_is_part_of_the_template(self):
        import tempfile
        with tempfile.TemporaryDirectory() as d:
            p, front, steps = self.make(d)
            base = library.template_fingerprint(p, steps)
            _, _, changed = self.make(d, step="Step text, edited.\n")
            self.assertNotEqual(library.template_fingerprint(p, changed), base)

    def test_fp1_when_missing_or_stale_and_clean_when_current(self):
        import tempfile
        with tempfile.TemporaryDirectory() as d:
            p, front, steps = self.make(d)
            now = library.template_fingerprint(p, steps)
            missing = library.fingerprint_errors("t", p, front, steps)
            self.assertTrue(missing and missing[0].startswith("FP1") and "no status_fingerprint" in missing[0])
            stale = library.fingerprint_errors("t", p, {"status_fingerprint": "000000000000"}, steps)
            self.assertTrue(stale and stale[0].startswith("FP1")
                            and "template_status.py t typo|fix|change" in stale[0])
            self.assertEqual(library.fingerprint_errors("t", p, {"status_fingerprint": now}, steps), [])


if __name__ == "__main__":
    unittest.main()
