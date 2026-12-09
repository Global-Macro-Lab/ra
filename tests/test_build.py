# CC Opus 5.5
"""build.py on made-up files shaped like file 04 (python -m unittest discover -s tests). Needs pandoc 3.12."""
import re
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent.parent
sys.path[:0] = [str(HERE), str(HERE / "tests")]
import build                                    # noqa: E402
from docx_factory import COLUMNS, make_file04   # noqa: E402

TMP = Path(tempfile.mkdtemp(prefix="ra_build_test_"))


def tearDownModule():
    shutil.rmtree(TMP, ignore_errors=True)
ROWS = [["P1", "Test project Alpha", "Test Lead A", "Made-up topic", "Check the pipeline", "2"],
        ["P2", "Nowcasting", "Test Lead B", "Made-up topic", "Check undo", "1"],
        ["P3", "Test project Gamma", "Test Lead C", "Made-up topic", "Check reports", "1"],
        ["P4", "Test project Delta", "", "Made-up topic", "No lead yet", "1"]]
SECTIONS = [("P1 — Test project Alpha", [("Project description.", "A made-up project."), ("What to expect.", "Made-up tasks.")]),
            ("P2 — [title]", [("Project description.", ""), ("What to expect.", "")])]
P2_TEMPLATE = "# P2 — [title]\n\n**Project description.**\n\n**What to expect.**"


def md_of(rows=ROWS, sections=SECTIONS, **kw):
    path = TMP / f"f{len(list(TMP.iterdir()))}.docx"
    return build.docx_to_md(make_file04(path, rows, sections, **kw))


BASE = md_of()


def sections(out):
    return re.findall(r"^# (.+)$", out, re.M)


def shown(md):
    return build.open_projects(md)


class Reader(unittest.TestCase):
    def test_layout(self):
        self.assertIn(P2_TEMPLATE, BASE)
        self.assertTrue(BASE.startswith((build.CONTENT / "04_header.md").read_text().split("\n|")[0]))
        self.assertIn("| P1 | Test project Alpha | Test Lead A |", BASE)

    def test_columns_changed_refused(self):
        with self.assertRaises(build.Refused) as e:
            md_of(columns=[*COLUMNS[:5], "Places"])
        self.assertEqual(e.exception.code, "COLUMNS")

    def test_two_tables_refused(self):
        with self.assertRaises(build.Refused) as e:
            md_of(tables=2)
        self.assertEqual((e.exception.code, e.exception.detail), ("TABLES", "2"))

    def test_unreadable_refused(self):
        bad = TMP / "bad.docx"
        bad.write_bytes(b"PK\x03\x04 not a Word file")
        with self.assertRaises(build.Refused) as e:
            build.docx_to_md(bad)
        self.assertEqual(e.exception.code, "UNREADABLE")


class Filter(unittest.TestCase):
    """The sixteen edge cases first tested on the Mac (T2a-T2p), on made-up text."""

    def swap(self, new, old=P2_TEMPLATE, base=BASE):
        self.assertIn(old, base)
        return shown(base.replace(old, new))

    def test_a_filled_in(self):
        out = self.swap("# P2 — Nowcasting\n\n**Project description.** Text A.\n\n**What to expect.** Text B.")
        self.assertIn("P2 — Nowcasting", sections(out))
        self.assertTrue("Text A." in out and "Text B." in out)

    def test_b_title_left_text_written(self):
        out = self.swap("# P2 — [title]\n\n**Project description.** Text A.\n\n**What to expect.**")
        self.assertIn("P2 — Nowcasting", sections(out))
        self.assertTrue("[title]" not in out and out.count("What to expect") == 1)

    def test_c_labels_typed_differently_no_text(self):
        out = self.swap("# P2 — Nowcasting\n\n**Project description**.\n\nWhat to expect:")
        self.assertFalse(any(s.startswith("P2") for s in sections(out)))

    def test_d_colon_heading(self):
        new = "# P2: Nowcasting\n\n**Project description.** Text A."
        self.assertIn("P2: Nowcasting", sections(self.swap(new)))
        self.assertIn("Text A.", build.projects(BASE.replace(P2_TEMPLATE, new))["P2"][1])

    def test_e_title_without_text(self):
        self.assertFalse(any(s.startswith("P2") for s in sections(self.swap("# P2 — Nowcasting"))))

    def test_f_file_order_kept(self):
        p1 = BASE.index("# P1 —")
        out = shown(BASE[:p1] + "# P3 — Factors\n\n**Project description.** Text C.\n\n" + BASE[p1:])
        self.assertEqual([s.split()[0] for s in sections(out)][:2], ["P3", "P1"])

    def test_g_lead_removed(self):
        row = next(l for l in BASE.splitlines() if l.startswith("| P2 |"))
        cells = row.split("|")
        cells[3] = " "
        md = BASE.replace(row, "|".join(cells)).replace(P2_TEMPLATE, "# P2 — Nowcasting\n\n**Project description.** Text A.")
        out = shown(md)
        self.assertTrue("| P2 |" not in out and not any(s.startswith("P2") for s in sections(out)))

    def test_h_section_without_row(self):
        self.assertNotIn("Ghost", shown(BASE + "\n# P9 — Ghost\n\n**Project description.** Text G.\n"))

    def test_i_one_label_emptied(self):
        out = shown(BASE.replace("**What to expect.** Made-up tasks.", "**What to expect.**"))
        self.assertIn("P1 — Test project Alpha", sections(out))
        self.assertEqual(out.count("What to expect"), 0)

    def test_j_label_then_text_paragraph(self):
        out = self.swap("# P2 — Nowcasting\n\n**Project description.**\n\nD2 in its own paragraph.\n\n**What to expect.**\n\n- task a\n- task b")
        self.assertTrue(out.count("Project description") == 2 and out.count("What to expect") == 2
                        and "D2 in its own paragraph." in out and "- task b" in out)

    def test_k_empty_first_label(self):
        out = self.swap("# P2 — Nowcasting\n\n**Project description.**\n\n**What to expect.** E2.")
        self.assertTrue("E2." in out and out.count("Project description") == 1)

    def test_l_other_capitals_no_text(self):
        out = self.swap("# P2 — [Title]\n\n**Project Description.**\n\n** what to expect. **")
        self.assertFalse(any(s.startswith("P2") for s in sections(out)))

    def test_l2_spaced_title_placeholder(self):
        out = self.swap("# P2 — [ Title ]\n\n**Project description.** Text A.")
        self.assertTrue("P2 — Nowcasting" in sections(out) and "Title" not in "".join(sections(out)))

    def test_m_p2a_is_not_p2(self):
        self.assertNotIn("Two", self.swap("# P2a — Two\n\n**Project description.** Text A."))

    def test_n_bar_line_inside_section(self):
        out = self.swap("# P2 — Nowcasting\n\n| note: a line starting with a bar\n\n**Project description.** Text A.")
        self.assertTrue("| note: a line starting with a bar" in out and out.count("| P1 |") == 1)

    def test_o_indentation_kept(self):
        desc = "**Project description.** A made-up project."
        self.assertIn("\n    continuation", shown(BASE.replace(desc, desc + "\n\n- item a\n\n    continuation\n\n- item b")))

    def test_p_text_starting_with_label_words(self):
        out = self.swap("# P2 — Nowcasting\n\n**Project description.**\n\nProject descriptions change; we study X.")
        p2 = out.split("# P2")[1]
        self.assertTrue("**Project description.**" in p2 and "Project descriptions change" in p2)

    def test_template_and_empty_labels_never_reach_the_page(self):
        out = shown(BASE)
        self.assertTrue("[title]" not in out and "# P2" not in out)

    def test_no_open_project(self):
        rows = [[*r[:2], "", *r[3:]] for r in ROWS]
        self.assertEqual(shown(md_of(rows=rows)), "*New projects are posted here as they open.*\n")


class Checks(unittest.TestCase):
    def rows_refused(self, rows):
        with self.assertRaises(build.Refused) as e:
            build.check_rows(md_of(rows=rows, sections=[]))
        return e.exception

    def test_rows_fine(self):
        build.check_rows(BASE)

    def test_rows_bad_codes(self):
        for bad in ("p5", "P5.", "", "Q5"):
            rows = [*ROWS, [bad, "New project", "Test Lead E", "x", "y", "1"]]
            self.assertEqual((self.rows_refused(rows).code, self.rows_refused(rows).detail), ("ROWS", "5"), bad)

    def test_rows_duplicate_code_and_missing_name(self):
        self.assertEqual(self.rows_refused([*ROWS, ["P1", "Again", "Test Lead E", "x", "y", "1"]]).detail, "5")
        self.assertEqual(self.rows_refused([*ROWS[:3], ["P4", "", "Test Lead D", "x", "y", "1"]]).detail, "4")

    def test_rows_without_lead_are_ignored(self):
        build.check_rows(md_of(rows=[*ROWS, ["p9", "", "", "x", "y", "1"]], sections=[]))

    ATTACKS = ['[click me]{onclick="alert(1)"}', '![x](https://example.org/x.png){onerror="alert(1)"}',
               '# P1 — Alpha {onclick="alert(1)"}', '::: {onmouseover="alert(1)"}\ntext\n:::',
               '`<scr`{=html}`ipt>alert(1)</scr`{=html}`ipt>`{=html}', '[x](&#106;avascript:alert(1))',
               '[x](javascript&colon;alert(1))', '[d](javascript&#58;alert(document.domain))', '[x](java&#115;cript:alert(1))',
               'Alpha [x]{onmouseover="alert(1)"}', '`<`{=html}`img src=x onerror=alert(1)>`{=html}',
               '[x](https://a){onclick="alert(1)"}', '[x]{style="position:fixed;top:0"}', 'Hi <script>alert(1)</script>',
               'a <b>bold</b> word', 'see <!-- note -->', '[x](data:text/html,hi)', '[x]( JAVASCRIPT:alert(1))',
               '<your advisor>', '| P5 | x [y]{onclick=1} | z |\n|---|---|---|', '[r]: vbscript:x\n\nsee [r]']

    def test_safe_refuses(self):
        for text in self.ATTACKS:
            with self.assertRaises(build.Refused, msg=text):
                build.check_safe(text)

    def test_safe_refuses_through_the_whole_build(self):
        for text in [*self.ATTACKS[:2], *self.ATTACKS[3:7]]:              # each line of an attack as its own paragraph
            paras = [("Project description.", "Text."), *text.split("\n")]
            with self.assertRaises(build.Refused, msg=text):
                build.build(make_file04(TMP / "attack.docx", ROWS, [(SECTIONS[0][0], paras)]), TMP / "s")
        heading = [('P1 — Test project Alpha {onclick="alert(1)"}', [("Project description.", "Text.")])]   # in a Word heading
        with self.assertRaises(build.Refused):
            build.build(make_file04(TMP / "attack.docx", ROWS, heading), TMP / "s")

    def test_safe_allows(self):
        for text in ("<https://example.org>", "<someone@example.org>", "[x](https://example.org)", "[x](mailto:a@b.org)",
                     "p<0.05", "x <5 hours a week", "a < b and c > d", "[x](projects.html)", "an [aside] in brackets",
                     "{Python, R}", "[1](2020)", "<5 hours/week", "[x](students.html#how-to-join)", "**Bold** and *italic*."):
            build.check_safe(text)

    def test_real_sections_pass(self):
        build.check_safe(shown(BASE))


class Fingerprints(unittest.TestCase):
    def test_visible_follows_what_students_see(self):
        v = build.visible(BASE)
        self.assertEqual(list(v), ["P1", "P2", "P3"])
        self.assertNotEqual(v["P1"], build.visible(BASE.replace("Made-up tasks.", "Other tasks."))["P1"])
        unled = BASE.replace("| P4 | Test project Delta |", "| P4 | Renamed, still no lead |")
        self.assertEqual(v, build.visible(unled))

    def test_code_fingerprint_sees_page_texts(self):
        real = build.HERE, build.CONTENT, build.ASSETS
        copy = TMP / "repo"                              # a copy: the repository's own texts are never touched
        for d in ("content", "assets"):
            shutil.copytree(real[0] / d, copy / d, dirs_exist_ok=True)
        build.HERE, build.CONTENT, build.ASSETS = copy, copy / "content", copy / "assets"
        try:
            before = build.code_fingerprint()
            p = build.CONTENT / "home.md"
            p.write_bytes(p.read_bytes() + b"\n")
            self.assertNotEqual(before, build.code_fingerprint())
        finally:
            build.HERE, build.CONTENT, build.ASSETS = real


class Site(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.out = build.build_site(BASE, TMP / "site")

    def test_files(self):
        self.assertEqual(sorted(p.name for p in self.out.iterdir()),
                         [".nojekyll", "favicon.png", "index.html", "jhu_logo_white.svg", "projects.html", "students.html", "style.css"])

    def test_internal_links_resolve(self):
        for page in ("index.html", "students.html", "projects.html"):
            html = (self.out / page).read_text()
            for href in re.findall(r'href="([^"#:]+\.(?:html|css|png))(#[^"]*)?"', html):
                self.assertTrue((self.out / href[0]).exists(), f"{page} -> {href[0]}")
                if href[1]:
                    self.assertIn(f'id="{href[1][1:]}"', (self.out / href[0]).read_text(), f"{page} -> {''.join(href)}")
        self.assertIn('id="how-to-join"', (self.out / "students.html").read_text())

    def test_form_and_upload_links(self):
        self.assertIn(build.FORM_URL, (self.out / "students.html").read_text() + (self.out / "index.html").read_text())
        self.assertIn("IgAy0uqI5FH4TpszmRB98no2AVrgA6oPSTwrEDazEIuKlZo", (self.out / "students.html").read_text())

    def test_projects_page_shows_open_projects_only(self):
        html = (self.out / "projects.html").read_text()
        self.assertTrue(">P1</td>" in html and ">P3</td>" in html and ">P4</td>" not in html and "[title]" not in html)


if __name__ == "__main__":
    unittest.main()
