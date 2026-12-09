# CC Opus 5.5
"""Made-up Word files shaped like file 04 (title, a table, one Heading 1 section per project).

Used by the tests and by the rehearsal; no text of the real file 04 ever goes into this repository."""
import sys

from docx import Document

COLUMNS = ["Code", "Project", "Lead", "Research topics", "Example tasks", "Max students"]

BASELINE_ROWS = [
    ["P1", "Test project Alpha", "Test Lead A", "Made-up topic", "Check the pipeline", "2"],
    ["P2", "Test project Beta", "Test Lead B", "Made-up topic", "Check undo", "1"],
    ["P3", "Test project Gamma", "", "Made-up topic", "No lead yet", "1"],
]
BASELINE_SECTIONS = [
    ("P1 — Test project Alpha", [("Project description.", "A made-up project used to test the website job."),
                                  ("What to expect.", "Nothing at all; this file exists for testing.")]),
    ("P2 — [title]", [("Project description.", ""), ("What to expect.", "")]),
]


def make_file04(path, rows=BASELINE_ROWS, sections=BASELINE_SECTIONS, columns=COLUMNS, tables=1):
    """rows: lists of cell texts; sections: (heading, [text, or (bold label, text)])."""
    d = Document()
    d.add_paragraph("Projects", style="Title")
    d.add_paragraph("Made-up file for tests", style="Subtitle")
    d.add_paragraph("Each lead adds a project here.")
    for _ in range(tables):
        t = d.add_table(rows=1 + len(rows), cols=len(columns))
        for j, c in enumerate(columns):
            t.rows[0].cells[j].text = c
        for i, r in enumerate(rows, 1):
            for j, c in enumerate(r):
                t.rows[i].cells[j].text = c
    for head, paras in sections:
        d.add_paragraph(head, style="Heading 1")
        for p in paras:
            para = d.add_paragraph()
            if isinstance(p, tuple):
                label, text = p
                para.add_run(label).bold = True
                if text:
                    para.add_run(" " + text)
            else:
                para.add_run(p)
    d.save(path)
    return path


if __name__ == "__main__":          # python tests/docx_factory.py <out.docx>: the rehearsal's starting file
    make_file04(sys.argv[1])
    print("wrote", sys.argv[1])
