# CC Opus 5.5
"""Probe: does this computer's pandoc write the same bytes as the Mac's, on content today's file 04 lacks?

The expected fingerprints in pandoc_bytes.json were recorded on the Mac (Homebrew pandoc 3.12) with
`python tests/test_pandoc_bytes.py --record`. On GitHub's computers (the official pandoc 3.12) a mismatch
means the two builds differ on such content: publish all pages once at the switch, then record again."""
import hashlib
import json
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path[:0] = [str(HERE.parent), str(HERE)]
import build                                    # noqa: E402
from docx_factory import make_file04            # noqa: E402

EXPECTED = HERE / "pandoc_bytes.json"
ROWS = [["P1", "Prices & expectations — a made-up project", "Test Lead A", "Python, R, Stata", "Clean data; run “regressions”", "2"],
        ["P2", "Café Zürich nowcasting", "Test Lead B", "Machine learning", "Scrape ‘news’ – daily", "1"]]
SECTIONS = [
    ("P1 — Prices & expectations — a made-up project", [
        ("Project description.", "A made-up text with *italic*, **bold**, a link to [the paper](https://example.org/paper) "
                                 "and “curly” quotes, an em dash — and an en dash –, p<0.05, 3.5% and R&D. It goes on long "
                                 "enough that pandoc wraps it across several lines of the page, as a lead's text often does."),
        "- first task in a list", "- second task, with `code`", ("What to expect.", "Weekly meetings; 5–10 hours a week.")]),
    ("P2 — Café Zürich nowcasting", [
        ("Project description.", "Numbered steps follow."), "1. read the papers", "2. build the data set",
        ("What to expect.", "An e-mail to <someone@example.org> starts it.")]),
]


def fingerprints():
    t = Path(tempfile.mkdtemp(prefix="ra_probe_"))
    try:
        _, out = build.build(make_file04(t / "rich.docx", ROWS, SECTIONS), t / "site")
        return {n: hashlib.sha256((out / n).read_bytes()).hexdigest() for n in ("index.html", "students.html", "projects.html")}
    finally:
        shutil.rmtree(t, ignore_errors=True)


class PandocBytes(unittest.TestCase):
    def test_same_bytes_as_the_mac(self):
        expected = json.loads(EXPECTED.read_text())
        self.assertEqual(fingerprints(), expected["pages"],
                         f"this pandoc writes these pages differently from the Mac's ({expected['pandoc']}): "
                         "publish all pages once at the switch, then record again")


if __name__ == "__main__":
    if "--record" in sys.argv:
        import subprocess
        version = subprocess.run(["pandoc", "--version"], capture_output=True, text=True).stdout.splitlines()[0]
        EXPECTED.write_text(json.dumps({"pandoc": version + " (Mac, Homebrew)", "pages": fingerprints()}, indent=1) + "\n")
        print("recorded", EXPECTED)
    else:
        unittest.main()
