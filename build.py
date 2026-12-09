# CC Opus 5.5
"""Website of the GML Research Assistant Program, built from content/, assets/ and file 04.

  python build.py --docx <file 04> [--out <dir>] [--preview]

The same code runs in GitHub's job (job.py) and on the Mac, for the way back. Page texts live in content/;
file 04 is the leads' Word file on OneDrive. The page template, style, form link and filter rules below are
copied verbatim from kit.py, so the pages come out byte for byte as the Mac built them."""
import argparse
import hashlib
import json
import re
import shutil
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).parent
CONTENT, ASSETS = HERE / "content", HERE / "assets"
PANDOC_VERSION = "3.12"
COLUMNS = ["Code", "Project", "Lead", "Research topics", "Example tasks", "Max students"]
PAGES = [  # file, nav label, title, sources in content/ ("04" = the open projects from file 04)
    ("index.html", "home", "Research Assistant Program", ["home.md"]),
    ("students.html", "students", "For students", ["students.md"]),
    ("projects.html", "projects", "Projects", ["projects.md", "04"]),
]
FORM_URL = "https://forms.cloud.microsoft/Pages/ResponsePage.aspx?id=OPSkn-axO0eAP4b4rt8N7Iv9tNpZmQZBrYEmpZaKYqhUN09MRDhHQjdPRVIyTklBU0RHSUVEV1lMSi4u"        # link of the Microsoft Form for students (open to anyone; CVs through the upload link)
SITE_LUA = """
function Div(el) if el.classes:includes("synopsis") then return {} end end
function Span(el) if el.classes:includes("kit") then return {} end end
"""
PAGE = """<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="robots" content="noindex">
<title>{head}</title>
<link rel="icon" type="image/png" href="favicon.png">
<link rel="apple-touch-icon" href="favicon.png">
<link rel="stylesheet" href="style.css">
</head>
<body>
<header class="site"><div class="wrap bar"><a class="brand" href="index.html"><img class="jhu" src="jhu_logo_white.svg" alt="Johns Hopkins University"><span class="lab">Global Macro Lab<br>Research Assistant Program</span></a><nav>{nav}</nav></div></header>
<main class="wrap {cls}">
<p class="eyebrow">{eyebrow}</p>
<h1>{title}</h1>
<div class="body">{body}</div></main>
<footer class="wrap"><p>Global Macro Lab · Johns Hopkins University · Sponsor: Prof. Domenico Giannone{contact}</p></footer>
</body>
</html>
"""
CSS = """:root{--ink:#0F1B2D;--accent:#002D72;--spirit:#68ACE5;--bg:#FFFFFF;--muted:#5A6577;--line:#DCE5F0;--card:#F4F7FB;--box:#EEF4FB;
--sans:"Helvetica Neue",Helvetica,Arial,system-ui,sans-serif}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--ink);font:18px/1.65 "Iowan Old Style","Palatino Linotype",Palatino,Georgia,serif}
a{color:var(--accent);text-decoration-color:var(--spirit);text-decoration-thickness:1.5px;text-underline-offset:3px}
.wrap{max-width:72rem;margin:0 auto;padding:0 2rem}
header.site{background:var(--accent)}
.bar{display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:.5rem 1.5rem;padding-top:1.2rem;padding-bottom:1rem}
.brand,nav a,.eyebrow,.button,th,.label,.when{font-family:var(--sans);text-transform:uppercase;letter-spacing:.1em}
.brand{text-decoration:none;display:flex;align-items:center;gap:1.1rem}
.brand .jhu{height:3.8rem;width:auto;display:block}
.brand .lab{color:#A9CDEF;font-size:.7rem;font-weight:600;line-height:1.5;padding-left:1.1rem;border-left:1px solid rgba(255,255,255,.35)}
nav{display:flex;flex-wrap:wrap;gap:.2rem 1.4rem}
nav a{color:#FFFFFF;text-decoration:none;font-size:.8rem;font-weight:500;padding-bottom:.25rem;border-bottom:2px solid transparent}
nav a:hover,nav a.here{border-bottom-color:var(--spirit)}
main.wrap{padding-top:3rem;padding-bottom:3rem}
.eyebrow{color:var(--accent);font-size:.78rem;font-weight:600;margin:0 0 .5rem}
h1{font-weight:400;font-size:2.5rem;line-height:1.15;margin:0 0 1.6rem;color:var(--accent)}
h2{font-weight:400;font-size:1.5rem;line-height:1.3;margin:2.6rem 0 .7rem;padding-top:1.1rem;border-top:1px solid var(--line);color:var(--accent)}
h3{font-weight:600;font-size:1.05rem;margin:1.8rem 0 .4rem}
p,ul,ol{margin:0 0 1rem}
li{margin:.3rem 0}
strong{font-weight:600}
blockquote{margin:1.4rem 0;padding:.9rem 1.2rem;border-left:3px solid var(--spirit);background:var(--box);font-size:.95rem}
blockquote p:last-child{margin:0}
table{width:100%;border-collapse:collapse;font-size:.9rem;margin:1.2rem 0 1.6rem}
th,td{text-align:left;vertical-align:top;padding:.5rem .6rem;border-bottom:1px solid var(--line)}
th{color:var(--accent);font-size:.72rem;font-weight:600;border-bottom:2px solid var(--accent)}
code{font-family:ui-monospace,Menlo,monospace;font-size:.85em}
.timeline{display:grid;grid-template-columns:1fr 1fr;gap:0 3rem;margin:1rem 0 0;grid-column:1/-1;padding:2rem 2rem 1.6rem;background:var(--card);border-radius:6px}
.home .body{display:grid;grid-template-columns:3fr 2fr;gap:0 3.5rem;align-items:start}
.home .body>p:first-child{font-size:1.15rem;line-height:1.7}
.home .cards{grid-column:2;grid-row:1;align-self:center}
.home .cards ul{margin:0;grid-template-columns:1fr}
.students .body{display:grid;grid-template-columns:1fr 1fr;gap:0 3.5rem}
.students .body>p,.students #how-to-join{grid-column:1/-1}
.projects .body{max-width:none}
.phase .label{display:block;color:var(--accent);font-size:.72rem;font-weight:600;padding-bottom:.6rem;border-bottom:2px solid var(--spirit);margin-bottom:.8rem}
.phase ul{list-style:none;margin:0;padding:0;display:grid;grid-template-columns:repeat(3,1fr);gap:1rem;position:relative}
.phase ul::before{content:"";position:absolute;left:0;right:0;top:1.05rem;border-top:1px solid var(--line)}
.phase li{margin:0;display:flex;flex-direction:column;align-items:center;text-align:center;font-size:.88rem;line-height:1.45;color:var(--muted);position:relative}
.phase .n{display:flex;align-items:center;justify-content:center;width:2.1rem;height:2.1rem;border-radius:50%;background:var(--accent);color:#FFFFFF;font:600 .9rem/1 var(--sans);margin-bottom:.7rem;position:relative}
.phase li strong{display:block;color:var(--ink);font-size:1.02rem;margin-bottom:.15rem}
.phase .when{order:3;margin-top:.55rem;color:var(--accent);font-size:.68rem;font-weight:600}
.cards ul{list-style:none;padding:0;margin:2.2rem 0;display:grid;grid-template-columns:repeat(auto-fit,minmax(17rem,1fr));gap:1rem}
.cards li{margin:0;padding:1rem 1.2rem;background:var(--card);border:1px solid var(--line);border-top:3px solid var(--spirit);border-radius:6px}
.cards a{text-decoration:none}
.cta{margin:1.8rem 0 2.2rem;display:flex;flex-wrap:wrap;align-items:center;gap:1rem}
.button{display:inline-block;background:var(--accent);color:#FFFFFF;text-decoration:none;padding:.65rem 1.4rem;border-radius:4px;font-size:.8rem;font-weight:600}
a.button:hover{background:#00429F}
.button.off{background:var(--line);color:var(--muted)}
.note{color:var(--muted);font-style:italic}
footer.wrap{border-top:1px solid var(--line);color:var(--muted);font-size:.85rem;padding-top:1.2rem;padding-bottom:2.5rem}
footer a{color:var(--muted)}
@media (max-width:48rem){
.home .body,.students .body{grid-template-columns:1fr}
.timeline{grid-template-columns:1fr;gap:1.6rem}
.phase ul{grid-template-columns:1fr;gap:1.1rem}
.phase ul::before{left:1.05rem;right:auto;top:0;bottom:0;border-top:0;border-left:1px solid var(--line)}
.phase li{align-items:flex-start;text-align:left;padding-left:3.2rem;min-height:2.1rem}
.phase .n{position:absolute;left:0;top:0;margin:0}
.phase .when{margin-top:.3rem}}
@media (max-width:40rem){body{font-size:17px}h1{font-size:2rem}main.wrap{padding-top:2rem}}
"""


LABELS = re.compile(r"[\s*]*(?:Project description|What to expect)\b[\s*]*[.:]?[\s*]*", re.I)   # a section's two template labels, however typed
TITLE = re.compile(r"\[\s*title\s*\]", re.I)                                                     # the template's title placeholder


def code(heading):
    """Project code at the start of a section heading: "P2 — Nowcasting" and "P2: Nowcasting" give "P2"."""
    m = re.match(r"P\d+\b", heading.strip())
    return m.group() if m else None


class Refused(Exception):
    """A check that keeps a build off the site: .code names the problem, .detail a row number or a count."""

    def __init__(self, code, detail=""):
        super().__init__(code)
        self.code, self.detail = code, str(detail)


def docx_to_md(path, header=None):
    """File 04 as Markdown: the kit's front part and column layout (content/04_header.md), then its table and sections."""
    from docx import Document
    from docx.text.paragraph import Paragraph
    try:
        d = Document(path)
    except Exception:
        raise Refused("UNREADABLE") from None

    def text(p):
        groups = []                          # consecutive runs with the same bold/italic, merged
        for r in p.iter_inner_content():
            fmt = (bool(getattr(r, "bold", False)), bool(getattr(r, "italic", False)))
            if groups and groups[-1][0] == fmt:
                groups[-1][1] += r.text
            else:
                groups.append([fmt, r.text])
        out = ""
        for (bold, italic), t in groups:
            lead, core, trail = re.match(r"(\s*)(.*?)(\s*)$", t, re.S).groups()
            mark = "**" if bold else "*" if italic else ""
            out += lead + (f"{mark}{core}{mark}" if core else "") + trail
        return out.strip()

    if len(d.tables) != 1:
        raise Refused("TABLES", len(d.tables))
    cells = [[c.text.strip().replace("|", "/").replace("\n", " ") for c in r.cells] for r in d.tables[0].rows]
    lines = (header if header is not None else (CONTENT / "04_header.md").read_text(encoding="utf-8")).splitlines()
    i = next(n for n, l in enumerate(lines) if l.startswith("|"))
    front, head = "\n".join(lines[:i]), lines[i:i + 2]       # front part and column layout stay as in the kit
    if [c.strip() for c in head[0].strip("|").split("|")] != cells[0]:
        raise Refused("COLUMNS")
    secs, cur = [], None
    for el in d.element.body.iterchildren():
        if not el.tag.endswith("}p"):
            continue
        p = Paragraph(el, d)
        if p.style.name.startswith("Heading"):
            cur = [p.text.strip()] if re.match(r"P\d+\b", p.text.strip()) else None
            if cur:
                secs.append(cur)
        elif cur is not None and p.text.strip():
            cur.append(text(p))
    table = "\n".join(head + [re.sub(r"\|  (?=\|)", "| ", "| " + " | ".join(r) + " |") for r in cells[1:]])
    return front.rstrip("\n") + "\n\n" + table + "\n\n" + "\n\n".join(
        "# " + s[0] + "\n\n" + "\n\n".join(s[1:]) for s in secs) + "\n"


def open_projects(md):
    """File 04 as students see it: only projects with a lead, and only the parts of their sections a lead filled in."""
    md = md.split("\n---\n", 1)[1]
    first = re.search(r"^# P\d+\b", md, re.M)                                        # the table comes before the sections
    table = [l for l in md[:first.start() if first else None].splitlines() if l.startswith("|")]
    rows = [r for r in table[2:] if len(c := [x.strip() for x in r.strip("|").split("|")]) > 2 and c[2] and not c[2].startswith("*")]
    names = {c[0]: c[1] for c in ([x.strip() for x in r.strip("|").split("|")] for r in rows)}
    secs = []
    for s in md.split("\n# ")[1:]:
        head, _, body = s.strip().partition("\n")
        raw = [p.strip("\n") for p in body.split("\n\n") if p.strip()]
        paras = [p for i, p in enumerate(raw) if LABELS.sub("", p).strip()            # text of its own, or a label whose
                 or (i + 1 < len(raw) and not LABELS.match(raw[i + 1].lstrip()))]      # text follows; empty labels stay off
        if code(head) in names and any(LABELS.sub("", p).strip() for p in paras):     # sections with no text yet stay off
            secs.append("\n\n".join([TITLE.sub(lambda _: names[code(head)], head), *paras]))
    if not rows:
        return "*New projects are posted here as they open.*\n"
    return "\n".join([table[0].replace("Max students", "Places"), table[1], *rows]) + "\n\n" + "".join(f"# {s}\n\n" for s in secs)


def projects(md):
    """{code: (table row, section)} for the projects students see on the site."""
    rows = [r for r in md.splitlines() if re.match(r"\| *P\d+ *\|", r)]
    secs = {code(s): s for s in md.split("\n# ")[1:]}
    out = {}
    for r in rows:
        c = [x.strip() for x in r.strip("|").split("|")]
        if len(c) > 2 and c[2] and not c[2].startswith("*"):
            out[c[0]] = (r, secs.get(c[0], ""))
    return out


def table_rows(md):
    """Cells of each project row of the converted file 04 (header and dash lines left out)."""
    body = md.split("\n---\n", 1)[1]
    first = re.search(r"^# P\d+\b", body, re.M)
    table = [l for l in body[:first.start() if first else None].splitlines() if l.startswith("|")]
    return [[x.strip() for x in r.strip("|").split("|")] for r in table[2:]]


def check_rows(md):
    """Check 2: each row with a lead has a code P plus a number, used once, and a project name."""
    seen = set()
    for n, c in enumerate(table_rows(md), 1):
        if len(c) > 2 and c[2] and not c[2].startswith("*"):
            if not re.fullmatch(r"P\d+", c[0]) or c[0] in seen or not c[1]:
                raise Refused("ROWS", n)
            seen.add(c[0])


SCHEME = re.compile(r"([A-Za-z][A-Za-z0-9+.-]*):")


def is_attr(x):
    """pandoc's attribute triple [id, [classes], [[key, value], ...]]."""
    return (isinstance(x, list) and len(x) == 3 and isinstance(x[0], str) and isinstance(x[1], list)
            and all(isinstance(k, str) for k in x[1]) and isinstance(x[2], list)
            and all(isinstance(p, list) and len(p) == 2 and all(isinstance(s, str) for s in p) for p in x[2]))


def check_safe(text):
    """Check 5, on pandoc's own reading of what file 04 puts on the page: no raw HTML, no key=value attributes
    (such as onclick or style), and no link or image address with a scheme other than http(s) or mailto."""
    doc = json.loads(subprocess.run(["pandoc", "-f", "markdown", "-t", "json"], input=text, capture_output=True,
                                    encoding="utf-8", check=True).stdout)

    def walk(x):
        if isinstance(x, dict):
            t, c = x.get("t"), x.get("c")
            if t in ("RawInline", "RawBlock"):
                raise Refused("UNSAFE")
            if t in ("Link", "Image"):
                url = c[2][0].lstrip("".join(map(chr, range(33))))          # browsers skip leading spaces and controls
                m = SCHEME.match(url)
                if m and m.group(1).lower() not in {"http", "https", "mailto"}:
                    raise Refused("UNSAFE")
            walk(c)
        elif isinstance(x, list):
            if is_attr(x) and x[2]:
                raise Refused("UNSAFE")
            for y in x:
                walk(y)
    walk(doc["blocks"])


def visible(md):
    """What students see from file 04, as a short hash per project code (from projects(), as the Mac compared)."""
    return {k: hashlib.sha256((r + "\n" + s).encode()).hexdigest()[:16] for k, (r, s) in sorted(projects(md).items())}


CODE_FILES = ["build.py", "job.py", "requirements.txt", ".github/workflows/website.yml"]


def code_fingerprint():
    """Hash of everything besides file 04 that shapes the pages: texts, assets, code, pinned versions."""
    h = hashlib.sha256(PANDOC_VERSION.encode())
    for p in sorted([*CONTENT.glob("*"), *ASSETS.glob("*")]) + [HERE / f for f in CODE_FILES]:
        if p.is_file():
            h.update(p.relative_to(HERE).as_posix().encode() + b"\0" + p.read_bytes() + b"\0")
    return h.hexdigest()[:16]


def build_site(md, out):
    """The three pages, style.css and the assets, written into a fresh folder out/."""
    out = Path(out)
    if out.exists():
        shutil.rmtree(out)
    out.mkdir(parents=True)
    lua = out.parent / f"{out.name}.lua"
    lua.write_text(SITE_LUA, encoding="utf-8")
    (out / "style.css").write_text(CSS, encoding="utf-8")
    shutil.copy(ASSETS / "jhu_logo_white.svg", out)   # official JHU logo, brand.jhu.edu download library
    shutil.copy(ASSETS / "favicon.png", out)          # shield cropped from that logo, on Heritage Blue
    blocks = {
        "<p>{{form}}</p>": f'<p class="cta"><a class="button" href="{FORM_URL}">Interest form</a></p>'
                           if FORM_URL else '<p class="cta"><span class="button off">Interest form: link to come</span></p>',
    }
    try:
        for name, label, title, sources in PAGES:
            body = "".join(subprocess.run(["pandoc", "-f", "markdown", "-t", "html", "--shift-heading-level-by=1",
                                           "--section-divs", f"--lua-filter={lua}"],
                                          input=open_projects(md) if src == "04" else (CONTENT / src).read_text(encoding="utf-8"),
                                          capture_output=True, encoding="utf-8", check=True).stdout for src in sources)
            for k, v in blocks.items():
                body = body.replace(k, v)
            nav = "".join(f'<a href="{n}"{" class=\"here\"" if n == name else ""}>{l}</a>' for n, l, _, _ in PAGES)
            home = name == "index.html"
            (out / name).write_text(PAGE.format(
                head=title if home else f"{title} · GML Research Assistant Program", nav=nav, title=title, body=body,
                eyebrow="global macro lab · johns hopkins university" if home else "research assistant program",
                cls=name.split(".")[0].replace("index", "home"),
                contact="" if home else ' · Contact: <a href="mailto:domenico.giannone@jhu.edu">domenico.giannone@jhu.edu</a>'),
                encoding="utf-8")
    finally:
        lua.unlink(missing_ok=True)
    (out / ".nojekyll").touch()                       # for the way back, when Pages serves docs/ from the branch
    return out


def build(docx, out, header=None):
    """Convert, check and build; returns (md, out). Raises Refused when a check keeps the build off the site."""
    md = docx_to_md(docx, header)
    check_rows(md)
    check_safe(open_projects(md))
    return md, build_site(md, out)


def main(argv=None):
    a = argparse.ArgumentParser(description="Build the program website from file 04 and content/.")
    a.add_argument("--docx", required=True, help="file 04 (Word)")
    a.add_argument("--out", default=str(HERE / "_site"), help="folder for the built pages (replaced)")
    a.add_argument("--preview", action="store_true", help="open the built home page in the browser")
    args = a.parse_args(argv)
    try:
        md, out = build(args.docx, args.out)
    except Refused as e:
        sys.exit(f"not built: check {e.code} {e.detail}".rstrip())
    print("built", out, "- open projects:", ", ".join(projects(md)) or "none")
    if args.preview:
        subprocess.run(["open", str(out / "index.html")])


if __name__ == "__main__":
    main()
