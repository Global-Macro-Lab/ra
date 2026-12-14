# CC Opus 5.5
"""Steps of the website job (.github/workflows/website.yml); the tests call the same functions.

  python job.py download   build job: fetch file 04 through the secret link and decide whether to build
  python job.py build      build job: build and check; writes out/site/ and out/result.json
  python job.py record     record job: commit what went live, then the alerts and the publish note

The link is never printed. Every text the job posts comes from ALERTS, NOTES or COMMITS below, filled in
with project codes, counts and fingerprints, and passes safe() first."""
import base64
import datetime as dt
import hashlib
import http.cookiejar
import io
import json
import os
import re
import shutil
import subprocess
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from pathlib import Path

import build

HERE = Path(__file__).parent
STATE, DOCS = HERE / "state.json", HERE / "docs"
TMP = Path(os.environ.get("RUNNER_TEMP") or "/tmp") / "website"
DOCX, OUT = TMP / "f04.docx", TMP / "out"
MAX_BYTES = 50 * 2**20
WAITS = (0, 60, 180)                     # seconds before each of the three download tries
TRANSIENT = {"DOWNLOAD", "DEPLOY"}       # alert only when two runs in a row fail
QUIET = {"NOTHING_TO_UNDO"}              # told in the run summary, no issue
OWN_CHECK = {"CLOCK"}                    # closed only by their own check, never by a run that merely worked
CLOCK_HOURS = 24                         # the outside clock starts a run every hour; a day without one means it stopped

ALERTS = {   # problem code: (issue title, issue text with the action it asks for)
    "DOWNLOAD": ("File 04 could not be downloaded",
                 "Two runs in a row could not download file 04 through its view link, so edits cannot reach the website. "
                 "Check the link in OneDrive: 04 Projects.docx › Share › Manage access › Links. If it is gone, make a new "
                 "view link and load it again (steps in the program tracker)."),
    "UNREADABLE": ("Projects page not updated: file 04 could not be opened",
                   "The downloaded file 04 is not a readable Word file. Open it in OneDrive and save it again; the next run retries."),
    "TABLES": ("Projects page not updated: file 04 must hold exactly one table",
               "File 04 now holds {detail} tables. Put the projects back into one table; the next run publishes it."),
    "COLUMNS": ("Projects page not updated: the table's columns changed in file 04",
                "The columns must be exactly: Code, Project, Lead, Research topics, Example tasks, Max students. "
                "Put them back, or ask Francesco to update the reader."),
    "ROWS": ("Projects page not updated: a project row needs a valid code",
             "Project row {detail} of the table (counting from the first row below the column headings) has a lead but no "
             "valid code (P plus a number, used once) or no project name. Give it a code such as P5 and a name, or clear its lead."),
    "WIPE": ("Projects page not updated: the edit would remove {detail} open projects",
             "This edit of file 04 would remove {detail} open projects at once, or all of them, so it was held back (build {fp}). "
             "If that is intended, approve it: Actions › Website › Run workflow › publish. Closing the last open "
             "project also triggers this check."),
    "UNSAFE": ("Projects page not updated: file 04 holds HTML or a link that is not allowed",
               "Text in file 04 contains raw HTML, an attribute in curly braces such as {{onclick=…}}, or a link whose address "
               "starts with something other than http, https or mailto (for example [text](word: rest)). Remove or rephrase "
               "it; the next run publishes the rest."),
    "OTHER_PAGE": ("Website not rebuilt: another page changed without a text change",
                   "An edit of file 04 may change the projects page only, but this build also changed: {detail}. Francesco checks the run."),
    "DEPLOY": ("Website not published: the deployment failed",
               "Two runs in a row built the pages but could not deploy them. The next run retries; if this lasts, check GitHub's status page."),
    "TRIAL": ("Trial: the cloud build differs from the live site",
              "For two runs in a row the cloud build differs from the live pages ({detail}). Francesco checks the run."),
    "CLOCK": ("The hourly clock has not started the website job for a day",
              "No run started by the clock (the Google Apps Script \"GML RA website clock\") "
              "in the last 24 hours, so edits of file 04 reach the website only through GitHub's own schedule, three times "
              "a day at best. Open the clock at script.google.com and run install() again, or ask a Claude session to check "
              "the RA website clock. This alert closes by itself at the first run the clock starts."),
    "RECORD": ("Website: a coordinator's action may not have been recorded",
               "A run started by a button deployed the pages but could not record them in the repository, so its undo, "
               "resume or publish may not hold. Press the same button again: Actions › Website › Run workflow."),
}
NOTES = {
    "publish": "Projects page updated: {what}. Undo: Actions › Website › Run workflow › undo. Run: {run}",
    "texts": "Pages updated after a change of page texts or code. Run: {run}",
    "approved": "Held-back edit approved and published: {what}. Undo: Actions › Website › Run workflow › undo. Run: {run}",
    "undo": "Undo: the projects page is back to its version before commit {commit}. Edits of file 04 wait until it changes "
            "what students see, or until Run workflow › resume. Run: {run}",
    "resume": "Hold lifted: edits of file 04 go live again. Run: {run}",
}
COMMITS = {"publish": "Projects page updated: {what}", "texts": "Pages updated: page texts or code",
           "approved": "Projects page updated: {what} (approved)", "undo": "Undo: projects page as before {commit}",
           "state": "State: {why}"}
LEAKY = re.compile(r"sharepoint\.com|1drv\.ms|download=|(?=[\w-]*[A-Z])(?=[\w-]*[a-z])(?=[\w-]*\d)[\w-]{30,}")


def safe(text):
    """Refuse (red run, email to Francesco) any text that could carry the link; templates never should."""
    if LEAKY.search(text):
        raise SystemExit("refused to post a text that looks like it carries the link")
    return text


def put(name, value, var="GITHUB_OUTPUT"):
    if path := os.environ.get(var):
        with open(path, "a", encoding="utf-8") as f:
            f.write(f"{name}={value}\n")


def summary(line):
    print(line, flush=True)
    if path := os.environ.get("GITHUB_STEP_SUMMARY"):
        with open(path, "a", encoding="utf-8") as f:
            f.write(line + "\n\n")


def load_state():
    try:
        return json.loads(STATE.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}                        # missing or broken: a full build follows


# ------------------------------------------------------------------ download (build job, holds the secret)
class Refuse(Exception):
    pass


class HttpsOnly(urllib.request.HTTPRedirectHandler):
    max_redirections = 5

    def redirect_request(self, req, fp, code, msg, headers, newurl):
        if not (newurl.startswith("https://") or (os.environ.get("JOB_TEST_HTTP") and newurl.startswith("http://"))):
            raise Refuse()
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def link():
    """(address with download=1, strings to mask), or (None, []) when no usable link is set."""
    u = os.environ.get("FILE04_LINK", "").strip()
    if not (u.startswith("https://") or (os.environ.get("JOB_TEST_HTTP") and u.startswith("http://"))):
        return None, []
    parts = urllib.parse.urlsplit(u)
    hide = [u, parts.path.rstrip("/").rsplit("/", 1)[-1], *urllib.parse.parse_qs(parts.query).get("e", [])]
    return u + ("&" if parts.query else "?") + "download=1", [s for s in hide if len(s) >= 6]


def fetch(url):
    """One try: (status, bytes, Retry-After); never raises and never shows the address."""
    opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(http.cookiejar.CookieJar()), HttpsOnly())
    try:
        with opener.open(urllib.request.Request(url), timeout=60) as r:
            return r.status, r.read(MAX_BYTES + 1), None
    except urllib.error.HTTPError as e:
        return e.code, None, e.headers.get("Retry-After") if e.headers else None
    except Exception:
        return None, None, None


def word_file(data):
    if not data or len(data) > MAX_BYTES or data[:2] != b"PK":
        return False
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            return "word/document.xml" in z.namelist()
    except Exception:                    # any damaged or unusual zip counts as a failed download
        return False


def download():
    url, hide = link()
    for s in hide:
        print(f"::add-mask::{s}", flush=True)
    if not url:
        print("no usable link is set")
        return False
    after = 0                            # a server's "retry after" seconds, when it gives one
    for n, wait in enumerate(WAITS, 1):
        time.sleep(max(wait, after) if n > 1 else wait)
        status, data, hint = fetch(url)
        if status == 200 and word_file(data):
            TMP.mkdir(parents=True, exist_ok=True)
            DOCX.write_bytes(data)
            print(f"try {n}: downloaded {len(data)} bytes")
            return True
        print(f"try {n}: " + ("no answer" if status is None else f"HTTP {status}" + (", not a Word file" if status == 200 else "")))
        after = min(int(hint), 300) if str(hint or "").isdigit() else 0
    return False


def step_download():
    st, action = load_state(), os.environ.get("ACTION", "scheduled")
    ok = download()
    md5 = hashlib.md5(DOCX.read_bytes()).hexdigest() if ok else None
    code = build.code_fingerprint()
    fast = (ok and action in ("scheduled", "push", "check") and md5 == st.get("file04_md5") and code == st.get("code")
            and (st.get("deployed") or os.environ.get("PUBLISH") != "on"))        # never skip the first deploy
    TMP.mkdir(parents=True, exist_ok=True)
    (TMP / "download.json").write_text(json.dumps({"ok": ok, "md5": md5, "code": code, "fast": fast}))
    put("NEEDS_BUILD", "yes" if (ok and not fast) or action == "undo" else "no", "GITHUB_ENV")


# ------------------------------------------------------------------ build and check (build job)
def deployable(folder):
    return sorted(p.name for p in Path(folder).iterdir() if p.is_file() and not p.name.startswith("."))


def same(a, b):
    return a.is_file() and b.is_file() and a.read_bytes() == b.read_bytes()


def same_folder(a, b):
    return deployable(a) == deployable(b) and all(same(Path(a) / n, Path(b) / n) for n in deployable(a))


def fingerprint(folder):
    h = hashlib.md5()
    for n in deployable(folder):
        h.update(n.encode() + b"\0" + (Path(folder) / n).read_bytes())
    return h.hexdigest()[:16]


def what_changed(prev, vis, code_changed):
    parts = [f"{verb} {', '.join(ks)}" for verb, ks in (
        ("added", [k for k in vis if k not in prev]), ("removed", [k for k in prev if k not in vis]),
        ("changed", [k for k in vis if k in prev and prev[k] != vis[k]])) if ks]
    if code_changed:
        parts.append("page texts or code changed")
    return "; ".join(parts) or "order or layout changed"


def git(*args, binary=False):
    r = subprocess.run(["git", "-C", str(HERE), *args], capture_output=True, check=True)
    return r.stdout if binary else r.stdout.decode()


def run_build(st, dl, action):
    site = OUT / "site"
    try:
        md, _ = build.build(DOCX, site)
    except build.Refused as e:
        return {"mode": "problem", "problem": e.code, "detail": e.detail}
    vis, prev, hold = build.visible(md), st.get("visible"), st.get("hold")
    if hold and (action == "resume" or (action == "publish" and st.get("wipe_blocked")) or vis != hold.get("visible")):
        hold = None                      # lifted: the leads changed what students see, a coordinator resumed or approved
    if hold:
        shutil.copy(DOCS / "projects.html", site / "projects.html")      # the restored page stays while the hold lasts
        vis = prev                       # and what students see stays that page's
    fp = fingerprint(site)
    removed = len(set(prev) - set(vis)) if prev else 0
    if prev and not hold and (not vis or removed > 2) and not (action == "publish" and st.get("wipe_blocked") == fp):
        return {"mode": "problem", "problem": "WIPE", "detail": str(removed), "fingerprint": fp}
    if st.get("code") == dl["code"] and st.get("file04_md5") != dl["md5"]:
        others = [n for n in deployable(site) if n != "projects.html" and not same(site / n, DOCS / n)]
        if others:
            return {"mode": "problem", "problem": "OTHER_PAGE", "detail": ", ".join(others)}
    code_changed = st.get("code") not in (None, dl["code"])
    what = "first publish" if not st.get("deployed") else what_changed(prev or {}, vis, code_changed)
    return {"mode": "build", "changed": not same_folder(site, DOCS), "visible": vis, "hold": hold, "fingerprint": fp,
            "what": what, "texts_only": code_changed and prev == vis and bool(st.get("deployed")),
            "resumed": bool(st.get("hold")) and not hold, "approved": action == "publish" and st.get("wipe_blocked") == fp}


def run_undo(st, dl):
    undone = list((st.get("hold") or {}).get("undone", []))
    log = [l.split("\t", 1) for l in git("log", "--format=%H%x09%s", "--", "docs/projects.html").splitlines() if "\t" in l]
    current, page, c = (DOCS / "projects.html").read_bytes(), None, None
    for h in [h for h, s in log if s.startswith("Projects page updated") and h not in undone]:
        undone.append(h)
        older = git("show", f"{h}^:docs/projects.html", binary=True)
        if older != current:             # a step that would change nothing (just after a resume) is passed over
            page, c = older, h
            break
    if not c:
        return {"mode": "problem", "problem": "NOTHING_TO_UNDO"}
    site = OUT / "site"
    shutil.rmtree(site, ignore_errors=True)
    shutil.copytree(DOCS, site)
    (site / "projects.html").write_bytes(page)
    try:
        before = json.loads(git("show", f"{c}^:state.json")).get("visible")
    except (subprocess.CalledProcessError, ValueError):
        before = None
    now = st.get("visible")
    if dl.get("ok"):
        try:
            now = build.visible(build.docx_to_md(DOCX))
        except build.Refused:
            pass
    return {"mode": "undo", "changed": not same_folder(site, DOCS), "commit": c[:7], "visible": before,
            "code": st.get("code"),      # the other pages stay as deployed, so their code fingerprint stays too
            "fingerprint": fingerprint(site), "hold": {"visible": now, "undone": undone}}


def step_build():
    dl = json.loads((TMP / "download.json").read_text())
    st, action = load_state(), os.environ.get("ACTION", "scheduled")
    res = {"action": action, "md5": dl["md5"], "code": dl["code"], "publish_on": os.environ.get("PUBLISH") == "on"}
    if action == "undo":
        res.update(run_undo(st, dl))
    elif not dl["ok"]:
        res.update(mode="problem", problem="DOWNLOAD")
    elif dl["fast"]:
        res.update(mode="nothing")
    else:
        res.update(run_build(st, dl, action))
    # deploy whatever differs from what was last deployed; "publish" always deploys, as a coordinator's publish-now
    res["deploy"] = (res["publish_on"] and not res.get("problem") and res.get("mode") in ("build", "undo")
                     and (res.get("fingerprint") != st.get("deployed") or action == "publish"))
    OUT.mkdir(parents=True, exist_ok=True)
    (OUT / "result.json").write_text(json.dumps(res, indent=1))
    put("deploy", "yes" if res["deploy"] else "no")
    summary(f"mode: {res['mode']}" + (f"; problem: {res['problem']}" if res.get("problem") else "")
            + (f"; {res['what']}" if res.get("changed") and res.get("what") else "") + f"; publish: {'yes' if res['deploy'] else 'no'}"
            + ("" if res["publish_on"] else " (publishing is off)")
            + ("; the undo changes nothing live" if res.get("mode") == "undo" and not res["deploy"] and res["publish_on"] else ""))


# ------------------------------------------------------------------ record and tell (record job, no secret)
def gh(*args):
    return subprocess.run(["gh", *args], capture_output=True, text=True, check=True).stdout


class Issues:
    """Alerts and publish notes as GitHub issues; their numbers live in state.json, so outsiders' issues are never touched."""

    def __init__(self, state, run, call=None):
        self.st, self.run, self.call = state, run, call or gh
        self.today = str(dt.date.today())
        self.people = [p for p in os.environ.get("ALERT_PEOPLE", "").split() if re.fullmatch(r"[A-Za-z0-9-]{1,39}", p)]

    def text(self, body):
        return safe(f"{body}\n\nRun: {self.run}" + ("\n\n" + " ".join("@" + p for p in self.people) if self.people else ""))

    def create(self, title, body, label):
        self.call("label", "create", label, "--force", "--color", "B60205" if label == "website-alert" else "0E8A16")
        args = ["issue", "create", "--title", safe(title), "--body", body, "--label", label]
        try:
            out = self.call(*args, *[a for p in self.people for a in ("--assignee", p)])
        except subprocess.CalledProcessError:              # someone not assignable yet: the mentions still notify
            out = self.call(*args)
        return int(out.strip().rstrip("/").rsplit("/", 1)[-1])

    def bot_issues(self, label):
        """Open issues the job's own account opened under a label: a fallback for numbers lost from the record."""
        try:
            items = json.loads(self.call("issue", "list", "--label", label, "--state", "open",
                                         "--json", "number,title,author", "--limit", "100") or "[]")
        except (subprocess.CalledProcessError, ValueError):
            return []
        return [i for i in items if (i.get("author") or {}).get("is_bot") and "github-actions" in (i.get("author") or {}).get("login", "")]

    def alert(self, code, detail="", fp=""):
        title, body = (s.format(detail=detail, fp=fp) for s in ALERTS[code])
        body = self.text(body)
        alerts = self.st.setdefault("alerts", {})
        rec = alerts.get(code)
        if not (rec and rec.get("open")):
            lost = [i for i in self.bot_issues("website-alert") if i["title"] == title]
            if lost:                                         # opened by a run whose record never landed: reuse it
                rec = alerts[code] = {"number": lost[0]["number"], "open": True}
        if rec and rec.get("open"):
            if rec.get("commented") != self.today:
                self.call("issue", "comment", str(rec["number"]), "--body", safe("Still the case. ") + body)
                rec["commented"] = self.today
            return
        if rec and rec.get("closed", "") >= str(dt.date.today() - dt.timedelta(days=7)):
            self.call("issue", "reopen", str(rec["number"]))
            self.call("issue", "comment", str(rec["number"]), "--body", safe("Back again. ") + body)
            rec.update(open=True, commented=self.today)
            return
        self.st["alerts"][code] = {"number": self.create(title, body, "website-alert"), "open": True, "commented": self.today}

    def close(self, codes=None, own=False, note="Fixed: the last run worked."):
        """Close open alerts in codes (all when None); an alert in OWN_CHECK closes only when its own check asks (own)."""
        for code, rec in self.st.get("alerts", {}).items():
            mine = (own and codes is not None and code in codes) if code in OWN_CHECK else (codes is None or code in codes)
            if rec.get("open") and mine:
                self.call("issue", "close", str(rec["number"]), "--comment", self.text(note))
                rec.update(open=False, closed=self.today)
        if own and codes:                                    # an alert of its own check whose number was lost from the record
            known = {r.get("number") for r in self.st.get("alerts", {}).values()}
            titles = {ALERTS[c][0] for c in codes if c in OWN_CHECK}
            for i in self.bot_issues("website-alert"):
                if i["number"] not in known and i["title"] in titles:
                    self.call("issue", "close", str(i["number"]), "--comment", self.text(note))
        if codes is None:                                    # a fully working run also closes alerts whose numbers were lost
            known = {r.get("number") for r in self.st.get("alerts", {}).values()}
            own_titles = {ALERTS[c][0] for c in OWN_CHECK}
            for i in self.bot_issues("website-alert"):
                if i["number"] not in known and i["title"] not in own_titles:
                    self.call("issue", "close", str(i["number"]), "--comment", self.text(note))

    def notes_issue(self):
        """The pinned "Website updates" issue, opened on the first publish; its number goes into the record."""
        if not self.st.get("notes_issue"):
            lost = [i for i in self.bot_issues("website-notes") if i["title"] == "Website updates"]
            if lost:
                self.st["notes_issue"] = lost[0]["number"]
                return self.st["notes_issue"]
            n = self.st["notes_issue"] = self.create("Website updates", self.text(
                "Every publish of the website adds a comment here, with the projects added, changed or removed and how to undo it."),
                "website-notes")
            try:
                self.call("issue", "pin", str(n))
            except subprocess.CalledProcessError:
                pass
        return self.st["notes_issue"]

    def note(self, key, **kw):
        self.call("issue", "comment", str(self.notes_issue()), "--body", safe(NOTES[key].format(run=self.run, **kw)))


SYNCED = []                              # set once docs/ holds what went live: only then is docs/ committed


def sync_docs(site):
    for p in DOCS.iterdir():
        p.unlink() if p.is_file() else shutil.rmtree(p)
    for p in Path(site).iterdir():
        shutil.copy(p, DOCS)
    SYNCED.append(True)


def commit_and_push(msg, paths=("state.json",)):
    git("add", "--", *paths)
    if not git("diff", "--cached", "--name-only").strip():
        return
    git("-c", "user.name=github-actions[bot]", "-c", "user.email=41898282+github-actions[bot]@users.noreply.github.com",
        "commit", "-q", "-m", safe(msg))
    for _ in range(3):
        try:
            git("pull", "--rebase", "--autostash", "-q", "origin", "main")
            git("push", "-q", "origin", "HEAD:main")
            return
        except subprocess.CalledProcessError:
            time.sleep(5)
    raise SystemExit("could not push the record; the next run repeats it")


def trial_compare(res, new, issues):
    """Check-only trial: the cloud build against the live site's repository, at a recorded commit."""
    repo = os.environ.get("TRIAL_LIVE_REPO")
    if not repo or res.get("mode") != "build":
        return None
    sha = issues.call("api", f"repos/{repo}/commits/main", "--jq", ".sha").strip()
    site, diff = OUT / "site", []
    for n in deployable(site):
        live = json.loads(issues.call("api", f"repos/{repo}/contents/{n}?ref={sha}"))
        if base64.b64decode(live["content"]) != (site / n).read_bytes():
            diff.append(n)
    old = new.get("trial", {})
    runs = 0 if not diff else (1 if old.get("sha") != sha[:12] else old.get("runs", 0) + 1)
    new["trial"] = {"sha": sha[:12], "diff": diff, "runs": runs, "checked": issues.today}
    if runs >= 2:
        issues.alert("TRIAL", ", ".join(diff))
    elif not diff:
        issues.close({"TRIAL"})
        sync_docs(site)                  # docs/ follows the live site while the cloud build matches it
        new.update(file04_md5=res["md5"], code=res["code"], visible=res["visible"])
    return f"trial: {'equal to' if not diff else 'differs from'} the live site" + (f" ({', '.join(diff)})" if diff else "")


def clock_check(issues):
    """The job watches the outside clock: with CLOCK on, a day without a run the clock started opens an alert.
    A failed GitHub call never fails the run: the check says so in the run summary and tries again next run."""
    try:
        if os.environ.get("CLOCK", "").strip().lower() != "on":
            summary("Clock check: off (the repository variable CLOCK is not on).")
            issues.close({"CLOCK"}, own=True, note="The clock check is switched off.")
            return
        try:
            last = issues.call("api", "repos/{owner}/{repo}/actions/workflows/website.yml/runs?event=workflow_dispatch&per_page=1",
                               "--jq", '.workflow_runs[0].created_at // ""').strip()
            age = dt.datetime.now(dt.timezone.utc) - dt.datetime.fromisoformat(last.replace("Z", "+00:00")) if last else None
        except (subprocess.CalledProcessError, ValueError):
            summary("Clock check: the runs could not be read, so nothing is concluded.")
            return
        if age is not None and age < dt.timedelta(hours=CLOCK_HOURS):
            summary(f"Clock check: the clock last started a run {age.total_seconds() / 3600:.1f} h ago.")
            issues.close({"CLOCK"}, own=True)
        else:
            summary("Clock check: no run started by the clock " + (f"for {age.total_seconds() / 3600:.0f} h" if age else "yet") + "; alert.")
            issues.alert("CLOCK")
    except subprocess.CalledProcessError:
        summary("Clock check: GitHub refused an issue update; the next run tries again.")


def step_record(call=None):
    SYNCED.clear()
    res = json.loads((OUT / "result.json").read_text())
    st = load_state()
    new = json.loads(json.dumps(st))
    issues = Issues(new, os.environ.get("RUN_URL", ""), call)
    deploy_ok = os.environ.get("DEPLOY_RESULT") == "success"
    problem, msg, note = res.get("problem"), None, None
    fails = new.setdefault("failures", {})
    if res.get("md5"):                   # the download worked: a run of download failures is over
        fails.pop("DOWNLOAD", None)
        issues.close({"DOWNLOAD"})
    if res.get("deploy"):
        if deploy_ok:
            sync_docs(OUT / "site")
            new.update(file04_md5=res["md5"], code=res["code"], hold=res.get("hold"), wipe_blocked=None,
                       deployed=res["fingerprint"])
            if res.get("visible") is not None:
                new["visible"] = res["visible"]
            fails.pop("DEPLOY", None)
            issues.close({"DEPLOY"})
            if res["mode"] == "undo":
                key, kw = "undo", {"commit": res["commit"]}
            else:
                key = "approved" if res.get("approved") else "texts" if res.get("texts_only") else "publish"
                kw = {"what": res["what"]}
            msg, note = COMMITS[key].format(**kw), (key, kw)
        else:
            problem = "DEPLOY"
    elif res.get("mode") == "build" and not res["publish_on"] and os.environ.get("TRIAL_LIVE_REPO"):
        msg = trial_compare(res, new, issues)
    elif res.get("mode") == "build":     # nothing to deploy: record the fingerprints, so later runs take the fast path
        new.update(file04_md5=res["md5"], code=res["code"], visible=res["visible"], hold=res.get("hold"))
        if res["publish_on"]:
            fails.pop("DEPLOY", None)
            issues.close({"DEPLOY"})
            if res.get("changed") and res.get("fingerprint") == st.get("deployed"):
                sync_docs(OUT / "site")  # the live site already shows this build: docs/ follows it
        msg = COMMITS["state"].format(why="hold lifted" if res.get("resumed") else "saved, nothing visible changed")
        if res.get("resumed"):
            note = ("resume", {})
    if problem in TRANSIENT:
        count = fails.get(problem, 0) + 1
        fails[problem] = count
        msg = msg or COMMITS["state"].format(why=f"{problem.lower()} failed, {count} in a row")
        if count >= 2:
            issues.alert(problem)
    elif problem in QUIET:
        summary("Nothing to undo: no publish caused by file 04 is left in the history.")
    elif problem:
        if problem == "WIPE":
            new["wipe_blocked"] = res.get("fingerprint")
        issues.alert(problem, res.get("detail", ""), res.get("fingerprint", ""))
        msg = msg or COMMITS["state"].format(why=f"build held back ({problem})")
    else:
        issues.close(None if res["publish_on"] else set(new.get("alerts", {})) - {"TRIAL"})
    clock_check(issues)
    if not fails:
        new.pop("failures", None)
    last = int(git("log", "-1", "--format=%ct") or 0)
    if new == st and time.time() - last > 30 * 86400:
        new["kept_alive"] = issues.today
        msg = COMMITS["state"].format(why="keep-alive")
    if note:
        issues.notes_issue()             # opened before the record, so its number is part of it
    if new != st or msg:
        STATE.write_text(json.dumps(new, indent=1, sort_keys=True) + "\n", encoding="utf-8")
        try:
            commit_and_push(msg or COMMITS["state"].format(why="alerts"), ("state.json", "docs") if SYNCED else ("state.json",))
        except SystemExit:
            if res.get("action") in ("undo", "resume", "publish") and res.get("deploy") and deploy_ok:
                issues.alert("RECORD")   # a button's effect is live but unrecorded: ask for the press again
            raise
    if note:
        issues.note(note[0], **note[1])  # told only once the record is safely pushed


if __name__ == "__main__":
    {"download": step_download, "build": step_build, "record": step_record}[sys.argv[1]]()
