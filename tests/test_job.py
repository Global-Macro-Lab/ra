# CC Opus 5.5
"""job.py end to end on a scratch copy of the repository with a throwaway remote; GitHub is faked.

Each run() plays the three jobs of one workflow run: download, build (and the deploy job's success or
failure) and record. Needs pandoc 3.12, python-docx and git."""
import contextlib
import datetime as dt
import http.server
import importlib
import io
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(HERE / "tests"))
from docx_factory import BASELINE_ROWS, BASELINE_SECTIONS, make_file04   # noqa: E402

FAKE_LINK_TOKEN = "IQBfAkeT0kenFoRTesTs_0123456789abcdefXYZ"


class FakeGh:
    """Records gh calls; issue numbers count up; api calls return a fixed live repository."""

    def __init__(self, live=None):
        self.calls, self.n, self.live, self.sha, self.listed = [], 100, live or {}, "a" * 40, []
        self.dispatched, self.lookup_fails = "", False         # the last run the clock started; the lookup failing
        self.issues_fail = False                               # GitHub refusing issue updates

    def __call__(self, *args):
        self.calls.append(args)
        if self.issues_fail and args[0] == "issue" and args[1] != "list":
            raise subprocess.CalledProcessError(1, ["gh", *args])
        if args[:2] == ("issue", "list"):
            return json.dumps(self.listed)
        if args[:2] == ("issue", "create"):
            self.n += 1
            return f"https://github.com/x/ra/issues/{self.n}\n"
        if args[0] == "api" and args[1].endswith("/commits/main"):
            return self.sha + "\n"
        if args[0] == "api" and "/contents/" in args[1]:
            import base64
            name = args[1].split("/contents/")[1].split("?")[0]
            return json.dumps({"content": base64.b64encode(self.live.get(name, b"")).decode()})
        if args[0] == "api" and "event=workflow_dispatch" in args[1]:
            if self.lookup_fails:
                raise subprocess.CalledProcessError(1, ["gh", *args])
            return self.dispatched + "\n"
        return ""

    def kinds(self):
        """The issue commands that change something (lookups left out)."""
        return [a[:2] for a in self.calls if a[0] == "issue" and a[1] != "list"]

    def bodies(self):
        return " ".join(" ".join(a) for a in self.calls)


def sh(*args, cwd):
    return subprocess.run(args, cwd=cwd, capture_output=True, text=True, check=True).stdout


class Repo:
    """A scratch repository whose docs/ and state.json start as on the first day of the trial."""

    def __init__(self, rows=BASELINE_ROWS, sections=BASELINE_SECTIONS):
        self.base = Path(tempfile.mkdtemp(prefix="ra_job_test_"))
        self.root, remote = self.base / "ra", self.base / "remote.git"
        self.root.mkdir()
        for f in ("build.py", "job.py", "requirements.txt"):
            shutil.copy(HERE / f, self.root)
        for d in ("content", "assets", "tests", ".github"):
            shutil.copytree(HERE / d, self.root / d, ignore=shutil.ignore_patterns("__pycache__"))
        os.environ["RUNNER_TEMP"] = str(self.base / "runner")
        os.environ["GITHUB_STEP_SUMMARY"] = str(self.base / "summary.md")     # the run summary, as on GitHub
        for m in ("job", "build"):
            sys.modules.pop(m, None)
        sys.path.insert(0, str(self.root))
        self.job, self.build = importlib.import_module("job"), importlib.import_module("build")
        sys.path.remove(str(self.root))
        self.job.WAITS = (0, 0, 0)
        self.docx = self.base / "f04.docx"
        make_file04(self.docx, rows, sections)
        self.build.build_site(self.build.docx_to_md(self.docx), self.root / "docs")
        (self.root / "state.json").write_text("{}\n")
        sh("git", "init", "-q", "--bare", str(remote), cwd=self.base)
        for cmd in (("git", "init", "-q", "-b", "main"), ("git", "remote", "add", "origin", str(remote)),
                    ("git", "add", "-A"), ("git", "-c", "user.name=t", "-c", "user.email=t@t", "commit", "-q", "-m", "start"),
                    ("git", "push", "-q", "origin", "main")):
            sh(*cmd, cwd=self.root)
        self.gh = FakeGh()

    def edit(self, rows=BASELINE_ROWS, sections=BASELINE_SECTIONS, **kw):
        make_file04(self.docx, rows, sections, **kw)

    def run(self, action="scheduled", publish="on", deploy_ok=True, download_ok=True, trial_repo="", clock=""):
        job = self.job
        env = {"ACTION": action, "PUBLISH": publish, "ALERT_PEOPLE": "FAmodeo", "RUN_URL": "https://github.com/x/ra/actions/runs/1",
               "TRIAL_LIVE_REPO": trial_repo, "CLOCK": clock}
        os.environ.update(env)
        shutil.rmtree(job.TMP, ignore_errors=True)

        def fake_download():
            if not download_ok:
                return False
            job.TMP.mkdir(parents=True, exist_ok=True)
            shutil.copy(self.docx, job.DOCX)
            return True
        job.download = fake_download
        with contextlib.redirect_stdout(io.StringIO()):
            job.step_download()
            job.step_build()
        res = json.loads((job.OUT / "result.json").read_text())
        os.environ["DEPLOY_RESULT"] = ("success" if deploy_ok else "failure") if res["deploy"] else "skipped"
        with contextlib.redirect_stdout(io.StringIO()):
            job.step_record(self.gh)
        return res

    def state(self):
        return json.loads((self.root / "state.json").read_text())

    def close(self):
        shutil.rmtree(self.base, ignore_errors=True)

    def log(self):
        return sh("git", "log", "--format=%s", cwd=self.root).splitlines()

    def page(self):
        """The live projects page, with pandoc's line wrapping undone."""
        return " ".join((self.root / "docs" / "projects.html").read_text().split())


ALPHA_TEXT = "A made-up project used to test the website job."


def alpha(text):
    return [(BASELINE_SECTIONS[0][0], [("Project description.", text), BASELINE_SECTIONS[0][1][1]]), BASELINE_SECTIONS[1]]


class Flow(unittest.TestCase):
    def setUp(self):
        self.r = Repo()

    def tearDown(self):
        self.r.close()

    def test_first_run_publishes_then_fast_path(self):
        res = self.r.run()
        self.assertEqual((res["mode"], res["deploy"], res["what"]), ("build", True, "first publish"))
        self.assertEqual(self.r.log()[0], "Projects page updated: first publish")
        self.assertEqual(self.r.run()["mode"], "nothing")

    def test_publish_note_and_record(self):
        self.r.run()
        self.r.edit(sections=alpha("A new made-up description."))
        res = self.r.run()
        self.assertEqual((res["deploy"], res["what"]), (True, "changed P1"))
        self.assertEqual(self.r.log()[0], "Projects page updated: changed P1")
        self.assertIn("A new made-up description.", self.r.page())
        self.assertIn(("issue", "pin"), self.r.gh.kinds())
        self.assertIn("Projects page updated: changed P1. Undo: Actions › Website › Run workflow › undo.", self.r.gh.bodies())
        self.assertEqual(self.r.run()["mode"], "nothing")

    def test_failed_deployment_is_retried_then_alerted(self):
        self.r.run()
        self.r.edit(sections=alpha("Edit that fails to deploy."))
        self.assertTrue(self.r.run(deploy_ok=False)["deploy"])
        self.assertNotIn("Edit that fails to deploy.", self.r.page())
        self.assertEqual(self.r.state()["failures"], {"DEPLOY": 1})
        self.assertNotIn("Website not published", self.r.gh.bodies())
        self.assertTrue(self.r.run(deploy_ok=False)["deploy"])           # not taken for done: tried again
        self.assertIn("Website not published: the deployment failed", self.r.gh.bodies())
        self.r.run()
        self.assertIn("Edit that fails to deploy.", self.r.page())
        self.assertNotIn("failures", self.r.state())
        self.assertIn(("issue", "close"), self.r.gh.kinds())

    def test_failed_record_after_deployment_redeploys(self):
        self.r.run()
        self.r.edit(sections=alpha("Edit whose record fails."))
        self.r.job.commit_and_push, real = (lambda *a: (_ for _ in ()).throw(SystemExit("push failed"))), self.r.job.commit_and_push
        with self.assertRaises(SystemExit):
            self.r.run()
        self.r.job.commit_and_push = real
        sh("git", "checkout", "-q", "--", "docs", "state.json", cwd=self.r.root)
        self.assertTrue(self.r.run()["deploy"])                          # the next run deploys again and records
        self.assertEqual(self.r.log()[0], "Projects page updated: changed P1")

    def test_wipe_guard_and_approval(self):
        rows = [*BASELINE_ROWS, ["P4", "Delta", "Test Lead D", "x", "y", "1"], ["P5", "Epsilon", "Test Lead E", "x", "y", "1"]]
        self.r.edit(rows=rows)
        self.r.run()
        self.r.edit(rows=[[*r[:2], "", *r[3:]] if r[0] != "P1" else r for r in rows])
        res = self.r.run()
        self.assertEqual((res["problem"], res["detail"]), ("WIPE", "3"))
        self.assertIn("would remove 3 open projects", self.r.gh.bodies())
        self.assertFalse(self.r.run()["deploy"])
        res = self.r.run(action="publish")
        self.assertTrue(res["deploy"] and res["approved"])
        self.assertTrue(self.r.log()[0].endswith("(approved)"))

    def test_columns_alert_once_a_day_then_closed(self):
        self.r.run()
        n0 = len(self.r.gh.calls)
        self.r.edit(columns=["Code", "Project", "Lead", "Topics", "Example tasks", "Max students"])
        self.assertEqual(self.r.run()["problem"], "COLUMNS")
        self.r.run()
        self.assertEqual([a[:2] for a in self.r.gh.calls[n0:] if a[:2] in (("issue", "create"), ("issue", "comment"))],
                         [("issue", "create")])
        self.r.edit()
        self.r.run()
        self.assertEqual(self.r.gh.kinds()[-1], ("issue", "close"))
        self.r.edit(columns=["Code", "Project", "Lead", "Topics", "Example tasks", "Max students"])
        self.r.run()
        self.assertEqual(self.r.gh.kinds()[-2:], [("issue", "reopen"), ("issue", "comment")])

    def test_download_alert_after_two_failures(self):
        self.r.run()
        self.assertEqual(self.r.run(download_ok=False)["problem"], "DOWNLOAD")
        self.assertNotIn("File 04 could not be downloaded", self.r.gh.bodies())
        self.r.run(download_ok=False)
        self.assertIn("File 04 could not be downloaded", self.r.gh.bodies())
        self.r.run()
        self.assertEqual(self.r.gh.kinds()[-1], ("issue", "close"))

    def test_unsafe_and_other_page(self):
        self.r.run()
        self.r.edit(sections=alpha("Click <script>alert(1)</script> here."))
        self.assertEqual(self.r.run()["problem"], "UNSAFE")
        self.r.edit(sections=alpha("A plain made-up text."))
        (self.r.root / "docs" / "index.html").write_text("changed by hand")
        self.assertEqual((self.r.run()["problem"], self.r.run()["detail"]), ("OTHER_PAGE", "index.html"))

    def test_undo_hold_resume(self):
        self.r.run()
        self.r.edit(sections=alpha("First made-up edit."))
        self.r.run()
        self.r.edit(sections=alpha("Second made-up edit."))
        self.r.run()
        res = self.r.run(action="undo")
        self.assertEqual(res["mode"], "undo")
        self.assertIn("First made-up edit.", self.r.page())
        self.assertTrue(self.r.log()[0].startswith("Undo: projects page as before"))
        self.assertEqual(self.r.run()["mode"], "nothing")                 # same file: the hold keeps the page
        self.r.edit(sections=alpha("Second made-up edit."), rows=[*BASELINE_ROWS[:2], [*BASELINE_ROWS[2][:4], "Other tasks", "1"]])
        self.r.run()                                                     # a change students cannot see: still held
        self.assertIn("First made-up edit.", self.r.page())
        home = self.r.root / "content" / "home.md"
        home.write_text(home.read_text() + "\nA made-up line.\n")
        sh("git", "-c", "user.name=t", "-c", "user.email=t@t", "commit", "-q", "-am", "A page-text edit", cwd=self.r.root)
        sh("git", "push", "-q", "origin", "main", cwd=self.r.root)
        self.r.run(action="push")                                        # a page-text push during the hold
        self.assertIn("First made-up edit.", self.r.page())
        self.assertIn("A made-up line.", (self.r.root / "docs" / "index.html").read_text())
        res = self.r.run(action="undo")                                  # a second undo goes back one more step
        self.assertIn(ALPHA_TEXT, self.r.page())
        self.r.run(action="resume")
        self.assertIn("Second made-up edit.", self.r.page())
        self.assertIsNone(self.r.state().get("hold"))

    def test_hold_lifts_on_a_visible_edit(self):
        self.r.run()
        self.r.edit(sections=alpha("First made-up edit."))
        self.r.run()
        self.r.run(action="undo")
        self.r.edit(sections=alpha("The fix by the lead."))
        self.assertTrue(self.r.run()["deploy"])
        self.assertIn("The fix by the lead.", self.r.page())

    def test_nothing_to_undo(self):
        self.r.run()
        self.assertEqual(self.r.run(action="undo")["problem"], "NOTHING_TO_UNDO")
        self.assertFalse([a for a in self.r.gh.calls if a[:2] == ("issue", "create") and "website-alert" in a])

    def test_keep_alive(self):
        self.r.run()
        old = str(int(time.time()) - 40 * 86400)
        subprocess.run(["git", "-c", "user.name=t", "-c", "user.email=t@t", "commit", "-q", "--allow-empty", "-m", "old"],
                       cwd=self.r.root, env={**os.environ, "GIT_COMMITTER_DATE": f"{old} +0000"}, check=True)
        self.r.run()
        self.assertEqual(self.r.log()[0], "State: keep-alive")

    def test_trial_compare(self):
        live = {n: (self.r.root / "docs" / n).read_bytes() for n in self.r.job.deployable(self.r.root / "docs")}
        self.r.gh.live = dict(live)
        self.r.run(publish="off", trial_repo="FAmodeo/gml-ra")
        self.assertEqual(self.r.state()["trial"]["diff"], [])
        self.r.edit(sections=alpha("An edit the Mac has not published yet."))
        self.r.run(publish="off", trial_repo="FAmodeo/gml-ra")
        self.assertEqual(self.r.state()["trial"]["runs"], 1)
        self.r.gh.sha = "b" * 40                                          # the Mac published meanwhile: excused once
        self.r.run(publish="off", trial_repo="FAmodeo/gml-ra")
        self.assertEqual(self.r.state()["trial"]["runs"], 1)
        self.r.run(publish="off", trial_repo="FAmodeo/gml-ra")
        self.assertIn("Trial: the cloud build differs from the live site", self.r.gh.bodies())


class ClockCheck(unittest.TestCase):
    """The job watches the outside clock: a day without a run the clock started opens an alert, for FAmodeo only."""
    TITLE = "The hourly clock has not started the website job for a day"

    def setUp(self):
        self.r = Repo()
        self.r.run()                                                      # the first publish

    def tearDown(self):
        self.r.close()

    @staticmethod
    def ago(hours):
        return (dt.datetime.now(dt.timezone.utc) - dt.timedelta(hours=hours)).strftime("%Y-%m-%dT%H:%M:%SZ")

    def lookups(self):
        return [a for a in self.r.gh.calls if a[0] == "api" and "event=workflow_dispatch" in a[1]]

    def creates(self):
        return [a for a in self.r.gh.calls if a[:2] == ("issue", "create") and "website-alert" in a]

    def test_off_unless_the_variable_says_on(self):
        self.r.run()
        self.assertEqual(self.lookups(), [])
        self.assertNotIn(self.TITLE, self.r.gh.bodies())

    def test_a_recent_clock_run_is_fine(self):
        self.r.gh.dispatched = self.ago(2)
        self.r.run(clock="on")
        self.assertEqual(len(self.lookups()), 1)
        self.assertNotIn(self.TITLE, self.r.gh.bodies())
        self.assertIn("Clock check: the clock last started a run 2.0 h ago.", (self.r.base / "summary.md").read_text())

    def test_a_day_without_one_alerts_francesco_only_then_closes_when_the_clock_runs(self):
        self.r.gh.dispatched = self.ago(30)
        self.r.run(clock="on")
        [create] = self.creates()
        self.assertIn(self.TITLE, create)
        body = create[create.index("--body") + 1]
        self.assertEqual((body.count("@"), body.endswith("@FAmodeo")), (1, True))
        self.assertEqual([create[i + 1] for i, a in enumerate(create) if a == "--assignee"], ["FAmodeo"])
        self.assertTrue(self.r.state()["alerts"]["CLOCK"]["open"])
        self.r.run(clock="on")                                            # still silent: no second issue
        self.assertEqual(len(self.creates()), 1)
        self.r.gh.dispatched = self.ago(0.5)                              # the clock runs again
        self.r.run(clock="on")
        self.assertEqual(self.r.gh.kinds()[-1], ("issue", "close"))
        self.assertFalse(self.r.state()["alerts"]["CLOCK"]["open"])

    def test_no_clock_run_ever_alerts(self):
        self.r.run(clock="on")
        self.assertIn(self.TITLE, self.r.gh.bodies())
        self.assertIn("Clock check: no run started by the clock yet; alert.", (self.r.base / "summary.md").read_text())

    def test_a_run_that_merely_works_does_not_close_it(self):
        self.r.gh.dispatched = self.ago(30)
        self.r.run(clock="on")
        n = len(self.r.gh.calls)
        self.r.edit(sections=alpha("An edit while the clock is silent."))
        self.assertTrue(self.r.run(clock="on")["deploy"])                # a working run that publishes
        self.assertEqual([a for a in self.r.gh.calls[n:] if a[:2] == ("issue", "close")], [])
        self.assertTrue(self.r.state()["alerts"]["CLOCK"]["open"])
        n = len(self.r.gh.calls)
        self.r.run(publish="off", clock="on")                            # nor the trial's close, which once flapped it
        self.assertEqual([a[:2] for a in self.r.gh.calls[n:] if a[0] == "issue" and a[1] in ("close", "reopen")], [])
        self.assertTrue(self.r.state()["alerts"]["CLOCK"]["open"])

    def test_unreadable_runs_conclude_nothing(self):
        self.r.gh.lookup_fails = True
        self.r.run(clock="on")
        self.assertNotIn(self.TITLE, self.r.gh.bodies())

    def test_switched_off_closes_an_open_alert(self):
        self.r.gh.dispatched = self.ago(30)
        self.r.run(clock="on")
        self.r.run()
        self.assertEqual(self.r.gh.kinds()[-1], ("issue", "close"))
        self.assertIn("The clock check is switched off.", [a for a in self.r.gh.calls if a[:2] == ("issue", "close")][-1][-1])
        self.assertFalse(self.r.state()["alerts"]["CLOCK"]["open"])

    def test_the_variable_may_be_written_loosely(self):
        self.r.gh.dispatched = self.ago(1)
        self.r.run(clock=" On ")
        self.assertEqual(len(self.lookups()), 1)

    def test_a_refused_issue_update_never_fails_the_run(self):
        self.r.gh.dispatched = self.ago(30)
        self.r.gh.issues_fail = True
        self.r.run(clock="on")                                            # a quiet run: only the clock check posts
        self.assertNotIn("CLOCK", self.r.state().get("alerts", {}))
        self.r.gh.issues_fail = False
        self.r.run(clock="on")                                            # the next run tries again
        self.assertTrue(self.r.state()["alerts"]["CLOCK"]["open"])

    def test_a_lost_clock_alert_is_closed_when_the_clock_runs_again(self):
        self.r.gh.listed = [{"number": 78, "title": self.TITLE, "author": {"is_bot": True, "login": "app/github-actions"}}]
        self.r.gh.dispatched = self.ago(0.5)
        self.r.run(clock="on")
        self.assertIn(("issue", "close", "78"), [a[:3] for a in self.r.gh.calls])

    def test_a_clock_alert_whose_number_was_lost_is_reused_not_closed(self):
        self.r.gh.listed = [{"number": 77, "title": self.TITLE, "author": {"is_bot": True, "login": "app/github-actions"}}]
        self.r.gh.dispatched = self.ago(30)
        n = len(self.r.gh.calls)
        self.r.run(clock="on")
        self.assertEqual([a[:2] for a in self.r.gh.calls[n:] if a[0] == "issue" and a[1] in ("close", "create")], [])
        self.assertEqual(self.r.state()["alerts"]["CLOCK"]["number"], 77)


class Fixes(unittest.TestCase):
    """One test per finding of the two independent verifications."""

    def setUp(self):
        self.r = Repo()

    def tearDown(self):
        self.r.close()

    def test_forced_first_deploy_after_the_trial(self):
        self.r.gh.live = {n: (self.r.root / "docs" / n).read_bytes() for n in self.r.job.deployable(self.r.root / "docs")}
        self.r.run(publish="off", trial_repo="FAmodeo/gml-ra")            # the trial: docs/ and the record match the build
        self.assertFalse(self.r.run(publish="off")["deploy"])
        res = self.r.run()                                               # the switch: publishing on, nothing deployed yet
        self.assertTrue(res["deploy"])
        self.assertEqual(self.r.state()["deployed"], res["fingerprint"])
        self.assertEqual(self.r.run()["mode"], "nothing")

    def test_publish_button_always_deploys(self):
        self.r.run()
        self.assertTrue(self.r.run(action="publish")["deploy"])

    def test_undo_keeps_the_deployed_code_fingerprint(self):
        self.r.run()
        self.r.edit(sections=alpha("An edit to undo."))
        self.r.run()
        home = self.r.root / "content" / "home.md"
        home.write_text(home.read_text() + "\nA text pushed during the undo.\n")
        sh("git", "-c", "user.name=t", "-c", "user.email=t@t", "commit", "-q", "-am", "text", cwd=self.r.root)
        sh("git", "push", "-q", "origin", "main", cwd=self.r.root)
        self.r.run(action="undo")                                        # the undo keeps the deployed other pages
        res = self.r.run(action="push")                                  # the push's own run must still deploy the text
        self.assertTrue(res["deploy"])
        self.assertIn("A text pushed during the undo.", (self.r.root / "docs" / "index.html").read_text())
        self.assertNotIn("An edit to undo.", self.r.page())

    def test_resume_after_undoing_an_approved_wipe(self):
        rows = [*BASELINE_ROWS, ["P4", "Delta", "Test Lead D", "x", "y", "1"], ["P5", "Epsilon", "Test Lead E", "x", "y", "1"]]
        self.r.edit(rows=rows)
        self.r.run()
        self.r.edit(rows=[[*r[:2], "", *r[3:]] if r[0] != "P1" else r for r in rows])
        self.assertEqual(self.r.run()["problem"], "WIPE")
        self.assertTrue(self.r.run(action="publish")["approved"])
        self.r.run(action="undo")
        self.assertEqual(self.r.run(action="resume")["problem"], "WIPE")    # back to the held-back edit: asks again
        res = self.r.run(action="publish")
        self.assertTrue(res["deploy"] and res["approved"])
        self.assertIsNone(self.r.state().get("hold"))
        self.assertNotIn(">P4<", self.r.page())

    def test_download_count_resets_when_a_download_works(self):
        self.r.run()
        self.r.run(download_ok=False)
        self.r.edit(columns=["Code", "Project", "Lead", "Topics", "Example tasks", "Max students"])
        self.r.run()                                                     # a download that works, with another problem
        self.r.run(download_ok=False)
        self.assertNotIn("File 04 could not be downloaded", self.r.gh.bodies())
        self.assertEqual(self.r.state()["failures"], {"DOWNLOAD": 1})

    def test_lost_issue_numbers_are_reused_and_closed(self):
        self.r.run()
        bot = {"login": "app/github-actions", "is_bot": True}
        self.r.gh.listed = [{"number": 7, "title": "Projects page not updated: the table's columns changed in file 04", "author": bot},
                            {"number": 8, "title": "Some older alert", "author": bot},
                            {"number": 9, "title": "Projects page not updated: the table's columns changed in file 04",
                             "author": {"login": "someone", "is_bot": False}}]
        self.r.edit(columns=["Code", "Project", "Lead", "Topics", "Example tasks", "Max students"])
        self.r.run()
        self.assertEqual(self.r.state()["alerts"]["COLUMNS"]["number"], 7)
        self.assertFalse([a for a in self.r.gh.calls if a[:2] == ("issue", "create") and "website-alert" in a])
        self.r.edit()
        self.r.run()
        closed = {a[2] for a in self.r.gh.calls if a[:2] == ("issue", "close")}
        self.assertEqual(closed, {"7", "8"})                             # never the outsider's issue 9

    def test_record_failure_on_a_button_run_alerts(self):
        self.r.run()
        self.r.edit(sections=alpha("An edit to undo."))
        self.r.run()
        self.r.job.commit_and_push = lambda *a: (_ for _ in ()).throw(SystemExit("push failed"))
        with self.assertRaises(SystemExit):
            self.r.run(action="undo")
        self.assertIn("a coordinator's action may not have been recorded", self.r.gh.bodies())

    def test_undo_after_resume_goes_back(self):
        self.r.run()
        self.r.edit(sections=alpha("Version one."))
        self.r.run()
        self.r.edit(sections=alpha("Version two."))
        self.r.run()
        self.r.run(action="undo")
        self.r.run(action="resume")
        self.assertIn("Version two.", self.r.page())
        res = self.r.run(action="undo")
        self.assertTrue(res["deploy"])
        self.assertIn("Version one.", self.r.page())


class Download(unittest.TestCase):
    """The real download code against a local server that answers like SharePoint, and worse."""

    @classmethod
    def setUpClass(cls):
        cls.r = Repo()
        cls.docx = cls.r.docx.read_bytes()
        docx, state = cls.docx, {"busy": 1}

        class H(http.server.BaseHTTPRequestHandler):
            def log_message(self, *a):
                pass

            def do_GET(self):
                p, cookie = self.path.split("?")[0], self.headers.get("Cookie", "")
                if p == f"/:w:/g/{FAKE_LINK_TOKEN}":                     # like SharePoint: cookie, then the file
                    self.send_response(302)
                    self.send_header("Set-Cookie", "FedAuth=t; Path=/")
                    self.send_header("Location", "/file")
                    self.end_headers()
                elif p == "/file":
                    self.send_response(200 if "FedAuth" in cookie else 401)
                    self.end_headers()
                    self.wfile.write(docx if "FedAuth" in cookie else b"")
                elif p == "/signin":
                    self.send_response(200)
                    self.end_headers()
                    self.wfile.write(b"<html>Sign in</html>")
                elif p == "/damaged":
                    self.send_response(200)
                    self.end_headers()
                    self.wfile.write(b"PK\x03\x04broken")
                elif p == "/busy":
                    state["busy"] -= 1
                    self.send_response(503 if state["busy"] >= 0 else 200)
                    self.send_header("Retry-After", "1")
                    self.end_headers()
                    self.wfile.write(b"" if state["busy"] >= 0 else docx)
                elif p == "/elsewhere":
                    self.send_response(302)
                    self.send_header("Location", "ftp://example.org/file")
                    self.end_headers()
                else:
                    self.send_response(404)
                    self.end_headers()
        cls.srv = http.server.ThreadingHTTPServer(("127.0.0.1", 0), H)
        threading.Thread(target=cls.srv.serve_forever, daemon=True).start()
        cls.base = f"http://127.0.0.1:{cls.srv.server_address[1]}"
        os.environ["JOB_TEST_HTTP"] = "1"

    @classmethod
    def tearDownClass(cls):
        cls.srv.shutdown()
        os.environ.pop("JOB_TEST_HTTP", None)
        cls.r.close()

    def get(self, path):
        os.environ["FILE04_LINK"] = f"  {self.base}{path}?e=AbCdEf  \n"
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            ok = self.r.job.download()
        os.environ.pop("FILE04_LINK")
        return ok, out.getvalue()

    def test_sharepoint_like_with_cookies(self):
        ok, out = self.get(f"/:w:/g/{FAKE_LINK_TOKEN}")
        self.assertTrue(ok)
        self.assertEqual(self.r.job.DOCX.read_bytes(), self.docx)
        masked = [l.split("::add-mask::")[1] for l in out.splitlines() if l.startswith("::add-mask::")]
        self.assertTrue(FAKE_LINK_TOKEN in masked and "AbCdEf" in masked)
        printed = [l for l in out.splitlines() if not l.startswith("::add-mask::")]
        self.assertFalse(any(FAKE_LINK_TOKEN in l or "127.0.0.1" in l for l in printed), printed)

    def test_refusals(self):
        for path, why in (("/file", "401 without cookies"), ("/missing", "404"), ("/signin", "sign-in page with 200"),
                          ("/damaged", "damaged file"), ("/elsewhere", "redirect away from https")):
            ok, out = self.get(path)
            self.assertFalse(ok, why)
            printed = "\n".join(l for l in out.splitlines() if not l.startswith("::add-mask::"))
            self.assertNotIn("127.0.0.1", printed, why)

    def test_retry_after(self):
        ok, out = self.get("/busy")
        self.assertTrue(ok)
        self.assertIn("try 1: HTTP 503", out)

    def test_unusual_zip_is_refused(self):
        z = io.BytesIO()
        import zipfile
        with zipfile.ZipFile(z, "w") as f:
            f.writestr("word/document.xml", "<x/>")
        data = bytearray(z.getvalue())
        cd = data.index(b"PK\x01\x02")
        data[cd + 6:cd + 8] = (80).to_bytes(2, "little")                 # "zip file version 8.0": unsupported
        self.assertFalse(self.r.job.word_file(bytes(data)))

    def test_no_link(self):
        os.environ.pop("FILE04_LINK", None)
        with contextlib.redirect_stdout(io.StringIO()):
            self.assertFalse(self.r.job.download())


class Leaks(unittest.TestCase):
    def setUp(self):
        self.r = Repo()

    def tearDown(self):
        self.r.close()

    def test_safe_refuses_link_like_text(self):
        for text in ("see https://livejohnshopkins-my.sharepoint.com/x", "a 1drv.ms link", "?download=1", f"token {FAKE_LINK_TOKEN}"):
            with self.assertRaises(SystemExit, msg=text):
                self.r.job.safe(text)
        for text in ("Projects page updated: added P5; changed P2", "fingerprint 0123456789abcdef0123456789abcdef",
                     "Run: https://github.com/Global-Macro-Lab/ra/actions/runs/123456789",
                     "Run: https://github.com/FAmodeo/RA-Website-Rehearsal-Throwaway/actions/runs/1"):
            self.r.job.safe(text)

    def test_an_error_carrying_the_link_never_reaches_github(self):
        job = self.r.job
        os.environ.update(ACTION="scheduled", PUBLISH="on")
        os.environ["FILE04_LINK"] = f"https://livejohnshopkins-my.sharepoint.com/:w:/g/{FAKE_LINK_TOKEN}?e=AbCdEf"

        def boom(req, timeout=None):
            raise RuntimeError(f"failed to open {req.full_url}")
        real = job.urllib.request.OpenerDirector.open
        job.urllib.request.OpenerDirector.open = lambda self, req, timeout=None: boom(req)
        try:
            out = io.StringIO()
            with contextlib.redirect_stdout(out):
                self.assertFalse(job.download())
                job.step_download()
                job.step_build()
            os.environ["DEPLOY_RESULT"] = "skipped"
            with contextlib.redirect_stdout(io.StringIO()):
                job.step_record(self.r.gh)
                job.step_record(self.r.gh)                               # second failure: the alert goes out
        finally:
            job.urllib.request.OpenerDirector.open = real
            os.environ.pop("FILE04_LINK")
        printed = [l for l in out.getvalue().splitlines() if not l.startswith("::add-mask::")]
        self.assertFalse(any(FAKE_LINK_TOKEN in l or "sharepoint" in l for l in printed), printed)
        self.assertNotIn(FAKE_LINK_TOKEN, (job.OUT / "result.json").read_text())
        self.assertIn("File 04 could not be downloaded", self.r.gh.bodies())
        self.assertNotIn(FAKE_LINK_TOKEN, self.r.gh.bodies())
        self.assertNotIn("sharepoint", self.r.gh.bodies() + "".join(self.r.log()))


if __name__ == "__main__":
    unittest.main()
