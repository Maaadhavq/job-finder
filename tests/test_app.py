"""Opens the desktop app on made-up results, damaged files and a lost connection. Needs streamlit, so the website's own run
skips this file.

    python -m unittest discover tests
"""
import importlib.util
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
JOB = dict(company="Acme $5 *x*", title="Data Analyst Intern", city="Pune", cities=["Pune"], where="Pune", role_family="Data / Product Analyst", location="Pune", source="Lever", posted="2026-12-01", first_seen="2026-12-18", date_checked="2026-12-23",
           link_status="LIVE", link_note="", http=200, legit="Verified", legit_note="", fit="Apply", why="internship", exp_text="", degree="", batch="", evidence="", parks="")
RESULTS = dict(ran_at="2026-12-23T07:20", date="2026-12-23", seconds=60, cities=["Pune"], roles=["Data / Product Analyst"], runlog=[dict(company="Acme", source="lever", feed="acme", status="error", jobs_total=0, matched=0, note="ConnectionError: x")],
               jobs=[dict(JOB, url=link, apply_url=link) for link in ("https://a.example/1", "calc.exe", "https://a.example/2")], careers=[], parks=[], boards=[], park_lists=[], programmes=[], fresher_boards=[], profile={}, also={"Bright (Union)": ["UHX"]},
               companies=[dict(company="Nobody Reads", city="Pune", parks="", how="Careers page (open the link)", link="https://n.example/jobs", openings=0, found_via="")],
               checked=[dict(company="Bright (Union)", openings=1209, tech=30, unsure=1, newest=[dict(title="AI [ML] Engineer", city="Pune", link="https://b.example/1", posted="2026-12-20")], note="")])
PROFILE = dict(degree="B.Tech", degree_level="bachelor", graduation_year=2027, graduation_month=5, experience_years=0, college="", weekly_target=10, skip_companies=[])
# Each app runs in a process of its own, in a folder of its own, so nobody's saved files are touched.
RUN = """
import json, requests, sys, webbrowser
from streamlit.testing.v1 import AppTest
def lost(*a, **k): raise requests.ConnectionError("no internet")
requests.Session.request = lost
opened = []; webbrowser.open_new_tab = opened.append
at = AppTest.from_file("app.py", default_timeout=60).run()
says, usual = {}, None
for label in sys.argv[1:]:
    if label[0] == "?":  # a search
        usual = usual or [i.value for i in at.info]
        next(t for t in at.text_input if t.label.startswith("Search company")).set_value(label[1:]).run()
        says[label[1:]] = [i.value for i in at.info if i.value not in usual]
    else:
        next(b for b in at.button if b.label.startswith(label)).click().run()
print("@@" + json.dumps(dict(crash=[e.value for e in at.exception], errors=[e.value for e in at.error], warnings=[w.value for w in at.warning], openings=next((m.value for m in at.metric), None), opened=opened, says=says)))
"""


def start(files, *press):
    folder = tempfile.mkdtemp()
    for name in ("app.py", "jobfinder.py", "config.json"):
        shutil.copy(os.path.join(ROOT, name), folder)
    os.mkdir(os.path.join(folder, "data"))
    for name, content in files.items():
        with open(os.path.join(folder, name), "wb") as f:
            f.write(content if isinstance(content, bytes) else json.dumps(content).encode())
    env = dict(os.environ, PYTHONPATH=folder, PYTHONUTF8="1")
    return folder, subprocess.Popen([sys.executable, "-c", RUN, *press], cwd=folder, env=env, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8")


@unittest.skipUnless(importlib.util.find_spec("streamlit"), "streamlit is not installed")
class TheApp(unittest.TestCase):
    def test_it_opens_and_says_what_is_wrong(self):
        good = {"data/latest_results.json": RESULTS, "profile.json": PROFILE}
        half = json.dumps(RESULTS).encode()[:400]
        apps = dict(good=start(good, "Open the next", "?uhx", "?acme intern", "?nobody", "?zzz"), damaged=start(dict(good, **{"data/latest_results.json": half, "data/applied.json": b"[1"})), ticks=start(dict(good, **{"data/applied.json": b"[1"})), profile=start(dict(good, **{"profile.json": b'{"a" 1}'})),
                    by_hand=start(dict(good, **{"profile.json": dict(PROFILE, graduation_year="May 2027", degree_level="B.Tech", experience_years="0.5", skip_companies="TCS")})), offline=start(good, "Find jobs now"))
        seen = {}
        for name, (folder, app) in apps.items():
            out, err = app.communicate(timeout=120)
            self.assertIn("@@", out, f"{name}: {err[-1500:]}")
            seen[name] = json.loads(out.split("@@")[1])
            shutil.rmtree(folder, ignore_errors=True)
        self.assertEqual({name: s["crash"] for name, s in seen.items() if s["crash"]}, {})
        self.assertEqual({name: s["openings"] for name, s in seen.items() if name != "damaged"}, dict.fromkeys(("good", "ticks", "profile", "by_hand", "offline"), "3"))
        self.assertEqual(seen["good"]["opened"], ["https://a.example/1", "https://a.example/2"])  # never a program on this computer
        says = seen["good"]["says"]
        self.assertEqual(says["acme intern"], [])
        self.assertIn("No company here is called “zzz”", says["zzz"][0])
        self.assertIn("**Bright (Union)** has 1,209 openings in these cities, 30 of them in tech.", says["uhx"][0])
        self.assertIn("- [AI \\[ML\\] Engineer](<https://b.example/1>) · Pune", says["uhx"][0])
        self.assertIn("isn't checked, because Job Finder can't read its job list", says["nobody"][0])
        self.assertIn("[Its careers page](<https://n.example/jobs>)", says["nobody"][0])
        self.assertIn("couldn't be read", seen["damaged"]["warnings"][0])
        self.assertIn("The old file is kept", seen["ticks"]["warnings"][0])
        self.assertIn("profile.json has a mistake near line 1", seen["profile"]["warnings"][0])
        self.assertIn("Check your internet connection", seen["offline"]["errors"][0])


if __name__ == "__main__":
    unittest.main()
