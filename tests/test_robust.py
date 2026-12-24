"""Checks that odd data, broken job sites, damaged files and a lost connection don't stop Job Finder, change a verdict or lose
what was saved.

    python -m unittest discover tests
"""
import collections
import datetime as dt
import gzip
import http.server
import json
import os
import re
import ssl
import sys
import tempfile
import threading
import time
import unittest
from unittest import mock

import requests
from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
import jobfinder as jf  # noqa: E402

FRESHER = dict(degree_level="bachelor", graduation_year=2027, experience_years=0)
VERDICT = dict(A="Apply", S="Stretch", M="Maybe", N="Not eligible")


class Page:
    """An answer from a pretend site."""

    def __init__(self, body, code=200, url="https://a.example/"):
        self.text = body if isinstance(body, str) else json.dumps(body)
        self.status_code, self.url, self.ok, self.headers = code, url, code < 400, {"content-type": "text/html"}

    def json(self):
        return json.loads(self.text)


def answers(reply):
    """No internet: every request gets reply(url). An error in it is raised."""
    def ask(url, *a, **k):
        r = reply(url)
        if isinstance(r, Exception):
            raise r
        return r
    fakes = [mock.patch.object(jf, "get", side_effect=ask), mock.patch.object(jf, "post", side_effect=ask), mock.patch.object(jf.time, "sleep"),
             mock.patch.object(jf, "_send", side_effect=lambda how, url, *a, **k: ask(url))]

    class All:
        def __enter__(self):
            for f in fakes:
                f.start()

        def __exit__(self, *e):
            for f in fakes:
                f.stop()
    return All()


def known(section):
    with open(os.path.join(HERE, "known_answers.txt"), encoding="utf-8") as f:
        part = f.read().split(f"[{section}]\n")[1].split("\n\n[")[0]
    return [line.replace("\\t", "\t").rsplit(" => ", 1) for line in part.strip().split("\n")]


class KnownAnswers(unittest.TestCase):
    def setUp(self):
        day = mock.patch.object(jf, "today", return_value=dt.date(2026, 12, 23))
        day.start()
        self.addCleanup(day.stop)

    def wrong(self, rows, verdict):
        return [(text, got["fit"], got["why"]) for text, want in rows for got in [verdict(text)] if got["fit"] not in [VERDICT[w] for w in want]]

    def test_lines(self):
        for where in ("Requirements\n{}", "{}", "Requirements\n- Good communication\n- {}\n- Team player"):
            self.assertEqual(self.wrong(known("a line of a posting"), lambda t: jf.assess("Software Engineer", where.format(t), FRESHER)), [])

    def test_titles(self):
        self.assertEqual(self.wrong(known("a title"), lambda t: jf.assess(t, "We build software for shops. You will write code with the team.", FRESHER)), [])

    def test_places(self):
        with open(os.path.join(os.path.dirname(HERE), "config.json"), encoding="utf-8") as f:
            cfg = json.load(f)
        for place, want in known("a place"):
            hit, label = jf.where_label(place, cfg["cities"], cfg)
            self.assertEqual(", ".join(sorted(hit)) or label or "-", want, place)


class HarmlessChanges(unittest.TestCase):
    """The same posting with other spaces, quotes or dashes has the same verdict."""
    POSTINGS = ["About us\nWe have been in business for 20 years.\nRequirements\n- 0-1 years of experience in Python\n- Bachelor's degree in CS",
                "What you'll need\n- Minimum of 3 years' experience with Java\n- A Bachelor's or Master's degree\nNice to have\n- 5+ years in fintech",
                "Eligibility\nB.E / B.Tech, 2026 and 2027 pass outs\nDuration: 6 months\nStipend: 20,000 a month",
                "Qualifications\nExperience: 1 - 2 years\nMaster's degree preferred\nWe're an equal opportunity employer",
                "Who can apply\nStudents pursuing a PhD in machine learning\nInternship of 3 - 6 months"]
    CHANGES = {"hard spaces": lambda s: s.replace(" ", "\xa0"), "Windows line ends": lambda s: s.replace("\n", "\r\n"), "blank lines": lambda s: s.replace("\n", "\n\n"),
               "double spaces": lambda s: s.replace(" ", "  "), "spaces around lines": lambda s: s.replace("\n", "  \n  "), "curly quotes": lambda s: s.replace("'", "\u2019"),
               "long dashes": lambda s: re.sub(r"(?<=\d)\s*-\s*(?=\d)", " \u2013 ", s), "a long introduction": lambda s: "We help people everywhere do better work. " * 40 + "\n" + s,
               "web page codes": lambda s: jf.strip_html(s.replace("'", "&#39;").replace("\n", "<br>"))}

    def test_the_verdict_stays(self):
        for text in self.POSTINGS:
            want = jf.assess("Data Analyst", text, FRESHER)["fit"]
            self.assertEqual({name: jf.assess("Data Analyst", change(text), FRESHER)["fit"] for name, change in self.CHANGES.items()}, dict.fromkeys(self.CHANGES, want), text)

    def test_no_text_takes_long_to_read(self):
        started = time.monotonic()
        for text in ("1 year" + " " * 20000 + "of experience", "1" + " " * 20000 + "years", "A. " * 7000, "B.E. " * 4000, "6 months " * 2200, "<" * 20000, "minimum" + " " * 20000 + "2 years"):
            jf.assess("Software Engineer", text, FRESHER)
            jf.brief(jf.strip_html(text))
        self.assertLess(time.monotonic() - started, 6)  # one of these alone used to take 13 seconds


class OddData(unittest.TestCase):
    def job(self, **changes):
        return jf.sound(dict(dict(title="Analyst", location="Pune", url="https://a.example/1", apply_url="https://a.example/1", posted=None, description="Text"), **changes))

    def test_what_a_posting_must_have(self):
        self.assertIsNone(self.job(title=None))
        self.assertIsNone(self.job(title=["Analyst"]))
        self.assertIsNone(self.job(title="\u200b \u202e"))
        self.assertIsNone(self.job(url="", apply_url="javascript:alert(1)"))
        self.assertIsNone(jf.sound("a text"))

    def test_odd_values_are_put_right(self):
        j = self.job(title=" Data\n\tAnalyst \x07", location=5, apply_url=None, url="HTTPS://A.example/a b?q=<x>", description={"a": 1}, posted="soon")
        self.assertEqual((j["title"], j["location"], j["url"], j["description"], j["posted"]), ("Data Analyst", "5", "HTTPS://A.example/a%20b?q=%3Cx%3E", "", None))
        self.assertEqual(j["apply_url"], j["url"])
        self.assertEqual(self.job(posted=dt.date(2999, 1, 1))["posted"], jf.today())

    def test_only_web_addresses_are_links(self):
        for bad in ("calc.exe", "file:///C:/Windows/notepad.exe", "C:\\Windows\\notepad.exe", "data:text/html,x", "//a.example/1", "https://", "https://user@evil.example/", "http://localhost", None, 7, "https://a.example/" + "a" * 3000):
            self.assertEqual(jf.as_link(bad), "", bad)
        self.assertEqual(jf.as_link(" https://a.example/jobs?id=1&x=%20 "), "https://a.example/jobs?id=1&x=%20")

    def test_odd_dates(self):
        for odd in ("2026-13-45", 1e30, -5e15, float("nan"), True, [], "Posted 99999999999 Days Ago", "0001-01-01"):
            self.assertIsNone(jf.parse_date(odd), odd)

    def test_one_bad_posting_costs_only_itself(self):
        jobs = {"jobs": [None, 5, {"title": "Analyst", "location": "Pune", "absolute_url": "https://a.example/1"}, dict(title="Analyst", location=dict(name="Pune"), absolute_url="https://a.example/2")]}
        with answers(lambda url: Page(jobs)):
            self.assertEqual([j and j["url"] for j in jf.fetch_greenhouse("a")], [None, None, None, "https://a.example/2"])


class IsItStillOpen(unittest.TestCase):
    """Only a job list that was read to its end, or the job's own page, can say that a job has closed."""
    EMPTY = {"greenhouse": {"jobs": []}, "lever": [], "ashby": {"jobs": []}, "workable": {"jobs": []}, "keka": [], "freshteam": '<link href="https://assets.freshteam.com/production/a.css">No jobs found',
             "zohorecruit": '<input type="hidden" id="jobs" value="[]">', "darwinbox": {"message": {"jobs": [], "jobscount": 0}, "status": "success", "data": []},
             "mynexthire": {"reqDetailsBOList": []}, "recruitee": {"offers": []}, "gem": [], "oracle": {"items": [{"TotalJobsCount": 0, "requisitionList": []}]}, "eightfold": {"data": {"positions": [], "count": 0}},
             "phenom": {"refineSearch": {"totalHits": 0, "data": {"jobs": []}}}, "successfactors": "<?xml version='1.0'?><urlset></urlset>",
             "deshaw": '<script id="__NEXT_DATA__" type="application/json">{"props": {"pageProps": {"regularJobs": []}}}</script>'}
    SLUGS = {"oracle": "a.example|CX_1", "phenom": "a.example/us/en"}  # "acme" for the others

    def test_an_odd_answer_is_not_an_empty_list(self):
        for kind in jf.FULL_FEEDS:
            for body, code in (("{}", 200), ("null", 200), ("5", 200), ('"sorry"', 200), ('{"error": "later"}', 200), ("<h1>Back soon</h1>", 200), ('{"jobs": [{"ti', 200), ("", 200), ("no", 401), ("no", 403), ("no", 404), ("slow down", 429), ("oops", 503)):
                with answers(lambda url: Page(body, code, url)):
                    try:
                        jobs = jf.FETCHERS[kind](self.SLUGS.get(kind, "acme"))
                    except Exception:
                        continue
                self.assertTrue(jobs is None or isinstance(jobs, jf.PartOfAList), f"{kind} read {body!r} ({code}) as a job list")

    def test_an_empty_list_is_one(self):
        for kind, body in self.EMPTY.items():
            with answers(lambda url: Page(body, 200, url)):
                self.assertEqual(jf.FETCHERS[kind](self.SLUGS.get(kind, "acme")), [], kind)

    def test_a_refusal_is_not_a_missing_board(self):
        for code in (401, 403, 429, 500, 503):
            with self.assertRaises(RuntimeError):
                jf._no_board(Page("", code))
        self.assertIsNone(jf._no_board(Page("", 404)))

    def test_a_list_that_breaks_off_is_only_a_part(self):
        def page(n):
            return {"totalFound": 150, "content": [dict(id=f"{n}-{i}", name="Engineer", location=dict(city="Pune")) for i in range(100 if n == 0 else 50)]}
        for second, whole in ((Page(page(1)), True), (Page("", 503), False), (Page("null"), False), (requests.ConnectionError("lost"), False)):
            with answers(lambda url: Page(page(0)) if "offset=0" in url else second):
                jobs = jf.fetch_smartrecruiters("a")
            self.assertEqual((len(jobs), isinstance(jobs, jf.PartOfAList)), (150, False) if whole else (100, True))

    def test_a_site_with_a_problem_says_nothing_about_the_job(self):
        def status(reply):
            with answers(lambda url: reply):
                return jf.check_link("https://a.example/1")[0]
        self.assertEqual([status(r) for r in (Page("", 500), Page("", 503), requests.ConnectionError("x"), requests.TooManyRedirects("x"))], ["UNREACHABLE"] * 4)
        for body, want in (("<h1>Back soon</h1>", "UNREACHABLE"), ("null", "UNREACHABLE"), ("[1]", "UNREACHABLE"), ('{"jobPostingInfo": {"title": "A"}}', "LIVE"), ('{"jobPostingInfo": null}', "CLOSED")):
            with answers(lambda url: Page(body)):
                self.assertEqual(jf.check_workday({"wd_detail": "https://a.wd1.myworkdayjobs.com/wday/cxs/a/x/job/1", "url": ""})[0], want, body)


class LostConnection(unittest.TestCase):
    KINDS = ("greenhouse", "lever", "ashby", "workable")
    CFG = dict(profile=FRESHER, companies={f"Co {n}": {"ats": [f"{kind}:co{n}"]} for n, kind in enumerate(KINDS)}, tech_parks={}, other_offices={}, fresher_programmes=[], exclude_title_words=[],
               roles={"Software Engineer": ["software engineer"]}, cities={"Pune": ["pune"]})

    def reply(self, url):
        n = re.search(r"co(\d)", url)[1]
        link = f"https://jobs.example/co{n}/1"
        if url == link:
            return Page("<h1>Software Engineer Intern</h1> Apply now", url=url)
        job = dict(id=1, title="Software Engineer Intern", text="Software Engineer Intern", location="Pune", categories=dict(location="Pune"), city="Pune", content="For students", description="For students",
                   absolute_url=link, hostedUrl=link, jobUrl=link, url=link)
        if "greenhouse" in url:
            job["location"] = dict(name="Pune")
        return Page([job] if "lever" in url else job if url.endswith("/1") else {"jobs": [job]})

    def run_now(self, folder, reply):
        with answers(reply):
            return {j["company"]: j["link_status"] for j in jf.run_search(self.CFG, probe=False, data_dir=folder, log=lambda *a: None)["jobs"]}

    def saved(self, folder):
        return {n: jf._load_json(os.path.join(folder, n)) for n in ("latest_results.json", "jobfinder_cache.json")}

    def test_a_search_without_internet_keeps_the_last_openings(self):
        with tempfile.TemporaryDirectory() as folder:
            self.assertEqual(self.run_now(folder, self.reply), dict.fromkeys(self.CFG["companies"], "LIVE"))
            before = self.saved(folder)
            with self.assertRaises(jf.NoInternet) as e:
                self.run_now(folder, lambda url: requests.ConnectionError("getaddrinfo failed"))
            self.assertIn("Check your internet connection", str(e.exception))
            self.assertIn("are kept", str(e.exception))
            self.assertEqual(self.saved(folder), before)

    def test_openings_stay_when_the_connection_is_lost_half_way(self):
        with tempfile.TemporaryDirectory() as folder:
            self.run_now(folder, self.reply)
            lost = self.run_now(folder, lambda url: self.reply(url) if "api.lever.co" in url else requests.ConnectionError("lost"))
            self.assertEqual(lost, {"Co 0": "LIKELY LIVE", "Co 1": "LIVE (in feed)", "Co 2": "LIKELY LIVE", "Co 3": "LIKELY LIVE"})
            self.assertEqual(self.run_now(folder, self.reply), dict.fromkeys(self.CFG["companies"], "LIVE"))
            with mock.patch.object(jf, "today", return_value=jf.today() + dt.timedelta(days=8)):  # not confirmed for over a week
                self.assertEqual(self.run_now(folder, lambda url: self.reply(url) if "api.lever.co" in url else requests.ConnectionError("lost")), {"Co 1": "LIVE (in feed)"})

    def test_a_posting_that_fails_once_is_opened_again(self):
        tries, job = collections.Counter(), dict(id=1, title="Software Engineer", location=dict(name="Pune"), absolute_url="https://boards.greenhouse.io/co0/jobs/1")

        def reply(url):
            tries[url] += 1
            if "/jobs/1" in url and "api" in url:
                return requests.Timeout("busy") if tries[url] == 1 else Page(dict(job, content="Freshers can apply. Python and SQL."), url=url)
            return Page("<h1>Software Engineer</h1> Apply now", url=url) if "/jobs/1" in url else Page({"jobs": [job]}, url=url)
        with tempfile.TemporaryDirectory() as folder, answers(reply):
            jobs = jf.run_search(dict(self.CFG, companies={"Co 0": {"ats": ["greenhouse:co0"]}}), probe=False, data_dir=folder, log=lambda *a: None)["jobs"]
        self.assertEqual([j["fit"] for j in jobs], ["Apply"])

    def test_a_company_whose_job_board_is_gone(self):
        """ServiceNow left its board for another system: "Live job feed, 0 openings" would be wrong."""
        cfg = dict(self.CFG, other_offices={"Pune": list(self.CFG["companies"])}, companies=dict(self.CFG["companies"], **{"Co 0": {"ats": ["greenhouse:co0"], "careers": "https://co0.example/careers"}}))
        with tempfile.TemporaryDirectory() as folder, answers(lambda url: Page({"error": "Board not found"}, 404, url) if "co0" in url or "co2" in url else self.reply(url)):
            rows = jf.run_search(cfg, probe=False, data_dir=folder, log=lambda *a: None)["companies"]
        self.assertEqual({r["company"]: r["how"].split(" (")[0] for r in rows}, {"Co 0": "Careers page", "Co 1": "Live job feed", "Co 2": "LinkedIn search", "Co 3": "Live job feed"})

    def test_a_refused_name_is_tried_again_if_it_had_a_board(self):
        cfg = dict(self.CFG, probe=["known", "new"])
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, "probe_cache.json")
            jf._save_json(path, {"known": {"checked": jf.today().isoformat(), "found": ["lever"]}})
            with answers(lambda url: Page("", 403) if "known" in url or "new" in url else self.reply(url)):
                jf.run_search(cfg, data_dir=folder, log=lambda *a: None)
            found = {k: v["found"] for k, v in jf._load_json(path).items()}
        self.assertEqual(found, {"known": ["lever"], "new": []})


class SlowSites(unittest.TestCase):
    """A small site on this computer that answers in the worst ways."""
    LONG, callers = json.dumps({"a": "Python and SQL. " * 9000}), []

    @classmethod
    def setUpClass(cls):
        class Site(http.server.BaseHTTPRequestHandler):
            protocol_version = "HTTP/1.1"

            def do_GET(self):
                body = {"/ok": b'{"a": 1}', "/packed": gzip.compress(cls.LONG.encode())}.get(self.path)
                self.close_connection = body is None
                try:
                    if self.path == "/drip-top":
                        for c in "HTTP/1.1 200 OK\r\nX-Long: " + "a" * 200:
                            self.wfile.write(c.encode())
                            cls.stop.wait(0.05)
                        return
                    self.send_response(200)
                    if body:
                        cls.callers.append(self.client_address)
                        self.send_header("Content-Length", str(len(body)))
                        self.send_header("Content-Encoding", "gzip" if self.path == "/packed" else "identity")
                    self.end_headers()
                    for piece in (body[:5], body[5:12], body[12:]) if body else ():  # the first pieces of a packed answer hold no text yet
                        self.wfile.write(piece)
                        cls.stop.wait(0.01)
                    while self.path in ("/drip", "/endless") and not cls.stop.is_set():
                        self.wfile.write(b"a" * (1 if self.path == "/drip" else 65536))
                        cls.stop.wait(0.05 if self.path == "/drip" else 0)
                except OSError:  # the other side has hung up
                    pass

            def log_message(self, *a):
                pass
        cls.stop, cls.server = threading.Event(), http.server.ThreadingHTTPServer(("127.0.0.1", 0), Site)
        cls.server.handle_error = lambda *a: None  # the other side has hung up
        threading.Thread(target=cls.server.serve_forever, daemon=True).start()

    @classmethod
    def tearDownClass(cls):
        cls.stop.set()
        cls.server.shutdown()
        cls.server.server_close()

    def setUp(self):
        self.addCleanup(jf._silent.clear)

    def ask(self, page, first=None, **limits):
        with mock.patch.multiple(jf, **dict(dict(ANSWER_SECONDS=0.5, ANSWER_BYTES=1_000_000, TOP_SECONDS=0.5), **limits)):
            started = time.monotonic()
            try:
                return jf._send(jf.session.get, f"http://127.0.0.1:{self.server.server_port}{page}", first=first)
            finally:
                self.assertLess(time.monotonic() - started, 5)

    def test_a_normal_answer(self):
        self.assertEqual(self.ask("/ok").json(), {"a": 1})

    def test_packed_answers_over_one_connection(self):
        """The newest urllib3, which GitHub installs, refuses some ways of reading a packed answer that older ones allow."""
        self.callers.clear()
        for page, text in (("/packed", self.LONG), ("/ok", '{"a": 1}')) * 2:
            self.assertEqual(self.ask(page).text, text)
        self.assertEqual((len(self.callers), len(set(self.callers))), (4, 1))
        part = self.ask("/packed", first=1000).text
        self.assertTrue(len(part) >= 1000 and self.LONG.startswith(part))

    def test_an_answer_that_never_ends_is_cut_off(self):
        for page in ("/drip", "/endless"):
            with self.assertRaises(jf.TooMuch):
                self.ask(page)
        with self.assertRaises(requests.ConnectionError):
            self.ask("/drip-top")

    def test_a_silent_site_is_tried_once_in_a_while(self):
        ask = mock.Mock(side_effect=requests.ConnectTimeout("no answer"))

        def send(now, url="https://quiet.example/1"):
            with mock.patch.object(jf.time, "monotonic", return_value=now), self.assertRaises(requests.ConnectionError):
                jf._send(ask, url)
            return ask.call_count
        self.assertEqual([send(n) for n in range(6)], [1, 2, 3, 4, 5, 6])  # seconds 0 to 5: tried each time
        self.assertEqual([send(n) for n in (61, 64)], [6, 6])  # silent for a minute: one try a minute is enough
        self.assertEqual([send(n) for n in (66, 67, 90, 125)], [7, 7, 7, 7])
        self.assertEqual(send(125, "https://other.example/1"), 8)
        self.assertEqual(send(127), 9)


class SafeConnections(unittest.TestCase):
    """The list of trusted certificates is read once for all sites, and every site's certificate is still checked."""

    @staticmethod
    def site(adapter, url):
        verify = requests.Session().merge_environment_settings(url, {}, None, None, None)["verify"]  # True, or the network's own list
        pool = adapter.poolmanager.connection_from_url(url)
        adapter.cert_verify(pool, url, verify, None)
        return pool

    def test_every_site_is_checked_against_one_list(self):
        with mock.patch.dict(os.environ):
            os.environ.pop("REQUESTS_CA_BUNDLE", None)
            os.environ.pop("CURL_CA_BUNDLE", None)
            adapter = jf._Adapter()
            one, two = self.site(adapter, "https://a.example/"), self.site(adapter, "https://b.example/")
        trusted = one.conn_kw["ssl_context"]
        self.assertIs(trusted, two.conn_kw["ssl_context"])
        self.assertEqual((trusted.verify_mode, trusted.check_hostname), (ssl.CERT_REQUIRED, True))
        self.assertGreater(len(trusted.get_ca_certs()), 50)
        self.assertEqual((one.cert_reqs, two.cert_reqs), ("CERT_REQUIRED", "CERT_REQUIRED"))

    def test_a_network_with_its_own_list_keeps_it(self):
        with mock.patch.dict(os.environ, REQUESTS_CA_BUNDLE=requests.certs.where()):
            pool = self.site(jf._Adapter(), "https://a.example/")
        self.assertNotIn("ssl_context", pool.conn_kw)
        self.assertEqual(pool.cert_reqs, "CERT_REQUIRED")
        self.assertEqual(pool.ca_certs, requests.certs.where())


class SavedFiles(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = folder.name

    def write(self, name, data):
        path = os.path.join(self.folder, name)
        with open(path, "wb") as f:
            f.write(data if isinstance(data, bytes) else json.dumps(data).encode())
        return path

    def test_a_save_that_is_cut_short_leaves_the_old_file(self):
        path = self.write("a.json", {"old": 1})

        def half(data, f, **how):
            f.write('{"new": [1, 2')
            raise OSError(28, "No space left on device")
        with mock.patch.object(jf.json, "dump", side_effect=half), self.assertRaises(OSError):
            jf._save_json(path, {"new": [1, 2, 3]})
        self.assertEqual((jf._read_json(path, {}), os.listdir(self.folder)), ({"old": 1}, ["a.json"]))

    def test_files_from_other_programs_can_be_read(self):
        for data in (b"\xef\xbb\xbf" + '{"a": "\u20b9"}'.encode(), '{"a": "\u20b9"}'.encode("utf-16")):
            self.assertEqual(jf._read_json(self.write("a.json", data), {}), {"a": "\u20b9"})

    def test_a_damaged_file_counts_as_none(self):
        for data in (b"", b"\0" * 500, b'{"a": [1, 2', b"[1, 2]", b"null", b"[" * 100_000):
            self.assertEqual(jf._read_json(self.write("a.json", data), {}), {}, data[:20])

    def test_a_damaged_list_of_applied_jobs_is_kept_aside(self):
        self.write("applied.json", b'{"https://a.example/1": {"applied": tr')
        self.assertEqual(jf.load_applied(self.folder), {})
        kept, = os.listdir(self.folder)
        self.assertTrue(kept.startswith("applied-damaged-"))
        jf.save_applied({"https://a.example/2": {"applied": True}}, self.folder)
        self.assertEqual(jf.load_applied(self.folder), {"https://a.example/2": {"applied": True}})
        self.assertIn(kept, os.listdir(self.folder))

    def test_results_that_cannot_be_used(self):
        good = dict(ran_at="2026-12-23T07:20", date="2026-12-23", seconds=60, cities=["Pune"], roles=["Data Analyst"], jobs=[], runlog=[], careers=[], parks=[], boards=[])
        self.write("latest_results.json", good)
        self.assertEqual(jf.load_latest(self.folder), good)
        for data in (json.dumps(good).encode()[:90], dict(good, jobs=None), dict(good, jobs=[1]), dict(good, cities="Pune"), {}):
            self.write("latest_results.json", data)
            self.assertIsNone(jf.load_latest(self.folder), data)

    def test_a_mistake_in_the_settings_is_explained(self):
        good = dict(cities={"Pune": ["pune"]}, roles={"Data Analyst": ["data analyst"]}, exclude_title_words=[], companies={"Acme": {"ats": ["lever:acme"]}})
        with mock.patch.object(jf, "PROFILE_PATH", os.path.join(self.folder, "none.json")):
            self.assertEqual(jf.load_config(self.write("config.json", good))["cities"], good["cities"])
            for data, says in ((b'{\n"cities": {\n"Pune": ["pune"]\n"Delhi": []}}', "near line 4"), (dict(good, companies={"Acme": {"ats": "lever:acme"}}), "companies > Acme > ats should be a list inside [ ]"),
                               (dict(good, cities=["Pune"]), "cities should be names and values inside { }"), ({k: v for k, v in good.items() if k != "roles"}, 'has no "roles"'), (b"[]", "isn't in the form it came in")):
                with self.assertRaises(jf.BadFile) as e:
                    jf.load_config(self.write("config.json", data))
                self.assertIn(says, str(e.exception))
        with mock.patch.object(jf, "PROFILE_PATH", self.write("profile.json", b'{"degree": "B.Tech" "college": ""}')):
            cfg = jf.load_config(self.write("config.json", good))  # the example profile stands in
        self.assertIn("near line 1", cfg["_profile_problem"])

    def test_a_profile_written_by_hand(self):
        p = jf.sound_profile(dict(degree="B.Tech", degree_level="B.Tech", graduation_year="May 2027", graduation_month="May", experience_years="0.5", weekly_target=0, skip_companies="TCS, Infosys", college=None))
        self.assertEqual(p, dict(degree="B.Tech", degree_level="bachelor", graduation_year=2027, graduation_month=0, experience_years=0.5, weekly_target=10, skip_companies=["TCS", "Infosys"], college=""))
        self.assertEqual([jf.sound_profile({"degree_level": d})["degree_level"] for d in ("Master of Science", "M.Tech", "Ph.D", "phd", None, 5)], ["master", "master", "phd", "phd", "bachelor", "bachelor"])

    def test_a_run_goes_on_with_damaged_files(self):
        lost = LostConnection()
        for data in (b"", b"[1]", b'{"https://jobs.example/co0/1": {"title": 5}, "x": null, "y": {"company": []}}'):
            for name in ("jobfinder_cache.json", "probe_cache.json", "first_seen.json", "workday_read.json", "programme_watch.json"):
                self.write(name, data)
            self.assertEqual(lost.run_now(self.folder, lost.reply), dict.fromkeys(lost.CFG["companies"], "LIVE"))


class TheExcelFile(unittest.TestCase):
    def test_odd_texts_do_not_spoil_it(self):
        odd = ["=HYPERLINK(\"http://evil.example\")", "bell \x07 and \ufffe\uffff", "half \ud83d an emoji", "\u202etxt.exe", "a" * 40000]
        jobs = [dict(company=t, title=t, city="Pune", cities=["Pune"], role_family="Data Analyst", location=t, url="https://a.example/1", apply_url="https://a.example/1", source=t, posted=None, first_seen="2026-12-01",
                     link_status="LIVE", link_note=t, legit="Verified", legit_note=t, fit="Apply", why=t, exp_text=t, degree=None, batch=2027, evidence=[1], parks=None) for t in odd]
        result = dict(ran_at="2026-12-23T07:20", date="2026-12-23", seconds=60, cities=["Pune"], roles=["Data Analyst"], jobs=jobs, runlog=[], careers=[], parks=[], boards=[], companies=[], park_lists=[], programmes=[], fresher_boards=[], profile=FRESHER)
        with tempfile.TemporaryDirectory() as folder:
            path = jf.write_xlsx(os.path.join(folder, "a.xlsx"), result)
            book = load_workbook(path)
            rows = list(book["Openings"].iter_rows(min_row=2))
            book.close()
        self.assertEqual(len(rows), len(odd))
        self.assertNotIn("f", {c.data_type for row in rows for c in row if str(c.value).startswith("=HYPERLINK(\"http://evil")})


class PlainNotes(unittest.TestCase):
    def test_errors_in_plain_words(self):
        for note, says in (("ConnectionError: HTTPSConnectionPool(host='a')", "Couldn't connect to the job site"), ("ReadTimeout: HTTPSConnectionPool", "The job site took too long to answer"), ("RuntimeError: HTTP 403", "The job site turns away automated checks"),
                           ("TooMuch: stopped after 80 MB", "The job site sent far more than a job list ever is"), ("TooManyRedirects: Exceeded 30 redirects.", "Couldn't read the job site"), ("JSONDecodeError: Expecting value", "Couldn't read the job site"),
                           ("2 postings couldn't be read", "2 postings couldn't be read"), ("auto-detected", "auto-detected"), (None, "")):
            self.assertEqual(jf.plain_note(note), says)


if __name__ == "__main__":
    unittest.main()
