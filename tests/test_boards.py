"""Checks the readers added in December 2026, and the backup: reading the known job boards directly when the open jobs list
doesn't bring them.

    python -m unittest discover tests
"""
import datetime as dt
import json
import os
import re
import sys
import tempfile
import unittest
from unittest import mock

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
sys.path.insert(0, HERE)
import jobfinder as jf  # noqa: E402
from test_robust import Page, answers  # noqa: E402

FRESHER = dict(degree_level="bachelor", graduation_year=2027, experience_years=0)
DAY = jf.today() - dt.timedelta(days=9)
INTERN = "We are looking for a software engineer intern. You will write Python and SQL with our backend team."


def read(kind, slug, reply, text=False):
    """The jobs that a reader makes of reply(url); with `text`, each is opened too."""
    with answers(reply):
        jobs = [jf.sound(j) for j in jf.FETCHERS[kind](slug)]
        for j in jobs if text else ():
            jf.read_text(j)
        return jobs


def hidden(k, v):
    return f'<input type="hidden" id="{k}" value="{jf.html.escape(json.dumps(v))}">'


class Readers(unittest.TestCase):
    def one(self, jobs, **want):
        self.assertEqual(len(jobs), 1)
        self.assertEqual({k: jobs[0].get(k) for k in want}, want)
        self.assertTrue(jobs[0]["url"].startswith("https://"))

    def test_mynexthire(self):
        jobs = read("mynexthire", "acme", lambda url: Page({"reqDetailsBOList": [
            dict(reqId=7, reqTitle="Associate Software Engineer", expMin=0, expMax=2, locationList=[{"office": "Bengaluru"}, {"office": "Pune"}], approvedOn=f"{DAY}T10:00:00", jdDisplay="<p>Write Java.</p>"), {"reqTitle": "No number"}]}))
        self.one(jobs, title="Associate Software Engineer", location="Bengaluru; Pune", posted=DAY, description="Experience: 0 - 2 years\nWrite Java.")
        self.assertEqual(jf.assess(jobs[0]["title"], jobs[0]["description"], FRESHER)["fit"], "Apply")

    def test_zwayam_reads_every_page(self):
        def reply(url):
            if "public.zwayam.com" not in url:
                return Page("<html>", url="https://careers.acme.com/acme/")
            reply.page += 1
            return Page({"data": {"totalCount": 13, "data": [{"_source": dict(jobTitle=f"Engineer {reply.page}-{i}", jobUrl=f"e-{reply.page}-{i}", location="Pune", yrsOfExperience="0-1 years", mediumDescription="Code.")}
                                                             for i in range(10 if reply.page == 1 else 3)]}})
        reply.page = 0
        jobs = read("zwayam", "careers.acme.com", reply)
        self.assertEqual((len(jobs), jobs[0]["url"], jobs[-1]["title"]), (13, "https://careers.acme.com/acme/jobview/e-1-0", "Engineer 2-2"))

    def test_zwayam_gives_the_whole_text_in_another_field(self):
        job = dict(jobTitle="Data Engineer", jobUrl="de-1", location="Pune", role="<p>Build pipelines.</p>", mediumDescription="We need five or mo...", mediumDescriptionWithoutHtml="We need five or more years of experience.")
        reply = lambda url: Page({"data": {"totalCount": 1, "data": [{"_source": job}]}} if "public.zwayam.com" in url else "<html>", url="https://careers.acme.com/acme/")  # noqa: E731
        self.one(read("zwayam", "careers.acme.com", reply), description="Build pipelines.\nWe need five or more years of experience.")

    def test_recruitee_and_gem(self):
        self.one(read("recruitee", "acme", lambda url: Page({"offers": [dict(title="Data Analyst Intern", careers_url="https://acme.recruitee.com/o/data-analyst-intern", published_at=f"{DAY} 08:00:00 UTC",
                                                                            locations=[dict(city="Chennai", country="India")], description="<p>SQL</p>", requirements="<p>Final-year students</p>", company_name="Acme")]})),
                 title="Data Analyst Intern", location="Chennai, India", posted=DAY, description="SQL\nFinal-year students", _company="Acme")
        self.one(read("gem", "acme", lambda url: Page([dict(title="Software Engineer I", absolute_url="https://jobs.gem.com/acme/1", first_published_at=f"{DAY}T00:00:00Z", location={"name": "Bengaluru, India"}, content="<p>Go</p>")])),
                 title="Software Engineer I", location="Bengaluru, India", posted=DAY, description="Go")

    def test_deshaw(self):
        data = {"props": {"pageProps": {"regularJobs": [dict(displayName="Associate", office=[{"name": "Hyderabad"}], data=dict(jobUrl="Associate-1", jobDescription={"description": "<p>Python</p>"}))]}}}
        self.one(read("deshaw", "", lambda url: Page(f'<script id="__NEXT_DATA__" type="application/json">{json.dumps(data)}</script>')), location="Hyderabad, India", description="Python", url="https://www.deshawindia.com/careers/associate-1")

    def test_oracle(self):
        def reply(url):
            if "Details" in url:
                return Page({"items": [dict(ExternalDescriptionStr="<p>Build software.</p>", ExternalQualificationsStr="<p>0-1 years of experience</p>")]})
            self.assertIn("location=India", url)
            n = int(re.search(r"offset=(\d+)", url)[1])
            return Page({"items": [dict(TotalJobsCount=201, requisitionList=[dict(Id=n + i, Title="Graduate Engineer", PostedDate=str(DAY), PrimaryLocation="Pune, Maharashtra, India", secondaryLocations=[{"Name": "Chennai, India"}])
                                                                             for i in range(200 if n == 0 else 1)])]})
        jobs = read("oracle", "acme.fa.em2.oraclecloud.com|CX_1", reply, text=True)
        self.assertEqual((len(jobs), type(jobs)), (201, list))
        self.one(jobs[-1:], title="Graduate Engineer", location="Pune, Maharashtra, India; Chennai, India", posted=DAY, description="Build software.\n0-1 years of experience",
                 url="https://acme.fa.em2.oraclecloud.com/hcmUI/CandidateExperience/en/sites/CX_1/job/200")
        self.assertEqual(read("oracle", "acme.fa.em2.oraclecloud.com|CX_1", lambda url: Page({"items": [dict(TotalJobsCount=0, requisitionList=[])]})), [])

    def test_eightfold_old_and_new(self):
        for new in (True, False):
            def reply(url):
                if url.endswith("/careers"):
                    return Page('{&#34;domain&#34;: &#34;acme.com&#34;}')  # as HSBC's page writes it
                self.assertIn("domain=acme.com", url)
                if ("/pcsx/" in url) != new:
                    return Page({"message": "Not authorized for PCSX"}, 403)
                if "position_details" in url or url.split("?")[0].endswith("/5"):
                    return Page({"data": {"jobDescription": "<p>Python</p>"}} if new else {"job_description": "<p>Python</p>"})
                job = dict(id=5, name="Software Engineer", locations=["Hyderabad, India"], postedTs=dt.datetime(DAY.year, DAY.month, DAY.day, 9).timestamp())
                return Page({"data": {"positions": [job], "count": 1}} if new else {"positions": [job], "count": 1})
            self.one(read("eightfold", "acme.eightfold.ai", reply, text=True), title="Software Engineer", location="Hyderabad, India", description="Python", posted=DAY, url="https://acme.eightfold.ai/careers/job/5")

    PAGE = ('<html><style>.a{color:red}</style><span itemprop="title" data-x="1">Associate Data Engineer</span><meta itemprop="datePosted" content="%s"><span class="jobGeoLocation">Pune, IN </span>'
            '<span class="jobdescription"><p>Know <b>SQL</b></p><p>0-1 years of experience in data work.</p></span><div>Our other pages</div>') % DAY.strftime("%a %b %d 08:00:00 UTC %Y")

    def test_successfactors_reads_the_site_map(self):
        links = "".join(f"<url><loc>https://jobs.acme.com/job/{x}/</loc><lastmod>2026-12-19</lastmod></url>" for x in ("Pune-Associate-Data-Engineer-MH-411001/1443452500", "Oslo-Manager%2C-R&amp;D/1443452600"))
        jobs = read("successfactors", "jobs.acme.com", lambda url: Page(f"<?xml?><urlset>{links}<url><loc>https://jobs.acme.com/go/all/1</loc></url></urlset>" if url.endswith("/sitemap.xml") else self.PAGE))
        self.assertEqual([(j["title"], j["url"]) for j in jobs], [("Oslo Manager, R&D", "https://jobs.acme.com/job/Oslo-Manager%2C-R&D/1443452600/"), ("Pune Associate Data Engineer MH 411001", "https://jobs.acme.com/job/Pune-Associate-Data-Engineer-MH-411001/1443452500/")])
        with answers(lambda url: Page(self.PAGE)):
            jf.read_text(jobs[1])
        self.one(jobs[1:], title="Associate Data Engineer", location="Pune, IN", posted=DAY, description="Know SQL\n0-1 years of experience in data work.")
        self.assertEqual(jf.where_label(jobs[1]["location"], {"Pune": ["pune"]}, {})[0], ["Pune"])

    def test_successfactors_site_maps_with_the_texts(self):  # Colgate, Alstom
        item = ("<item><title>Data Analyst Intern (Mumbai, MH, IN)</title><description><![CDATA[&lt;style&gt;p{margin:0}&lt;/style&gt;&lt;p&gt;Learn &amp;amp; build&lt;/p&gt;]]></description>"
                "<link>https://jobs.acme.com/job/Mumbai-Data-Analyst-Intern-MH/1450419500/</link><g:location>Mumbai, MH, IN</g:location></item>")
        self.one(read("successfactors", "jobs.acme.com", lambda url: Page(f'<rss version="2.0"><channel>{item}</channel></rss>')), title="Data Analyst Intern", location="Mumbai, MH, IN", description="Learn & build", posted=None)

    def test_successfactors_pages_in_many_blocks(self):
        for lang, shown in (("en-US", DAY.strftime("%m/%d/%y")), ("en-GB", DAY.strftime("%d/%m/%Y"))):
            page = (f'<span itemprop="title">Junior Developer</span><div class="jobDisplay"><script>var a = "<div>";</script><div><span class="label">Posting Start Date: </span> <span xml:lang="{lang}" lang="{lang}" class="x">{shown} </span></div>'
                    '<div>You know Java.</div></div><div>Footer</div>')
            j = dict(title="Navi Mumbai Junior Developer MH", location="Navi Mumbai Junior Developer MH", posted=None, description="", _detail=("successfactors", "https://jobs.acme.com/job/x/1"))
            with answers(lambda url: Page(page)):
                jf.read_text(j)
            self.assertEqual((j["posted"], j["location"], j["title"]), (DAY, "Navi Mumbai", "Junior Developer"))
            self.assertIn("You know Java.", j["description"])
            self.assertNotIn("Footer", j["description"])
            self.assertNotIn("var a", j["description"])

    def test_a_successfactors_form_that_nobody_filled_in(self):  # Birlasoft
        form = "<div class='jobDisplay'><p>Apply now »</p><p>Country/Region:</p><p>IN</p><p>Requisition ID:</p><p>42059</p><p>Title:</p><p>Associate Data Scientist</p><p>Description:</p>{}<p>Apply now »</p></div>".replace("'", '"')
        for text, fit in (("<p>Area(s) of responsibility</p><p>.</p>", "Maybe"), ("<p>You know Python and SQL, and you like to learn.</p>", "Apply")):
            j = dict(title="Associate Data Scientist", location="Pune", posted=None, description="", _detail=("successfactors", "https://jobs.acme.com/job/x/1"))
            with answers(lambda url: Page(form.format(text))):
                jf.read_text(j)
            self.assertEqual(jf.assess(j["title"], j["description"], FRESHER)["fit"], fit, j["description"])

    def test_phenom(self):
        def reply(url):
            if url.endswith("/widgets"):
                return Page({"refineSearch": {"totalHits": 1, "data": {"jobs": [dict(jobId="R-1", title="Software Engineer I", multi_location=["Pune, Maharashtra, India"], postedDate=f"{DAY}T00:00:00.000+0000")]}}})
            return Page('<script>phApp.ddo = {"jobDetail": {"data": {"job": {"description": "<p>C++</p>", "jobRequirements": "<p>B.Tech</p>"}}}}; phApp.x = 1;</script>')
        self.one(read("phenom", "careers.acme.com/global/en", reply, text=True), title="Software Engineer I", location="Pune, Maharashtra, India", description="C++\nB.Tech", posted=DAY, url="https://careers.acme.com/global/en/job/R-1")

    def test_a_phenom_site_for_another_region(self):  # Philips lists its jobs in India on /global/en, not on /na/en
        page = lambda url, n: Page({"refineSearch": {"totalHits": n, "data": {"jobs": [dict(jobId="R-1", title="Data Analyst", location="Pune, India")][:n]}}})  # noqa: E731
        asked = []

        def ask(url, body, **k):
            asked.append(body["country"])
            return page(url, int(body["country"] == "global"))
        with mock.patch.object(jf, "post", side_effect=ask):
            self.assertEqual([j["url"] for j in jf.fetch_phenom("careers.acme.com/na/en")], ["https://careers.acme.com/global/en/job/R-1"])
        with mock.patch.object(jf, "post", side_effect=lambda url, body, **k: page(url, 0)):
            self.assertEqual(jf.fetch_phenom("careers.acme.com/na/en"), [])
        self.assertEqual(asked, ["na", "global"])

    def test_a_list_that_says_nothing_is_not_an_empty_one(self):
        for kind, slug, empty in (("oracle", "a.fa.em2.oraclecloud.com|CX_1", {"items": []}), ("eightfold", "a.eightfold.ai", {"data": {}}), ("phenom", "a.com/us/en", {"refineSearch": {"data": {}}}), ("successfactors", "a.com", "<html>Soon</html>")):
            with answers(lambda url: Page(empty)):
                self.assertIsNone(jf.FETCHERS[kind](slug), kind)

    def test_zoho_lists_that_leave_out_the_place(self):
        listed, page = dict(id="12", Posting_Title="Software Developer", Job_Description="<p>Java</p>", Date_Opened=f"{DAY}"), dict(Country1="India", Job_Description="<p>Java</p>")
        with mock.patch.object(jf, "_zoho_record", return_value=page):
            jobs = read("zohorecruit", "careers.acme.com", lambda url: Page(hidden("jobs", [listed]), url="https://careers.acme.com/jobs/Careers"), text=True)
            self.one(jobs, title="Software Developer", location="India", _loc_pending=True, posted=DAY)
            listed.update(City="Chennai", Country="India")
            self.one(read("zohorecruit", "careers.acme.com", lambda url: Page(hidden("jobs", [listed]), url="https://careers.acme.com/jobs/Careers")), location="Chennai, India", _loc_pending=False, _detail=None)

    def test_zoho_lists_that_hold_only_the_first_lines(self):
        whole = "Fresher. " + "You will write SQL queries for our clients. " * 9 + "Only the 2024 batch can apply."
        listed = dict(id="12", Posting_Title="SQL Developer", City="Pune", Country="India", Job_Description=whole[:150] + "...", Date_Opened=f"{DAY}")
        with mock.patch.object(jf, "_zoho_record", return_value=dict(listed, Job_Description=whole)):
            jobs = read("zohorecruit", "acme.zohorecruit.in", lambda url: Page(hidden("jobs", [listed]), url="https://acme.zohorecruit.in/jobs/Careers"), text=True)
        self.one(jobs, description=whole)
        self.one(read("zohorecruit", "acme.zohorecruit.in", lambda url: Page(hidden("jobs", [dict(listed, Job_Description=whole)]), url="https://acme.zohorecruit.in/jobs/Careers")), description=whole, _detail=None)

    def test_zoho_lists_that_leave_out_the_day(self):
        rec = dict(id="1", Posting_Title="Junior Data Engineer", City="Chennai", Country="India")
        with mock.patch.object(jf, "_zoho_record", return_value=dict(rec, Work_Experience="0-1 year", Job_Description="<p>SQL</p>", Date_Opened="2024-05-02")):
            jobs = read("zohorecruit", "acme.zohorecruit.com", lambda url: Page(hidden("jobs", [rec]), url="https://acme.zohorecruit.com/jobs/Careers"), text=True)
        self.one(jobs, posted=dt.date(2024, 5, 2), description="Experience: 0-1 year\nSQL")


class BoardAddresses(unittest.TestCase):
    def test_each_kind_of_link(self):
        for url, board in {
                "https://acme.keka.com/careers/jobdetails/12": "keka:acme", "https://acme.zohorecruit.in/jobs/Careers/123456789012345": "zohorecruit:acme.zohorecruit.in",
                "https://careers.acme.net/jobs/Careers/123456789012345/Tester": "zohorecruit:careers.acme.net",
                "https://acme.wd3.myworkdayjobs.com/en-US/External_Jobs/job/Pune/Analyst_R1": "workday:acme.wd3.myworkdayjobs.com|acme|External_Jobs",
                "https://ebwg.fa.us2.oraclecloud.com/hcmUI/CandidateExperience/en/sites/CX_1/job/20808": "oracle:ebwg.fa.us2.oraclecloud.com|CX_1",
                "https://careers.acme.com/careers/job/563980770570175": "eightfold:careers.acme.com",
                "https://careers.acme.com/ey/job/Noida-Analyst/1450100933/": "successfactors:careers.acme.com",
                "https://careers.acme.com/global/en/job/R4045713": "phenom:careers.acme.com/global/en",
                "https://acme.recruitee.com/o/analyst": "recruitee:acme.recruitee.com", "https://job-boards.greenhouse.io/acme/jobs/1": "greenhouse:acme", "https://jobs.lever.co/acme/1-2": "lever:acme",
                "https://jobs.ashbyhq.com/acme/1": "ashby:acme", "https://jobs.smartrecruiters.com/Acme/1": "smartrecruiters:Acme", "https://apply.workable.com/acme/j/1": "workable:acme",
                "https://apply.workable.com/j/1": "", "https://acme.com/jobs/12": "", "": "", None: ""}.items():
            self.assertEqual(jf.board_of(url), board, url)

    def test_the_boards_that_come_with_the_app_can_be_read(self):
        boards = jf.known_boards(os.path.join(HERE, "no such folder"))
        self.assertGreater(len(boards), 3000)
        self.assertEqual({b.partition(":")[0] for b in boards} - set(jf.BOARD_SYSTEMS.values()), set())
        self.assertEqual(len({b.lower() for b in boards}), len(boards))
        self.assertFalse(set(jf.BOARD_SYSTEMS.values()) - set(jf.FETCHERS) - {"workday"})  # that one has its own reader


class YearsInTheForm(unittest.TestCase):
    def test_the_posting_s_own_words_count(self):
        for exp, text, headed in (("2-3 years", "0–2 years of experience in C++ development", False), ("2 yrs", "Key Requirements:\nExperience: 0-2 years, with Python", False), ("2-4 Yrs", "Experience: 1-4 Years\nC, Linux", False),
                                  ("2-5 years", "You train freshers and interns.", True), ("2-7 Years", "At least one-two years of supporting customers", True), ("3-5 years", "Good Python", True), ("", "Good Python", False)):
            self.assertEqual(jf.with_years(exp, text).startswith(f"Experience: {exp}\n") if exp else jf.with_years(exp, text) != text, headed, text)


class TheBackup(unittest.TestCase):
    CFG = dict(companies={"Ours": {"ats": ["keka:ours"]}}, tech_parks={}, other_offices={}, roles={"Software Engineer": ["software engineer"]}, exclude_title_words=["senior"], cities={"Pune": ["pune"]},
               open_jobs={"known_boards": True, "read_dataset": True})
    BOARDS = {"keka:acme": ["Acme", ""], "keka:beta": ["Beta", ""], "keka:ours": ["Ours", ""], "lever:gamma": ["Gamma", ""]}

    def job(self, n=1, **more):
        return dict(dict(title="Software Engineer Intern", location="Pune, India", url=f"https://acme.keka.com/careers/jobdetails/{n}", apply_url=f"https://acme.keka.com/careers/jobdetails/{n}", posted=DAY, description=INTERN + f" Team {n}.",
                         source="Keka"), **more)

    def read(self, systems=("keka",), opened=None, minutes=1, **readers):
        """(titles found, run log rows, boards read in full, the boards asked)"""
        asked, pick = [], jf.FresherRoles(self.CFG, {b: list(v) for b, v in self.BOARDS.items()})

        def reader(kind):
            def fetch(slug):
                asked.append(f"{kind}:{slug}")
                got = readers.get(slug, [])
                if isinstance(got, Exception):
                    raise got
                return got
            return fetch
        with mock.patch.dict(jf.FETCHERS, {k: reader(k) for k in ("keka", "lever")}):
            rows, full = jf.read_boards(self.CFG, pick, systems, log=lambda *a: None, minutes=minutes, notes=opened)
        self.pick = pick
        return [j["title"] for j in pick.jobs], rows, full, sorted(asked)

    def test_it_reads_the_boards_of_the_systems_it_is_asked_for(self):
        titles, rows, full, asked = self.read(acme=[self.job()], beta=[self.job(9, title="Accountant")])
        self.assertEqual((titles, asked, full), (["Software Engineer Intern"], ["keka:acme", "keka:beta"], {"keka:acme", "keka:beta"}))  # not "ours": that is read with the companies
        self.assertEqual([(r["source"], r["status"], r["matched"], r["note"]) for r in rows], [("Keka", "ok", 1, "2 of 2 job boards read directly")])
        self.assertEqual((self.pick.jobs[0]["via"], self.pick.jobs[0]["board"], self.pick.jobs[0]["company"], self.pick.boards["keka:acme"][1]), ("board:keka", "keka:acme", "Acme", jf.today().isoformat()))

    def test_one_that_refuses_is_not_read(self):
        titles, rows, full, _ = self.read(acme=[self.job()], beta=RuntimeError("HTTP 403"))
        self.assertEqual((titles, full, rows[0]["note"]), (["Software Engineer Intern"], {"keka:acme"}, "1 of 2 job boards read directly"))
        titles, rows, full, _ = self.read(acme=RuntimeError("HTTP 403"), beta=RuntimeError("HTTP 403"))
        self.assertEqual((titles, full, rows[0]["status"], rows[0]["note"]), ([], set(), "error", "RuntimeError: HTTP 403"))

    def test_part_of_a_list_closes_nothing(self):
        titles, _, full, _ = self.read(acme=jf.PartOfAList([self.job()]), beta=[self.job(9, title="Accountant")])
        self.assertEqual((titles, full), (["Software Engineer Intern"], {"keka:beta"}))
        self.assertEqual(self.read()[2], set())  # nor does a board that shows no jobs at all

    def test_a_company_that_was_only_searched_closes_nothing(self):
        titles, rows, full, _ = self.read(acme=jf.SearchResults([self.job()]), beta=[self.job(9, title="Accountant")])
        self.assertEqual((titles, full, rows[0]["note"]), (["Software Engineer Intern"], {"keka:beta"}, "2 of 2 job boards read directly"))

    def test_an_applied_science_intern(self):
        text = "Bachelor's degree in Statistics or Econometrics, or currently pursuing one. You analyse data for our research team."
        cfg = dict(self.CFG, roles={"AI Engineer": ["applied sciences intern"]})
        self.assertTrue(jf.FresherRoles(cfg).add(self.job(title="Applied Sciences INTERN", description=text), "Acme"))

    def test_when_the_time_is_up_the_rest_wait(self):
        titles, rows, full, asked = self.read(minutes=-1, acme=[self.job()])
        self.assertEqual((titles, full, asked, rows[0]["note"]), ([], set(), [], "0 of 2 job boards read directly; 2 wait for the next run"))

    def test_only_roles_for_people_who_start_out(self):
        years = "Build our backend in Python and SQL. Experience with cloud services. You bring 2-5 years of work in software engineering."
        self.assertEqual(self.read(acme=[self.job(title="Software Engineer", description=years)])[0], [])
        self.assertEqual(self.read(acme=[self.job(title="Software Engineer", description=years.replace("2-5", "0-2"))])[0], ["Software Engineer"])
        self.assertEqual(self.read(acme=[self.job(title="Senior Software Engineer")])[0], [])
        self.assertEqual(self.read(acme=[self.job(location="Oslo, Norway")])[0], [])

    def test_an_old_posting_is_opened_only_once(self):
        def opens(j, turns=None):
            opens.n += 1
            j["description"], j["posted"] = INTERN, dt.date(2024, 5, 2)
        opens.n, opened = 0, {}
        for _ in range(2):
            with mock.patch.object(jf, "read_text", side_effect=opens):
                self.assertEqual(self.read(opened=opened, acme=[self.job(posted=None, description="", _detail=("zohorecruit", "https://x.example"))])[0], [])
        self.assertEqual((opens.n, list(opened.values())), (1, [["2024-05-02", jf.today().isoformat()]]))

    def test_one_that_asks_for_years_is_opened_only_once_a_month(self):
        def opens(j, turns=None):
            opened.append(j["url"])
            j["description"] = f"Build our backend in Python and SQL. You bring {'5-8' if '/2' in j['url'] else '0-2'} years of work in software engineering."
        opened, notes = [], {}
        jobs = lambda: [self.job(n, title="Software Engineer", description="", _detail=("oracle", "https://x.example")) for n in (1, 2)]  # noqa: E731
        with mock.patch.object(jf, "read_text", side_effect=opens):
            for _ in range(2):
                self.assertEqual(self.read(opened=notes, acme=jobs())[0], ["Software Engineer"])
            self.assertEqual((sorted(u[-1] for u in opened), list(notes.values())), (["1", "1", "2"], [["", jf.today().isoformat()]]))
        with tempfile.TemporaryDirectory() as folder, mock.patch.object(jf, "read_boards", return_value=([], set())) as boards, mock.patch.object(jf, "read_dataset", return_value=([], [])):
            old, new = ((jf.today() - dt.timedelta(days=n)).isoformat() for n in (31, 29))
            jf._save_json(os.path.join(folder, jf.BOARD_NOTES_FILE), {"https://a.example/1": ["", old], "https://a.example/2": ["", new], "https://a.example/3": ["2024-05-02", new], "https://a.example/4": "odd", "https://a.example/5": ["x", new]})
            jf.read_open_jobs(self.CFG, ["Pune"], lambda t: None, FRESHER, folder, log=lambda *a: None)
            self.assertEqual(sorted(boards.call_args.kwargs["notes"]), ["https://a.example/2", "https://a.example/3"])

    def test_no_more_than_so_many_pages_of_one_board(self):
        def opens(j, turns=None):
            opened.append(j["title"])
            j["description"] = INTERN + j["url"]
        opened = []
        jobs = [self.job(n, title="Software Engineer" + (" Intern" if n > 70 else ""), description="", _detail=("oracle", "https://x.example")) for n in range(80)]
        with mock.patch.object(jf, "read_text", side_effect=opens):
            _, _, full, _ = self.read(acme=jobs)
        self.assertEqual((len(opened), opened[:9], "keka:acme" in full), (jf.BOARD_PAGES, ["Software Engineer Intern"] * 9, False))


class StillOpen(unittest.TestCase):
    """Pages that open for any job number say nothing about the job, so the job system is asked itself."""
    ORACLE, EIGHTFOLD, BAMBOO = "https://acme.fa.em2.oraclecloud.com/hcmUI/CandidateExperience/en/sites/CX_1/job/20808", "https://acme.eightfold.ai/careers/job/563980770570175", "https://acme.bamboohr.com/careers/203"

    def ask(self, url, body, code=200, **job):
        self.job = dict(dict(url=url, apply_url=url), **job)
        with answers(lambda u: Page(body, code, u)):
            return (jf.check_source(self.job) or [None])[0]

    def test_the_job_system_knows(self):
        for url, body, code, want in (
                (self.ORACLE, {"items": [{"Title": "Analyst"}]}, 200, "LIVE"), (self.ORACLE, {"items": []}, 200, "CLOSED"), (self.ORACLE, "<html>", 200, None), (self.ORACLE, "", 503, None),
                (self.EIGHTFOLD, {"data": {"id": 5}}, 200, "LIVE"), (self.EIGHTFOLD, {"error": {"message": "Position not found"}}, 404, "CLOSED"), (self.EIGHTFOLD, "Not Found", 404, None), (self.EIGHTFOLD, "", 403, None),
                ("https://careers.acme.com/careers/job/1234567", "<html>Not here</html>", 404, None),  # another company's own site with the same kind of address
                (self.BAMBOO, {"result": {"jobOpening": {"jobOpeningStatus": "Open"}}}, 200, "LIVE"), (self.BAMBOO, {"type": "not_found"}, 404, "CLOSED"), ("https://acme.example/jobs/1", {}, 200, None)):
            self.assertEqual(self.ask(url, body, code), want, (url, body))
        with answers(lambda u: OSError("no network")):
            self.assertIsNone(jf.check_source(dict(url=self.ORACLE, apply_url=self.ORACLE)))

    def test_a_closed_job_whose_page_still_opens(self):
        lever, smart = "https://jobs.lever.co/acme/29eb882e-9a19-43b7-a935-a5b017ae2518/apply", "https://jobs.smartrecruiters.com/Acme/744000165021209-data-analyst?oga=true"
        green = "https://job-boards.greenhouse.io/acme/jobs/820?gh_jid=820"
        for url, body, code, want in (
                (green, {"id": 820}, 200, "LIVE"), (green, {"status": 404, "error": "Job not found"}, 404, "CLOSED"), (green, {"status": 404, "error": "Board not found"}, 404, None), (green, "", 503, None),
                (lever, {"id": "29eb"}, 200, "LIVE"), (lever, {"ok": False, "error": "Document not found"}, 404, "CLOSED"),
                (smart, {"active": True}, 200, "LIVE"), (smart, {"active": False}, 200, "CLOSED"), (smart, {"message": "gone"}, 404, "CLOSED"), (smart, {"message": "odd"}, 400, None), (smart, {}, 200, None)):
            self.assertEqual(self.ask(url, body, code), want, (url, body))

    def test_keka_is_asked_once_for_all_jobs_of_a_company(self):
        def reply(url):
            asked.append(url)
            return Page([{"id": 12}, {"id": 13}] if "//acme." in url else [], 200, url)
        asked = []
        with mock.patch.dict(jf._keka_lists, clear=True), answers(reply):
            found = [(jf.check_source(dict(url=f"https://{c}.keka.com/careers/jobdetails/{n}")) or [None])[0] for c, n in (("acme", 12), ("acme", 14), ("acme", 13), ("empty", 1))]
        self.assertEqual((found, len(asked)), (["LIVE", "CLOSED", "LIVE", None], 2))  # an empty list is no proof

    def test_a_hidden_message_on_every_page(self):
        def page(job):
            return '<style>.x{display:none}</style><p class="x">We\'re sorry, this job is no longer available.</p><script>phApp.ddo = ' + json.dumps({"jobDetail": {"status": 200, "data": {"job": job} if job else {}}}) + "; phApp.x = {};</script>"
        url = "https://careers.acme.com/na/en/job/R12"
        self.assertEqual((self.ask(url, page({"title": "Analyst"})), self.ask(url, page(None), 410), self.ask(url, page(None))), ("LIVE", "CLOSED", None))
        job = dict(url=url, apply_url=url)
        with answers(lambda u: Page(page({"title": "Analyst"} if "/global/en/" in u else None), 200 if "/global/en/" in u else 410, u)):  # open, but not on the North American site
            self.assertEqual((jf.check_source(job)[0], job["apply_url"]), ("LIVE", "https://careers.acme.com/global/en/job/R12"))

    def test_only_what_people_see_on_a_page_counts(self):
        def check(text, url="https://a.example/1"):
            with answers(lambda u: Page(text, 200, url)):
                return jf.check_link(url)[0]
        for gone in ("Sorry, this position has been filled.", "This job is no longer available", "You can&#39;t view this job because it&#39;s not available at this time", "The posting for this position has already expired",
                     "This <b>job</b> has expired"):
            self.assertEqual((check(f"<h1>Acme</h1><p>{gone}</p>"), check(f'<h1>Analyst</h1><script>words = {{"gone": "{gone}"}}</script>'), check(f'<h1>Analyst</h1><script>words = {{"gone": "{gone}"')), ("CLOSED", "LIVE", "LIVE"), gone)
        self.assertEqual((check('<script>{"isListed":false}</script>', "https://jobs.ashbyhq.com/acme/1/application"), check('<script>{"isListed":true}</script>', "https://jobs.ashbyhq.com/acme/1/application")), ("CLOSED", "LIVE"))
        with answers(lambda u: Page("<h1>Open positions</h1>", 200, "https://ats.rippling.com/acme/jobs?rr_message=job_not_found")):
            self.assertEqual(jf.check_link("https://ats.rippling.com/acme/jobs/2969019c")[0], "CLOSED")

    def test_the_day_oracle_takes_a_job_down(self):
        soon = jf.today() + dt.timedelta(days=3)
        for time, closes in (("18:30", soon + dt.timedelta(days=1)), ("05:00", soon)):  # midnight in India, midnight in New York
            self.assertEqual((self.ask(self.ORACLE, {"items": [{"ExternalPostedEndDate": f"{soon}T{time}:00+00:00"}]}), self.job["closes"]), ("LIVE", closes.isoformat()))
        self.assertEqual(self.ask(self.ORACLE, {"items": [{"ExternalPostedEndDate": f"{jf.today()}T05:00:00+00:00"}]}), "CLOSED")
        for end in (None, "4712-12-31T00:00:00+00:00", "soon"):
            self.assertEqual((self.ask(self.ORACLE, {"items": [{"ExternalPostedEndDate": end}]}), self.job["closes"]), ("LIVE", ""))

    def test_pages_that_send_you_elsewhere(self):
        def check(url, final, text="<h1>Acme</h1>"):
            with answers(lambda u: Page(text, 200, final)):
                return jf.check_link(url)[0]
        self.assertEqual(check("https://apply.workable.com/j/A1", "https://apply.workable.com/oops"), "CLOSED")
        self.assertEqual(check("https://apply.workable.com/j/A1", "https://apply.workable.com/acme/j/A1"), "LIVE")
        self.assertEqual(check("https://acme.applytojob.com/apply/jobs/details/x1", "https://acme.applytojob.com/apply/jobs"), "CLOSED")
        self.assertEqual(check("https://acme.applytojob.com/apply/jobs/details/x1", "https://acme.applytojob.com/apply/jobs/details/x1"), "LIVE")
        ukg, google = "https://recruiting2.ultipro.com/A/JobBoard/1/OpportunityDetail?opportunityId=2", "https://www.google.com/about/careers/applications/jobs/results/964-data-engineer"
        self.assertEqual((check(ukg, ukg), check(ukg, ukg, "<script>new US.Opportunity.CandidateOpportunityDetail({})</script>")), ("CLOSED", "LIVE"))
        self.assertEqual((check(google, google, "<style></style>" * 20000 + "Job not found."), check(google, google)), ("CLOSED", "LIVE"))
        darwin = "https://acme.darwinbox.in/ms/candidate/careers/a6"
        self.assertEqual((check(darwin, darwin, "<noscript>Please enable Javascript!</noscript>"), check("https://a.example/1", "https://a.example/1", "Please enable Javascript! " + "x" * 30000)), ("NOT CHECKED", "LIVE"))


class WhenTheListStops(unittest.TestCase):
    CFG = TheBackup.CFG

    def run_it(self, listed, **opts):
        """read_open_jobs() with the open list answering `listed` = (jobs, rows): (systems read directly, titles found, what was shared)"""
        asked = []

        def boards(cfg, pick, systems, *a, **k):
            asked.extend(systems)
            pick.add(dict(TheBackup.job(self, len(asked), title=f"Software Engineer Intern {len(asked)}"), via="board:keka", board="keka:acme"), "Acme")
            return [dict(feed=s, status="ok") for s in systems], {"keka:acme"}
        with tempfile.TemporaryDirectory() as folder, mock.patch.object(jf, "read_boards", side_effect=boards), mock.patch.object(jf, "known_boards", return_value={}), \
                mock.patch.object(jf, "read_dataset", side_effect=lambda cfg, log, pick, read: (pick.jobs, listed)), mock.patch.object(jf, "read_shared_list", return_value=opts.pop("shared", None)):
            jobs, rows, covered = jf.read_open_jobs(dict(self.CFG, open_jobs=dict(self.CFG["open_jobs"], **opts)), ["Pune"], lambda t, found=None: "Software Engineer", FRESHER, folder, log=lambda *a: None)
            shared, path = None, os.path.join(folder, jf.OPEN_JOBS_FILE)
            if os.path.exists(path):
                with open(path, encoding="utf-8") as f:
                    shared = json.load(f)
        return asked, [j["title"] for j in jobs], shared, covered

    def test_the_job_boards_are_read_instead(self):
        asked, titles, shared, covered = self.run_it([dict(feed="open_jobs", status="error")])
        self.assertEqual(asked, [*jf.ALWAYS_READ, *(k for k in jf.BOARD_SYSTEMS if k not in jf.ALWAYS_READ)])
        self.assertEqual((len(titles), len(shared["jobs"]), covered), (2, 2, ["keka:acme", "keka:acme"]))

    def test_only_those_the_list_did_not_bring(self):
        rest = [k for k in jf.BOARD_SYSTEMS if k not in jf.ALWAYS_READ]
        self.assertEqual(self.run_it([dict(feed=k, status="ok") for k in rest])[0], [*jf.ALWAYS_READ])
        self.assertEqual(self.run_it([dict(feed=k, status="not read" if k == "lever" else "ok") for k in rest])[0], [*jf.ALWAYS_READ, "lever"])

    def test_a_run_that_reads_the_shared_list(self):
        fresh = ([], [dict(feed="shared list", status="ok", jobs_total=0, matched=0, note="")], [*jf.BOARD_SYSTEMS])
        self.assertEqual(self.run_it([], read_dataset=False, url="https://x.example", shared=fresh)[0], [])
        gone = ([], [dict(feed="shared list", status="not read", jobs_total=0, matched=0, note="too old")], [])
        self.assertEqual(self.run_it([], read_dataset=False, url="https://x.example", shared=gone)[0], [*jf.BOARD_SYSTEMS])
        self.assertEqual((gone[1][0]["matched"], gone[1][0]["note"]), (0, "too old; the app read the job boards itself instead"))
        with answers(lambda url: Page("<html>Not here</html>", 404, url)):
            jobs, rows, covered = jf.read_shared_list("https://x.example/list.json")
        self.assertEqual((jobs, rows[0]["status"], rows[0]["note"], covered), ([], "error", "HTTP 404", []))

    def test_without_the_setting_nothing_changes(self):
        self.assertEqual(self.run_it([dict(feed="open_jobs", status="error")], known_boards=False)[0], [])

    def test_a_role_that_left_its_board_has_closed(self):
        job = dict(via="stapply:lever", apply_url="https://jobs.lever.co/acme/1")
        for covered, gone in ((["lever"], True), (["lever:acme"], True), (["lever:other", "keka"], False), ([], False)):
            self.assertEqual(jf.off_the_open_list(job, covered), gone)
        self.assertTrue(jf.off_the_open_list(dict(job, via="board:lever", board="lever:Acme"), ["lever:acme"]))
        self.assertFalse(jf.off_the_open_list(dict(apply_url=job["apply_url"]), ["lever:acme"]))  # from the company's own feed


if __name__ == "__main__":
    unittest.main()
