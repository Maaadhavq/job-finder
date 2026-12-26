"""Checks that no company goes missing without a word: the reader for companies' own careers sites, a company's other names, what
was checked of each, and what a search for a company says when it shows nothing.

    python -m unittest discover tests
"""
import datetime as dt
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from unittest import mock

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path[:0] = [HERE, os.path.join(os.path.dirname(HERE), "web"), os.path.dirname(HERE)]
import build_site  # noqa: E402
import jobfinder as jf  # noqa: E402
from test_robust import FRESHER, Page, answers  # noqa: E402

SITE, OPEN = "https://careers.acme.example", "User-agent: *\nDisallow: /admin\n"
TEXT = "You will build tools in Python and SQL with our data team, test them, and write down how they work. " * 6


# a company's name, a search, and how well the search means it: see jf.meant()
SEARCHES = (("Johnson & Johnson", "johnson and johnson", 0), ("Johnson & Johnson", "Johnson&Johnson", 0), ("Johnson & Johnson", "johnson", 1), ("S&P Global", "s&p", 1), ("S&P Global", "s and p global", 0),
            ("Moody's", "moodys", 0), ("Optum (UnitedHealth Group)", "united health", 1), ("Optum (UnitedHealth Group)", "UNITEDHEALTH GROUP", 0), ("AT&T", "at&t", 0), ("Hyatt", "at&t", None), ("Data Patterns", "at&t", None),
            ("sarasanalytics", "asana", None), ("Steel On Call Services (India)", "airbnb india", None), ("Airbnb", "airbnb india", 3), ("Tata Motors", "motors", 2), ("Nestlé", "nestle", 0), ("X", "x", 0), ("Xome", "x", None),
            ("Acme", "", None), ("Acme", "&", None), ("Acme (formerly Zenith Labs)", "zenith", 1), ("Air India", "india", 2), ("Ernst & Young", "ernst young", 0), ("Procter & Gamble", "procter  gamble", 0),
            ("go-yubi", "yubi", 2), ("Coca-Cola India", "coca cola", 1), ("Coca-Cola", "cocacola", 0), ("Hewlett-Packard", "packard", 2))


ASKED = (("google jobs", "google"), ("Google India", "google"), ("google india careers", "google"), ("AWS India Pvt. Ltd.", "aws"), ("air india", "air india"), ("air india jobs", "air india"), ("bank of india", "bank of india"),
         ("jobs", "jobs"), ("india", "india"), ("python  jobs", "python"), ("google bangalore", "google bangalore"), ("", ""), ("optum india", "optum india"))


def ld(**job):
    return '<script type="application/ld+json">' + json.dumps({"@type": "JobPosting", **job}) + "</script>"


def read(slug, pages, open_them=True):
    """The jobs on a pretend careers site whose `pages` are {path: page text, status code or a list of texts by page number}; and what was opened."""
    asked = []

    def ask(url, params=None, **k):
        path = url.removeprefix(SITE)
        asked.append(path)
        p = pages.get(path, 404)
        if isinstance(p, list):
            p = p[params["page"] - 1] if params["page"] <= len(p) else "<h2>No jobs</h2>"
        return Page("", p, url) if isinstance(p, int) else Page(p, 200, url)
    with mock.patch.object(jf, "get", side_effect=ask), mock.patch.object(jf.time, "sleep"):
        jobs = [jf.sound(j) for j in jf.fetch_careers(slug)]
        for j in jobs if open_them else ():
            jf.read_text(j)
    return jobs, asked


class CareersSites(unittest.TestCase):
    MAP = "".join(f"<url><loc>{SITE}{p}</loc></url>" for p in ("/job/hyderabad/ai-or-ml-engineer/34088/104451018768", "/job/bengaluru/senior-data-engineer/34088/104451018769", "/about-us"))

    def test_the_site_map(self):  # Optum, Moody's, Synopsys...
        page = ld(title="AI or ML Engineer", description=f"<p>{TEXT}</p>", datePosted="2026-12-16", jobLocation={"address": {"addressRegion": "Telangana", "addressCountry": "India"}})
        (ai, senior), asked = read("careers.acme.example", {"/robots.txt": OPEN, "/sitemap.xml": self.MAP, "/job/hyderabad/ai-or-ml-engineer/34088/104451018768": page})
        self.assertEqual((ai["title"], ai["posted"], ai["_link"][0]), ("AI or ML Engineer", dt.date(2026, 12, 16), "LIVE"))
        self.assertTrue(ai["location"].startswith("Hyderabad, "))  # the page names only the state
        self.assertIn("Python and SQL", ai["description"])
        self.assertEqual((senior["title"], senior["_link"][0], len(asked)), ("Senior Data Engineer", "LIVE (in feed)", 3))  # its title says enough: not opened

    def test_a_job_that_has_closed(self):
        page = "<p>This job is no longer available.</p>" + ld(title="AI Engineer", description=TEXT)
        jobs, _ = read("careers.acme.example", {"/robots.txt": OPEN, "/sitemap.xml": self.MAP, "/job/hyderabad/ai-or-ml-engineer/34088/104451018768": page})
        self.assertNotIn("_link", jobs[0])  # check_link() looks at it again

    def test_the_first_lines_are_not_the_text(self):  # Publicis Sapient
        where, lines = "/job-details/2026-166072-data-analyst-pune", ld(title="Data Analyst", description=TEXT[:200])
        whole = jf.html.escape(json.dumps({"jobDescriptionSection": {"body": f"<p>{TEXT}</p>"}, "qualificationDescriptionSection": {"body": "<li>2+ years of experience in SQL</li>"}}))
        for page, fit in ((lines, "Maybe"), (lines + f"<div data-react-props='{whole}'></div>", "Not eligible")):
            (job,), _ = read("careers.acme.example|/jobs.xml", {"/robots.txt": OPEN, "/jobs.xml": f"<loc>{SITE}{where}</loc>", where: page})
            self.assertEqual((job["title"], job["location"], jf.assess(job["title"], job["description"], FRESHER)["fit"]), ("Data Analyst", "Pune", fit))

    def test_a_list_in_numbered_pages(self):  # ServiceNow, ADP
        card = lambda n, place: (f'<div class="card card-job "><time datetime="2026-12-2{n}"></time><a class="stretched-link js-view-job" href="/jobs/{n}/">{"ABC"[n - 1]} Data Analyst</a>'  # noqa: E731
                                 f'<ul><li class="list-inline-item">{place}</li></ul></div>')
        pages = {"/robots.txt": OPEN, "/jobs/": [card(1, "Pune, India") + card(2, "Chennai, India") + '<a aria-label="Last page 2"></a>', card(3, "Oslo, Norway") + '<a aria-label="Last page 2"></a>'],
                 **{f"/jobs/{n}/": f'<article class="cms-content"><h3>About us</h3><p>{TEXT}</p></article>' for n in (1, 2, 3)}}
        jobs, asked = read("careers.acme.example|/jobs/", pages)
        self.assertEqual([(j["title"], j["location"], j["posted"].day, j["_link"][0]) for j in jobs],
                         [("A Data Analyst", "Pune, India", 21, "LIVE"), ("B Data Analyst", "Chennai, India", 22, "LIVE"), ("C Data Analyst", "Oslo, Norway", 23, "LIVE")])
        self.assertTrue(jobs[0]["description"].startswith("About us"))
        self.assertEqual(asked.count("/jobs/"), 2)

    def test_an_avature_search(self):  # Siemens, Siemens Energy, Macquarie
        first, card = "/en/careers/SearchJobs/India/?listFilterMode=1", '<article class="article article--result 1"><h3><a class="link" href="{0}/en/careers/JobDetail/{1}"> {2} </a></h3>{3}</article>'
        field = lambda label, value: (f'<div class="article__content__view__field ">' + (f'<div class="article__content__view__field__label" > {label} </div>' if label else "")  # noqa: E731
                                      + f'<div class="article__content__view__field__value"> <div>{value}</div> </div></div>')
        where = '<span class="list-item-location"><span class="list-item-jobCity">{}</span><span class="separator">, </span><span>India</span></span>'
        more = f'<a href="{SITE}{first}&amp;folderRecordsPerPage=2&amp;folderOffset=2">2</a>'
        pages = {"/robots.txt": OPEN, first: card.format(SITE, 1, "Software Engineer", where.format("Pune")) + card.format(SITE, 2, "Data Analyst", '<span class="list-item-location">Multiple Locations</span>') + more,
                 first + "&folderRecordsPerPage=2&folderOffset=2": card.format(SITE, 3, "UI Developer", '<img alt="Office Location:" /> <p> Hyderabad Office </p><img alt="Posted Date:" /> <p> 06 Nov 2026 </p>') + more,
                 "/en/careers/JobDetail/1": field("Job ID", 1) + field("Posted since", "23-Dec-2026") + field("Experience level", "Recent College Graduate") + field("", TEXT),
                 "/en/careers/JobDetail/2": ld(title="Data Analyst", datePosted="2026-12-01") + field("Location(s)", "<ul><li>Pune - Maharashtra - India</li><li>Oslo - Norway</li></ul>") + field("", TEXT + "3+ years of experience in SQL."),
                 "/en/careers/JobDetail/3": field("", TEXT)}
        jobs, asked = read(f"careers.acme.example|{first}", pages)
        self.assertEqual([(j["title"], j["location"], str(j["posted"]), j["_link"][0], jf.assess(j["title"], j["description"], FRESHER)["fit"]) for j in jobs],
                         [("Software Engineer", "Pune, India", "2026-12-23", "LIVE", "Apply"), ("Data Analyst", "Pune - Maharashtra - India; Oslo - Norway", "2026-12-01", "LIVE", "Not eligible"),
                          ("UI Developer", "Hyderabad Office", "2026-11-06", "LIVE", "Maybe")])
        self.assertEqual(len(asked), 6)  # each page once

    def test_a_site_that_is_down(self):  # JPMorgan Chase, 26 Dec 2026: a page "Unplanned Outage" with status 302
        with self.assertRaises(RuntimeError) as e:
            jf._no_board(Page("<html><title>Unplanned Outage</title></html>", 302))
        self.assertEqual(jf.plain_note(f"RuntimeError: {e.exception}"), "The job site is down today")
        self.assertIsNone(jf._no_board(Page("<title>Page not found</title>", 404)))
        self.assertIsNone(jf._no_board(Page("", 302)))

    def test_the_site_s_rules_come_first(self):
        for pages in ({"/robots.txt": "User-agent: *\nDisallow: /job/"}, {"/robots.txt": 403}, {"/robots.txt": OPEN, "/sitemap.xml": 429}):
            with self.assertRaises(RuntimeError):
                read("careers.acme.example", dict({"/sitemap.xml": self.MAP}, **pages))
        with mock.patch.object(jf, "get", side_effect=lambda url, **k: Page(OPEN) if url.endswith("robots.txt") else Page("", 404)):
            self.assertIsNone(jf.fetch_careers("careers.acme.example"))  # no such list


class JuniorWording(unittest.TestCase):
    HELPED = "Build Python services for our claims platform.\nImplement agent flows with guidance from senior team members.\nBachelor's degree in Computer Science."

    def why(self, text):
        v = jf.assess("AI Engineer", text, FRESHER)
        return v["fit"], v["why"], v["evidence"]

    def test_a_role_with_guidance_says_so(self):  # Optum, Hyderabad
        want = ("Maybe", jf.SEEMS_JUNIOR, "Implement agent flows with guidance from senior team members.")
        self.assertEqual(self.why(self.HELPED), want)
        self.assertEqual(self.why(jf.brief(self.HELPED)), want)  # and so does the short text that the website shares

    def test_others_do_not(self):
        for more in ("\nMentor junior engineers.", "\nExtensive experience in Python. Proven expertise in cloud. Deep experience with LLMs. Expert in SQL."):
            self.assertEqual(self.why(self.HELPED + more)[1], jf.NO_YEARS, more)
        self.assertEqual(self.why("Build Python services. Bachelor's degree.")[1], jf.NO_YEARS)
        self.assertEqual(self.why(self.HELPED + "\n5+ years of experience in Python.")[0], "Not eligible")


class FresherWording(unittest.TestCase):
    def test_other_ways_to_say_fresher(self):
        for text in ("Recent college graduates are welcome to apply.", "We hire fresh engineering graduates.", "Ideal for new college grads.", "Experience level: Student (Not Yet Graduated)", "Recent B.Tech graduates"):
            self.assertEqual(jf.assess("Software Engineer", f"You will build web services in Java.\n{text}", FRESHER)["fit"], "Apply", text)
            self.assertRegex(text, jf._ENTRY_TEXT.replace("BATCH_YEARS", "2026").removesuffix(")") + "|not yet graduated)")  # what the open jobs list is asked for
        for text in ("Recent PhD graduates only", "Learning for everyone, from recent college graduates to senior leaders.", "Mentor recent college graduates."):
            self.assertNotEqual(jf.assess("Software Engineer", f"You will build web services in Java.\n{text}", FRESHER)["fit"], "Apply", text)


class SoftwareWork(unittest.TestCase):
    def test_a_plain_title_whose_text_is_about_software(self):  # IBM's Associate System Engineer
        self.assertTrue(jf.about_software("Knowledge of the SDLC, debugging and MySQL. You will help with application development in Java."))
        self.assertFalse(jf.about_software("Design RF circuits and PCB schematics, debug them with an oscilloscope, and write scripts in Python."))
        self.assertFalse(jf.about_software("Visit customers and repair their machines. Good with Excel."))


class Places(unittest.TestCase):
    def test_the_ncr_of_manila_is_not_delhi(self):
        cities = {"Delhi NCR": ["delhi", "noida", "gurugram", "ncr"]}
        for place, want in (("Taguig, NCR, Philippines", []), ("Manila, NCR", []), ("NCR, PH", []), ("Noida, NCR, India", ["Delhi NCR"]), ("Gurugram, NCR", ["Delhi NCR"]), ("NCR", ["Delhi NCR"])):
            self.assertEqual(jf.where_label(place, cities, {})[0], want, place)

    def test_a_posting_can_name_its_city_itself(self):
        cities = {"Pune": ["pune", "baner"], "Chennai": ["chennai"], "Delhi NCR": ["noida", "ncr"]}
        for title, text, want in (("QA Engineer - Chennai", "Our teams sit in Pune.", ["Chennai"]), ("QA Engineer", "Job Location: Baner, near the park", ["Pune"]), ("QA Engineer", "**Location** | Noida / Pune", ["Pune", "Delhi NCR"]),
                                  ("QA Engineer", "You will join our team in Chennai, Tamil Nadu.", ["Chennai"]), ("QA Engineer", "You will work from our Pune office.", ["Pune"]),
                                  ("QA Engineer", "Write NCR reports. Clients in Chennai like us.", []), ("QA Engineer", "", [])):
            self.assertEqual(jf.city_it_names(title, text, cities), want, text)

    def test_openings_abroad_are_not_counted(self):
        for country, place, want in (("IN", "", True), ("US", "Hyderabad, IN", True), ("PH", "Taguig, NCR", False), ("US", "Austin, Texas", False), ("PK", "Hyderabad, Sindh", False), ("US", "Indianapolis, Indiana", False)):
            self.assertEqual(jf._in_india(country, place), want, place)

    def test_indiana_is_not_india(self):  # Humana, PNC: a Workday site without a country filter
        def asked(*places):
            """The places that the reader asks the site for."""
            sent = []

            def post(url, body, **k):
                sent.append(body["appliedFacets"])
                return mock.Mock(status_code=200, json=lambda: dict(total=0, jobPostings=[], facets=[dict(facetParameter="locations", values=[dict(descriptor=p, id=p) for p in places])]))
            with mock.patch.object(jf, "post", side_effect=post), mock.patch.object(jf.WorkdayTurns, "GAP", 0):
                jf.fetch_workday("acme.wd1.myworkdayjobs.com|acme|x", {"Pune": ["pune"]})
            return sent[-1]
        self.assertEqual(asked("Remote Indiana", "IN - Indianapolis (46227)", "India - Remote", "Pune"), {"locations": ["India - Remote", "Pune"]})
        self.assertEqual(asked("Remote Indiana"), {})


class CompanyNames(unittest.TestCase):
    CFG = dict(companies={"Dun & Bradstreet": {"also": ["D&B"]}, "Procter & Gamble": {"also": ["P&G"]}, "Johnson & Johnson": {"also": ["J&J"]}, "Optum (UnitedHealth Group)": {"also": ["UnitedHealth Group", "UHG"]}, "DB Group": {}, "Acme (formerly Zenith Labs)": {}}, tech_parks={}, other_offices={})

    def test_names_that_job_lists_write(self):
        known = jf.company_names(self.CFG)
        for name, want in {"D&B": "Dun & Bradstreet", "DB Group": "DB Group", "DB Group Ltd": "DB Group", "P&G": "Procter & Gamble", "PG Electroplast": "PG Electroplast", "Johnson and Johnson": "Johnson & Johnson", "j&j": "Johnson & Johnson",
                           "Careers at Dun & Bradstreet": "Dun & Bradstreet", "UnitedHealth Group Inc.": "Optum (UnitedHealth Group)", "Zenith Labs India": "Acme (formerly Zenith Labs)", "OPTUM": "Optum (UnitedHealth Group)", "株式会社": "株式会社"}.items():
            self.assertEqual(jf.tidy_company(name, known), want, name)

    def test_what_people_type(self):
        for name, text, want in SEARCHES:
            self.assertEqual(jf.meant(name, text), want, (name, text))
        for text, want in ASKED:
            self.assertEqual(jf.asked(text, ["Google", "Air India", "Amazon"], {"Amazon": ["AWS"]}), want, text)


class WhatWasChecked(unittest.TestCase):
    """A whole search over pretend companies, one for each thing that a search for a company can say."""
    CFG = dict(profile=dict(FRESHER, college="", skip_companies=[]), exclude_title_words=["senior"], fresher_programmes=[], roles={"Software Engineer": ["software engineer", "python developer"]}, cities={"Pune": ["pune"], "Chennai": ["chennai"]},
               tech_parks={}, other_offices={"Pune": ["Nobody Reads", "Broken Board"], "Chennai": ["Bright Health (Union Group)"]}, open_jobs={"read_dataset": True, "known_boards": False},
               companies={"Own List": {"ats": ["greenhouse:own"]}, "Many Roles": {"ats": ["greenhouse:many"]}, "Broken Board": {"ats": ["greenhouse:broken"]}, "Bright Health (Union Group)": {"also": ["Union Group Inc", "UHX"]}, "Nobody Reads": {"careers": "https://nobody.example/jobs"}})
    DAY = jf.today().isoformat()
    TEAMS = "Orders Search Maps Billing Video Audio Chat Login Email Files Print Games Music".split()

    @classmethod
    def setUpClass(cls):
        def reply(url):
            if "broken" in url:
                return Page("", 403, url)
            jobs = [dict(id=1, title="Software Engineer", location=dict(name="Pune, India"), content="8+ years of experience in Java", absolute_url="https://own.example/1")]
            if "many" in url:  # none of them says how many years it wants
                jobs = [dict(id=n, title=f"Software Engineer, {cls.TEAMS[n - 1]}", location=dict(name="Pune, India"), content="Write Java services, with tests and reviews. " * 9, absolute_url=f"https://many.example/{n}",
                             first_published=(jf.today() - dt.timedelta(days=n)).isoformat()) for n in range(1, 14)]
                if re.search(r"/jobs/\d+", url):
                    return Page(jobs[int(re.search(r"/jobs/(\d+)", url)[1]) - 1])
            return Page({"jobs": jobs} if url.endswith("jobs") or "?" in url or "boards" in url else "<h1>Software Engineer</h1>", url=url)

        def dataset(cfg, log, pick, read):
            for n, (company, title, place, years) in enumerate((("UNION GROUP INC.", "Software Engineer", "Pune, India", "9+ years of experience in Java."), ("Vague Corp", "Software Engineer", "Pune, India", ""),
                                                                 ("Vague Corp", "Software Engineer", "Chennai, India", ""), ("Vague Corp", "Python Developer", "Chennai, India", ""),
                                                                 ("Fresh Start", "Software Engineer Intern", "Chennai, India", ""), ("Fresh Start", "Software Engineer", "Chennai, India", ""))):
                link = f"https://list.example/{n}"
                pick.add(dict(title=title, location=place, url=link, apply_url=link, posted=jf.today() - dt.timedelta(days=9 - n), description=f"Write Java services for {company}, with tests and reviews. " * 9 + years, source="x", via="stapply:x"), company)
            for company, place, openings, tech in (("Union Group, Inc.", "Pune, India", 1200, 30), ("Union Group, Inc.", "Chennai, India", 9, 0), ("Vague Corp", "Pune, India", 3, 3), ("Fresh Start", "Chennai, India", 2, 2),
                                                   ("Only Shops", "Pune, India", 4, 0), ("Bright Staffing Services", "Pune, India", 90, 90)):
                pick.count("its site", company, place, openings, tech)
                pick.count("the system behind it", company, place, openings // 2, tech // 2)  # the same openings again
            return pick.jobs, [dict(feed="x", status="ok", jobs_total=6, matched=1, note="", company="Open jobs list", source="x")]
        with tempfile.TemporaryDirectory() as folder, mock.patch.object(jf, "read_dataset", side_effect=dataset):
            with answers(reply):
                cls.result = jf.run_search(cls.CFG, probe=False, data_dir=folder, log=lambda *a: None)
            with open(os.path.join(folder, jf.OPEN_JOBS_FILE), encoding="utf-8") as f:
                cls.shared = json.load(f)
            with answers(lambda url: Page("", 500, url) if url.endswith("/many/jobs") else reply(url)):
                cls.list_down = jf.run_search(cls.CFG, probe=False, data_dir=folder, log=lambda *a: None)
        cls.day = jf._day(cls.result["date"])

    def say(self, text, result=None):
        return [(x["company"], x["say"]) for x in jf.why_nothing(result or self.result, text)]

    def test_one_company_under_two_names(self):  # Optum was "UnitedHealth Group" there
        checked = f"has 1,209 openings in these cities, 30 of them in tech. None says it is for freshers (checked on {self.day})."
        for text in ("bright health", "Union Group", "uhx", "  UHX ", "bright", "brighthealth", "union-group", "Ünion Group"):
            self.assertEqual(self.say(text), [("Bright Health (Union Group)", checked)], text)

    def test_what_a_search_for_each_company_says(self):
        self.assertEqual(self.say("only shops"), [("Only Shops", f"has 4 openings in these cities, but none in tech (checked on {self.day}).")])
        self.assertEqual(self.say("nobody"), [("Nobody Reads", "isn't checked, because Job Finder can't read its job list. Look there yourself:")])
        self.assertEqual(jf.why_nothing(self.result, "nobody")[0]["links"][0], ("Its careers page", "https://nobody.example/jobs"))
        self.assertIn(f"couldn't be checked on {self.day}. The job site turns away", self.say("broken")[0][1])
        self.assertEqual(self.say("own list"), [("Own List", f"has 1 opening in these cities, 1 of them in tech. None says it is for freshers (checked on {self.day}).")])
        self.assertEqual([self.say(x) for x in ("no such company", "", "e", "bright staffing")], [[], [], [], []])  # (an agency isn't a company to apply to)

    def test_roles_that_name_no_years_are_shown(self):
        (vague,) = jf.why_nothing(self.result, "vague")
        self.assertIn("None says it is for freshers", vague["say"])
        self.assertIn("but 2 AI, data or software roles don't say how many years they want", vague["say"])  # one is listed in two cities
        self.assertEqual([(x["title"], x["city"], x["link"]) for x in vague["newest"]], [("Python Developer", "Chennai", "https://list.example/3"), ("Software Engineer", "Chennai", "https://list.example/2")])
        self.assertEqual([(x["company"], x["say"]) for x in jf.others_of(self.result, "Fresh Start")], [("Fresh Start", ": 1 more AI, data or software role doesn't say how many years it wants. The newest:")])
        self.assertEqual((jf.others_of(self.result, "fresh"), jf.others_of(self.result, "own list")), ([], []))

    def test_a_company_with_many_such_roles_does_not_bury_the_others(self):  # Xoriant had 48
        listed = [j for j in self.result["jobs"] if j["company"] == "Many Roles"]
        self.assertEqual(sorted(int(j["url"].rsplit("/", 1)[1]) for j in listed), list(range(1, jf.VAGUE_LISTED + 1)))  # the newest
        ((name, say, newest),) = [(x["company"], x["say"], x["newest"]) for x in jf.others_of(self.result, "many roles")]
        self.assertEqual((name, say), ("Many Roles", ": 3 more AI, data or software roles don't say how many years they want. The newest:"))
        self.assertEqual([(x["title"], x["city"], x["link"]) for x in newest], [(f"Software Engineer, {self.TEAMS[n - 1]}", "Pune", f"https://many.example/{n}") for n in (11, 12, 13)])
        self.assertEqual({r["openings"] for r in self.result["companies"] if r["company"] == "Many Roles"}, {jf.VAGUE_LISTED})
        kept = [j for j in self.list_down["jobs"] if j["company"] == "Many Roles"]  # and when its list can't be read
        self.assertEqual((len(kept), {"earlier run" in j["source"] for j in kept}), (jf.VAGUE_LISTED, {True}))
        self.assertEqual([x["say"] for x in jf.others_of(self.list_down, "many roles")], [say])

    def test_a_company_that_no_list_names_is_added(self):
        rows = {(r["company"], r["city"]): (r["how"], r["found_via"], r["openings"]) for r in self.result["companies"]}
        self.assertEqual(rows[("Vague Corp", "Pune")], ("Live job feed (auto)", "Has tech openings here (open jobs list)", 0))
        self.assertEqual(rows[("Fresh Start", "Chennai")], ("Live job feed (auto)", "Has openings here (job feed)", 1))
        self.assertEqual(rows[("Bright Health (Union Group)", "Chennai")][0], "Live job feed (auto)")  # the open jobs list has it
        self.assertFalse({r["company"] for r in self.result["companies"]} & {"Only Shops", "Bright Staffing Services"})

    def test_a_name_with_more_words(self):  # "google bangalore" must not say that Google has nothing
        self.assertEqual(self.say("fresh start python"), [("Fresh Start", "has 1 opening here, but not with all the words you typed. Search for just its name.")])
        self.assertIn("has 1,209 openings", self.say("bright health hyderabad")[0][1])  # none of them is listed

    def test_your_skip_list(self):
        mine = jf.apply_skip(self.result, ["Vague Corp", "Nobody Reads"])
        self.assertEqual([self.say(x, mine)[0][1][:20] for x in ("vague", "nobody")], ["is on your skip list"] * 2)

    def test_other_computers_get_it_too(self):
        with mock.patch.object(jf, "get", return_value=mock.Mock(status_code=200, json=lambda: self.shared)):
            found = {}
            jf.read_shared_list("https://site.example/list.json", found)
        self.assertEqual(found["Bright Health (Union Group)"], [1209, 30, 0, [], ["Pune"]])
        self.assertEqual((found["Vague Corp"][:3], found["Vague Corp"][3][0][0]), ([3, 3, 2], "Python Developer"))
        for odd in ("x", [1], ["a", 1, 1, [], []], [1, 1, 1, [["t", "c", "javascript:x", ""]], []]):  # a file from somewhere else
            with mock.patch.object(jf, "get", return_value=mock.Mock(status_code=200, json=lambda: dict(self.shared, checked={"Odd": odd}))):
                found = {}
                jf.read_shared_list("https://site.example/list.json", found)
                self.assertFalse([x for x in found.get("Odd", [0, 0, 0, []])[3] if not x[2].startswith("https://")], odd)

    @unittest.skipUnless(shutil.which("node"), "needs Node.js to run the page's own code")
    def test_the_page_says_the_same_as_the_app(self):
        with tempfile.TemporaryDirectory() as folder, mock.patch("builtins.print"):
            build_site.build(self.result, os.path.join(folder, "_site"))
            data = {n: jf._load_json(os.path.join(folder, "_site", "data", n + ".json")) for n in ("checked", "meta", "jobs")}
        with open(os.path.join(os.path.dirname(HERE), "web", "index.html"), encoding="utf-8") as f:
            page = f.read()
        code = page[page.index("// ---------- why a search shows nothing"):page.index("$('why').addEventListener")]
        helpers = "\n".join(re.search(rf"^const {name} = .*$", page, re.M)[0] for name in ("esc", "href", "ext", "fmtDate", "bare", "wordsOf", "visibleJobs", "jobWords", "cut", "asked"))
        searches = ["bright health", "brighthealth", "Bright-Health jobs", "uhx", "nobodyreads", "&", "only shops", "nobody", "broken", "own list", "many roles", "vague", "no such company", "corp", "fresh start python", "bright health hyderabad"]
        script = (f"const data = {json.dumps(data)}, S = {{meta: data.meta, jobs: data.jobs}}, VERDICTS = []; let text = ''; const $ = () => ({{value: text}}), skipMatch = () => false;\n{helpers}\n{code}\n"
                  f"console.log(JSON.stringify({json.dumps(searches)}.map(q => {{ text = q; return [company(data.checked, q, true), others(data.checked, q)]; }})));")
        out = subprocess.run([shutil.which("node"), "-"], input=script, capture_output=True, encoding="utf-8", timeout=60)
        self.assertEqual(out.returncode, 0, out.stderr[-800:])
        out2 = subprocess.run([shutil.which("node"), "-"], input=f"const S = {{meta: {{}}}};\n{helpers}\n{code}\nconsole.log(JSON.stringify({json.dumps([x[:2] for x in SEARCHES])}.map(([name, text]) => far(name, wordsOf(text).join(' ')))));",
                              capture_output=True, encoding="utf-8", timeout=60)
        self.assertEqual(out2.returncode, 0, out2.stderr[-800:])
        out3 = subprocess.run([shutil.which("node"), "-"], input=f"const S = {{meta: {{also: {{Amazon: ['AWS']}}}}}};\n{helpers}\n{code}\nconsole.log(JSON.stringify({json.dumps([x for x, _ in ASKED])}.map(x => asked(x, ['Google', 'Air India', 'Amazon']))));",
                              capture_output=True, encoding="utf-8", timeout=60)
        self.assertEqual((out3.returncode, json.loads(out3.stdout or "0")), (0, [x for _, x in ASKED]), out3.stderr[-800:])
        self.assertEqual([(*x[:2], far) for x, far in zip(SEARCHES, json.loads(out2.stdout))], [(*x[:2], 9 if x[2] is None else x[2]) for x in SEARCHES])
        plain = lambda s: " ".join(jf.html.unescape(re.sub(r"<[^>]+>", "", s)).split())  # noqa: E731
        for q, (html, others) in zip(searches, json.loads(out.stdout)):
            says = [plain(p).replace("this site can't", "Job Finder can't") for p in re.findall(r"<p>(.*?)</p>", html)]
            self.assertEqual(says, [f"{c} {s}" for c, s in self.say(q)] or [f"No company here is called “{q}”, and no opening has these words. Look for it yourself:"], q)
            self.assertEqual(re.findall(r'<li><a href="([^"]+)"', html), [x["link"] for c in jf.why_nothing(self.result, q) for x in c["newest"]], q)
            self.assertEqual(plain(others).split(" The newest:")[0].split("The newest:")[0], "".join(x["company"] + x["say"] for x in jf.others_of(self.result, q)).removesuffix(". The newest:"), q)


if __name__ == "__main__":
    unittest.main()
