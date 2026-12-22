"""Checks that fresher roles are found and judged right. The sentences come from real postings.

    python -m unittest discover tests
"""
import datetime as dt
import json
import os
import sys
import tempfile
import unittest
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import jobfinder as jf  # noqa: E402

try:
    import duckdb
except (ImportError, OSError):  # not installed, or blocked by Windows
    duckdb = None

FRESHER = dict(degree_level="bachelor", graduation_year=2027, experience_years=0)


def fit(title, text):
    return jf.assess(title, text, FRESHER)["fit"]


class Verdicts(unittest.TestCase):
    def test_a_ceiling_is_not_a_minimum(self):
        for text in ("New grad candidates should have no more than 18 months of professional experience.", "Entry-level role with up to 2 years of experience in application engineering.",
                     "Less than one year of relevant or practical experience."):
            self.assertEqual(fit("Software Engineer", text), "Apply", text)

    def test_two_years_or_a_recent_graduate(self):
        self.assertEqual(fit("Junior Software Developer", "At least 2 years of software development experience, or you're a recent graduate with a strong portfolio."), "Apply")

    def test_blurbs_and_buildings_are_not_fresher_hiring(self):
        for text in ("Professional Development: From entry-level employees to senior leaders, we believe in continuous learning.", "Our event would give work to millions of job-ready interns, freshers and professionals.",
                     "Whether you are looking for a career change or are a recent graduate, we have opportunities for you."):
            self.assertEqual(fit("Backend Engineer", text), "Maybe", text)
        self.assertEqual(fit("Data Analyst - Mumbai (I-Think Techno Campus)", "Join our team."), "Maybe")
        self.assertEqual(fit("Data Analyst - Campus Hiring", "Join our team."), "Apply")

    def test_years_in_a_skill_table(self):
        self.assertEqual(fit("Data Engineer", "Technical skills\nSnowflake - Intermediate (4-6 Years)\nPower BI - Entry Level (1-3 Years)"), "Not eligible")

    def test_postings_that_turn_freshers_away(self):
        for text in ("Requirements\n5+ years of experience in software development, not for freshers.", "Any graduate can apply except Tech-Freshers", "Freshers need not apply.", "Freshers are not eligible for this role."):
            self.assertEqual(fit("Software Engineer", text), "Not eligible", text)
        for text in ("Only freshers with no Provident Fund account", "Work Experience: No work experience, freshers only", "A starting point for freshers: you do not need to know every technology listed below"):
            self.assertEqual(fit("Software Engineer", text), "Apply", text)

    def test_years_under_a_heading_it_does_not_know(self):
        for text in ("About Us\nWe build software.\nWhat makes you a great match here at Acme for this one\n4+ years of hands-on software development experience",
                     "About Acme\nWe are great.\n6+ years in software engineering, with evidence you can own a component.", "REQUIREMENTS AND PREFERRED EXPERIENCE\n- 4-6 years of experience in developing cloud applications."):
            self.assertEqual(fit("Backend Engineer", text), "Not eligible", text)

    def test_how_long_an_internship_lasts_is_not_experience(self):
        for text in ("Experience: 3-6 Months", "We are looking for a detail-oriented intern to support our analytics work for 3 months.",
                     "Final-year college students or candidates with up to ~1 year of professional/internship experience in software"):
            self.assertEqual(fit("Data Analyst Intern", text), "Apply", text)

    def test_months_that_are_not_experience(self):
        self.assertEqual(jf.assess("Robotics Engineer", "What you will do\n12 months: own the robot fleet.", FRESHER)["exp_text"], "not stated")
        self.assertEqual(jf.assess("Security Engineer", "Requirements\n0-6+ months of hands-on experience in IT operations", FRESHER)["exp_text"], "0-6 months")

    def test_the_company_s_patents_are_not_asked_of_you(self):
        for text in ("We’ve created over 200 unique inventions under several patents across AI.", "Engineers here have contributed to hundreds of aviation patents."):
            self.assertEqual(fit("Java Developer", text), "Maybe", text)
        self.assertEqual(fit("Applied Scientist", "Requirements\nExperience in patents or publications at top-tier peer-reviewed conferences"), "Stretch")

    def test_a_plain_invitation_to_freshers_wins(self):
        text = "Requirements\n1–3 years of experience in security operations.\nFreshers with a strong homelab, CTF, or security internship background are encouraged to apply."
        self.assertEqual(jf.assess("Software Engineer (SDE 1 - Security Operations)", text, FRESHER)["why"], "takes freshers")
        self.assertEqual(fit("Application Support Executive (Fresher - Mumbai)", "Requirements\nPrior experience of 1 – 2 years in a similar job profile"), "Apply")
        self.assertEqual(fit("Data Analyst", "Requirements\n3+ years of experience\nFreshers will not be considered."), "Not eligible")
        self.assertEqual(fit("Data Analyst", "Requirements\n3+ years of experience\nWhether you are a fresher or a seasoned professional, you are welcome here."), "Not eligible")

    def test_years_in_the_title_count(self):
        for title in ("Software Engineer - Go/Python - 7 to 12 yrs - BLR", "Fullstack Engineer-4+ years(JAVA, Angular)", "Data Scientist (3-5 years)", "Java Developer (5-7Yrs)"):
            self.assertEqual(fit(title, "Requirements\nGood coding skills"), "Not eligible", title)
        self.assertEqual(jf.assess("Software Engineer (0 to 2 Years)", "Requirements\nJava", FRESHER)["why"], "asks 0-2 yrs")

    def test_how_long_a_programme_lasts_is_not_experience(self):
        self.assertEqual(fit("NATS Trainee- Smart Automation (Government of India 1 Year Apprenticeship Program)",
                             "Smart Automation Trainee (NATS) Period: 1 Year Location: Airoli Work Days: 5 days a week. Only Fresher’s with no Provident Fund account is invited to apply."), "Apply")
        self.assertEqual(fit("Graduate Engineer Trainee", "Requirements\nB.Tech in Computer Science\n2 year rotational programme across teams"), "Apply")
        for title in ("2 Year Graduate Programme - Data and AI", "Technology Graduate Programme (2 years)", "Software Apprenticeship - 1 Year"):
            self.assertEqual(fit(title, "Requirements\nB.Tech in Computer Science"), "Apply", title)
        self.assertEqual(fit("Data Analyst", "Requirements\n2 years internship or work experience"), "Not eligible")

    def test_years_for_each_degree(self):
        self.assertEqual(fit("Software Engineer", "Minimum Qualifications Bachelors + 7 years OR Masters + 4 years of relevant experience OR PhD + 1 year of related experience."), "Not eligible")
        self.assertEqual(fit("Data Analyst I", "Requirements\nBachelor’s or Master’s degree in business\n1 –2 year of experience post Master’s as a strategy consultant"), "Not eligible")

    def test_internships_only_for_master_s_or_phd_students(self):
        for text in ("Minimum Qualifications\nCurrently pursuing a Master's degree in Computer Science or related field.\nExpected graduation within 12 months of internship completion.",
                     "Requirements\nCurrently pursuing an M.S.\nAnticipated graduation: May 2027", "Requirements\nPursuing an M.S. or Ph.D. in Computer Science"):
            self.assertEqual(fit("AI/ML Software Engineer - Intern", text), "Not eligible", text)

    def test_a_bachelor_s_named_next_to_higher_degrees(self):
        for text in ("Currently pursuing a B.S. or M.S. in Computer Science, Computer Engineering, or a related field", "B.S., M.S., or Ph.D. in Computer Science or equivalent",
                     "BS, MS or PhD in Computer Science", "Pursuing BE or ME in Computer Science", "B.E, B.Tech, M.E or M.Tech in any branch", "BS & MS students in Computer Science"):
            self.assertEqual(fit("Cloud Platform Engineer Intern", "Requirements\n" + text), "Apply", text)

    def test_when_equivalent_opens_the_door(self):
        for text in ("Master's degree in Chemistry or equivalent technical field like polymer science.", "M.Tech or an equivalent Master’s degree in AI",
                     "Doctoral degree in a quantitative discipline, or a master's degree with equivalent research or industry experience."):
            self.assertEqual(fit("Associate Data Scientist", "Basic Qualifications\n" + text), "Not eligible", text)
        for text in ("Master's or Ph.D. in Computer Science, or equivalent practical experience", "PhD or equivalent research experience", "Master's degree in Statistics, or work experience in it"):
            self.assertEqual(fit("Associate Data Scientist", "Basic Qualifications\n" + text), "Stretch", text)

    def test_an_engineering_degree_is_a_bachelor_s(self):
        self.assertEqual(fit("Associate Applications Engineer", "Requirements\nEngineering degree, MCA, or equivalent technical qualification"), "Apply")

    def test_company_history_is_not_a_requirement(self):
        self.assertEqual(fit("Backend Engineer", "About Us\nFor more than 25 years we have built software for banks."), "Maybe")

    def test_years_after_a_list_of_degrees(self):
        self.assertEqual(fit("Software Engineer", "Qualifications\nBE/ B.Tech, MS or Ph.D. in Computer Science with 5+ years of related work experience"), "Not eligible")

    def test_masters_only_roles_are_out(self):
        self.assertEqual(fit("Data Scientist", "Preferred Qualifications:\nMust have graduated within the past 12 months, or will be graduating by Spring 2027, with a Master's degree in Computer Science."), "Not eligible")

    def test_an_mba_on_top_of_a_bachelor_s_is_out(self):
        for text in ("Education: Currently enrolled in a premier MBA/management program (IIM, ISB) graduating in 2027/28\nTechnical Foundation: Bachelor’s degree in Computer Science",
                     "The ideal candidate possesses an MBA degree in Marketing or Operations, complemented by a bachelor's degree in Engineering (CS/IT preferred)."):
            self.assertEqual(jf.assess("Product Management Intern", text, FRESHER)["why"], "needs an MBA", text)
        for text in ("B.Tech / B.E / MBA from a recognized university", "Bachelor's degree in B.E., B.Tech, M.Com, MBA or a related discipline.", "Pursuing an MBA is a plus.",
                     "Open to MBA students and engineering students."):
            self.assertEqual(fit("Business Analyst Intern", text), "Apply", text)

    def test_openings_limited_to_top_colleges(self):
        limited = ("We are hiring fresh graduates from top engineering colleges who can build real product features.", "Currently pursuing a B.Tech / B.E. (or equivalent) from a Tier 1 engineering institute",
                   "Mandatory\nCurrently pursuing or recently completed a degree from\nTier 1 College", "BTech / MCA (From premier institutes only)",
                   "Bachelor's degree in Computer Science (CS/CSE) from IIT Bombay, IIT Delhi or IIT Madras", "Bachelor's in a technical discipline from a to p-tier/tier-1 institution such as IIT, NIT, BITS, etc.")
        for text in limited:
            self.assertEqual(jf.assess("Software Engineer Intern", text, FRESHER)["fit"], "Stretch", text)
            self.assertEqual(jf.assess("Software Engineer Intern", jf.brief(text), FRESHER)["fit"], "Stretch", text)
        self.assertIn("top colleges", jf.assess("GPU Engineer | IIT or NIT Freshers | 0–3 Years", "Work on GPUs.", FRESHER)["why"])
        self.assertEqual(jf.assess("Software Engineer Intern", limited[0], dict(FRESHER, college="National Institute of Technology, Trichy"))["fit"], "Apply")
        self.assertEqual(jf.assess("Software Engineer Intern", limited[0], dict(FRESHER, college="Example Institute of Technology"))["fit"], "Stretch")

    def test_naming_a_top_college_is_not_always_a_limit(self):
        for text in ("Convin is a platform built by IIT Delhi alumni to transform sales.", "A spacetech startup founded by ISRO scientists and graduates from IIT Bombay.", "Trusted by more than 30 top-tier medical institutions across Europe.",
                     "Engineering graduates from premier institutions are preferred.", "B Tech in Computer Science from a reputed college.", "Bachelor's degree from Tier 1 or Tier 2 colleges.", "Used by Tier 1 banks and Fortune 100 companies."):
            self.assertEqual(fit("Software Engineer Intern", text), "Apply", text)

    def test_yearly_intakes_are_for_freshers(self):
        for title, want in (("Software Developer, 2027 Leadership Development Program", "Apply"), ("Technology Analyst Programme 2027", "Apply"), ("Software Engineer, Full-Stack (Early Careers)", "Apply"),
                            ("Software Developer, 2026 Leadership Development Program", "Maybe"), ("Software Engineer - Development Program", "Maybe"), ("2027 Technology Program Manager", "Not eligible")):
            self.assertEqual(fit(title, "You will build software with the team."), want, title)
        self.assertEqual(fit("Software Developer, 2027 Leadership Development Program", "Requirements\n3+ years of experience"), "Not eligible")

    def test_senior_words_in_learner_titles(self):
        self.assertEqual(fit("Product Manager Intern", "Join us for a six month internship."), "Apply")
        for title in ("Internship Program Manager", "Data Engineer_Principal", "AVP - Data Science"):
            self.assertEqual(fit(title, "Join us."), "Not eligible", title)


class FresherTitles(unittest.TestCase):
    def test_tech_titles_are_caught(self):
        for title, role in (("[Backend] Software Engineering Intern", "Software Engineer"), ("Junior AI Analyst", "AI Engineer"), ("FDE Intern", "AI Engineer"), ("Image Processing Intern", "AI Engineer"), ("Cloud Platform Engineer Intern", jf.OTHER_TECH), ("Data Engeering - Interns", "Data Engineer"),
                            ("Apprentice Power BI and SQL Associate", "Data / Product Analyst"), ("Graduate Engineer Trainee", "?"), ("Apprentice - Technology", jf.OTHER_TECH)):
            self.assertEqual(jf.fresher_role(title), role, title)

    def test_other_jobs_are_not(self):
        for title in ("Human Resources Intern", "Propulsion Intern", "Junior Structural Engineer", "SAP Freshers Training & Project", "Guest Service Associate", "Senior Software Engineer", "FP&A Intern", "Associate Professor"):
            self.assertIsNone(jf.fresher_role(title), title)

    def test_an_open_title_is_judged_by_its_text(self):
        self.assertTrue(jf.about_software("Degree in Computer Science. You will write Python and SQL, use Git and learn cloud basics."))
        self.assertFalse(jf.about_software("Diploma in Mechanical engineering, AutoCAD, welding and shop floor work. Basic software knowledge."))

    def test_bank_associates_are_not_entry_level(self):
        job = dict(fit="Apply", exp_text="not stated", why="associate / level-I title and no years asked", company="Goldman Sachs", title="Wealth Management-Associate-Software Engineering")
        self.assertTrue(jf.bank_associate(job))
        self.assertFalse(jf.bank_associate(dict(job, company="PTC")))

    def test_one_role_under_two_company_names(self):
        job = lambda company, *cities, **more: dict(company=company, title="Junior Software Engineer", cities=list(cities), **more)  # noqa: E731
        names = lambda own, listed: [(j["company"], j["cities"]) for j in jf.without_twins(own, listed)]  # noqa: E731
        self.assertEqual(names([job("Tietoevry", "Pune")], [job("Tieto", "Pune", via="x"), job("Acme", "Pune", via="x")]), [("Acme", ["Pune"])])
        self.assertEqual(names([], [job("PwC", "Pune", via="x"), job("PwC Acceleration Centers", "Pune", via="x"), job("PwC", "Mumbai", via="x")]), [("PwC", ["Pune"]), ("PwC", ["Mumbai"])])

    def test_a_stand_in_for_another_city_is_kept(self):
        own, there = dict(company="Acme", title="Software Engineer", cities=["Pune"]), dict(company="Acme", title="Software Engineer", via="stapply:workday")
        kept = lambda **more: len(jf.without_twins([own], [dict(there, **more)]))  # noqa: E731
        self.assertEqual((kept(cities=["Chennai"], _standin=True), kept(cities=["Pune"], _standin=True), kept(cities=["Chennai"])), (1, 0, 0))

    def test_a_job_gone_from_a_full_feed_has_closed(self):
        log = [dict(company="Stripe", source="greenhouse", status="ok"), dict(company="PayPal", source="workday", status="ok"), dict(company="Acme", source="lever", status="error")]
        self.assertTrue(jf.has_closed(dict(company="Stripe", source="Greenhouse (earlier run)"), log))
        self.assertFalse(jf.has_closed(dict(company="PayPal", source="Workday"), log))  # searched by keyword: may still be open
        self.assertFalse(jf.has_closed(dict(company="Acme", source="Lever"), log))  # couldn't be read today

    def test_company_names_match_the_lists(self):
        known = {jf._plain(n): n for n in ("Birlasoft", "Marvell", "PwC")}
        self.assertEqual([jf.tidy_company(n, known) for n in ("Birlasoft Limited", "Marvell (MarvellCareers2)", "Tata Consultancy Services", "HSBC Candidate Portal", "Acme Pvt. Ltd.")],
                         ["Birlasoft", "Marvell", "TCS", "HSBC", "Acme"])


class WorkdayCheck(unittest.TestCase):
    """The one gentle look at Workday's own copy of a posting."""
    PAGE = "https://acme.wd1.myworkdayjobs.com/Careers/job/Pune-India/Software-Intern_R1"
    API = "https://acme.wd1.myworkdayjobs.com/wday/cxs/acme/Careers/job/Pune-India/Software-Intern_R1"

    def check(self, code, text):
        job = dict(title="Software Intern", location="Pune", description="As listed.", wd_detail=self.API)
        with mock.patch.object(jf, "get", return_value=mock.Mock(status_code=code, text=text, json=lambda: json.loads(text))), mock.patch.object(jf.WorkdayTurns, "REST", 0):
            jf.workday_detail(job)
        return jf.check_workday(job)[0], job

    def test_the_address_comes_from_the_job_s_page(self):
        for page in (self.PAGE, self.PAGE + "/apply", self.PAGE + "?source=x", self.PAGE.replace("/Careers", "/en-US/Careers")):
            self.assertEqual(jf.workday_api(page), self.API)
        for page in ("https://acme.example/Careers/job/Pune/1", "https://acme.wd1.myworkdayjobs.com/Careers", "https://acme.notmyworkdayjobs.com/Careers/job/Pune/1", "", None):
            self.assertEqual(jf.workday_api(page), "")

    def test_a_posting_that_was_taken_down_has_closed(self):
        self.assertEqual(self.check(403, '{"errorCode":"S22","httpStatus":403,"message":"permission denied"}')[0], "CLOSED")
        self.assertEqual(self.check(404, '{"errorCode":"HTTP_404","httpStatus":404,"message":""}')[0], "CLOSED")

    def test_a_refused_check_says_nothing_about_the_job(self):
        self.assertNotEqual(self.check(403, "<html>Access denied</html>")[0], "CLOSED")
        status, job = self.check(429, "")
        self.assertEqual((status, job["description"]), ("LIVE (in feed)", "As listed."))

    def test_requests_to_a_group_of_servers_are_spaced_out(self):
        clock, sent, answers = [100.0], [], {}

        def ask(turns, site):
            """The site's answer, and how long after the last request to its group it was asked."""
            def send():
                sent.append((site, clock[0]))
                return mock.Mock(status_code=answers.get(site, 200))
            return getattr(turns.ask(site + ".myworkdayjobs.com", send), "status_code", None)
        with mock.patch.object(jf.time, "monotonic", side_effect=lambda: clock[0]), mock.patch.object(jf.time, "sleep", side_effect=lambda s: clock.__setitem__(0, clock[0] + s)):
            turns = jf.WorkdayTurns()
            self.assertEqual([ask(turns, s) for s in ("a.wd1", "b.wd1", "c.wd5")], [200] * 3)
            self.assertEqual(sent, [("a.wd1", 100), ("b.wd1", 100.5), ("c.wd5", 100.5)])  # wd5 is another group: no wait
            sent.clear()
            answers["a.wd1"] = 429
            self.assertEqual(ask(turns, "a.wd1"), 429)
            self.assertEqual([at for _, at in sent], [101, 111])  # refused: once more after a rest of 10 s
            self.assertEqual(ask(turns, "b.wd1"), 200)  # the next rest was 20 s, for the whole group
            self.assertEqual(sent[-1], ("b.wd1", 131))
            sent.clear()
            answers["b.wd1"] = 429
            while ask(turns, "b.wd1"):
                self.assertLess(len(sent), 10)
            self.assertEqual([at for _, at in sent], [131.5, 141.5, 161.5, 191.5])  # over two minutes of rest in all: left for the next run
            self.assertEqual((ask(turns, "a.wd1"), ask(turns, "c.wd5")), (None, 200))
        self.assertEqual(turns.report(), "wd1 3 answered, 6 refused, rested 130 s; wd5 2 answered")

    def test_a_companys_workday_list_is_read_whole(self):
        def company(total, refuse=()):
            """What the reader finds at a company with this many jobs in India, and the searches it made."""
            asked = []

            def post(url, payload):
                asked.append((payload["searchText"], payload["offset"], payload["limit"]))
                india = payload["appliedFacets"] == {"locationCountry": ["in"]}
                rows = [dict(title=f"Job {n}", externalPath=f"/job/{n}", locationsText="Pune, India", postedOn="Posted Today") for n in range(total)] if india else []
                body = dict(total=total, jobPostings=rows[payload["offset"]:payload["offset"] + payload["limit"]],
                            facets=[dict(facetParameter="locationCountry", values=[dict(descriptor="India", id="in")])])
                return mock.Mock(status_code=429 if len(asked) in refuse else 200, json=lambda: body)
            with mock.patch.object(jf, "post", side_effect=post), mock.patch.object(jf.time, "sleep"), mock.patch.object(jf.WorkdayTurns, "GAP", 0), mock.patch.object(jf.WorkdayTurns, "REST", 0):
                try:
                    return len(jf.fetch_workday("acme.wd1.myworkdayjobs.com|acme|Careers", {"Pune": ["pune"]})), asked
                except RuntimeError as e:
                    return str(e), asked
        self.assertEqual(company(45), (45, [("", 0, 1), ("", 0, 20), ("", 20, 20), ("", 40, 20)]))
        self.assertEqual(company(3), (3, [("", 0, 1), ("", 0, 20)]))
        self.assertEqual(company(0), (0, [("", 0, 1), ("", 0, 20)]))
        self.assertEqual(company(400)[0], 400)
        found, asked = company(401)  # a longer list takes more requests than searching it
        self.assertEqual({term for term, _, _ in asked[2:]}, set(jf.ROLE_SEARCH_TERMS))
        self.assertEqual(len(asked), 2 + 15)
        self.assertEqual(company(45, refuse=(3,))[0], 45)  # refused once: asked again
        self.assertEqual(company(45, refuse=(3, 4)), (20, [("", 0, 1), ("", 0, 20), ("", 20, 20), ("", 20, 20)]))  # twice: keeps what it has
        self.assertEqual(company(45, refuse=(1, 2))[0], "Workday HTTP 429")

    def test_a_list_that_is_refused_part_way_is_not_called_complete(self):
        def post(url, body, **kw):
            page = body["offset"] // 20
            jobs = [dict(title=f"Engineer {page}-{n}", externalPath=f"/job/{page}-{n}", locationsText="Pune", postedOn="Posted Today") for n in range(20)]
            return mock.Mock(status_code=429 if page == 2 else 200, json=lambda: dict(total=60, jobPostings=jobs[:body["limit"]], facets=[]))
        with mock.patch.object(jf, "post", side_effect=post), mock.patch.object(jf.WorkdayTurns, "GAP", 0), mock.patch.object(jf.WorkdayTurns, "REST", 0):
            jobs = jf.fetch_workday("acme.wd1.myworkdayjobs.com|acme|x", {"Pune": ["pune"]})
        self.assertEqual((len(jobs), isinstance(jobs, jf.PartOfAList)), (40, True))

    def test_the_closing_date_is_kept(self):
        info = dict(jobDescription="<p>A six month internship.</p>", canApply=True, endDate="2026-12-31", startDate="2026-12-22", location="Pune")
        status, job = self.check(200, json.dumps({"jobPostingInfo": info}))
        self.assertEqual((status, job["closes"], job["posted"]), ("LIVE", "2026-12-31", dt.date(2026, 12, 22)))

    def test_a_job_is_gone_as_its_end_date_begins(self):
        self.assertEqual((jf.last_day(dict(closes="2027-01-01")), jf.last_day(dict(closes="")), jf.last_day({})), ("2026-12-31", "", ""))
        day = lambda n: dict(closes=(jf.today() + dt.timedelta(days=n)).isoformat())  # noqa: E731
        self.assertEqual([jf.has_ended(x) for x in (day(-1), day(0), day(1), {}, dict(closes=""))], [True, True, False, False, False])


@unittest.skipUnless(duckdb, "needs the duckdb package")
class OpenJobsList(unittest.TestCase):
    """The reader for Stapply's list, run on a small file made here instead of the real one."""
    CFG = dict(companies={"Acme": {}}, tech_parks={}, other_offices={}, roles={"Software Engineer": ["software engineer"]}, exclude_title_words=["senior"],
               cities={"Pune": ["pune"], "Chennai": ["chennai"]}, accept_remote_india=True, accept_india_unspecified=True, open_jobs={"kinds": ["workday"]})
    NEW, OLD = (dt.date.today() - dt.timedelta(days=5)).isoformat(), (dt.date.today() - dt.timedelta(days=200)).isoformat()

    def read(self, *jobs, parquet=None, stale=None):
        names = ["title", "company", "location", "country_iso", "posted_at", "uuid", "url", "description", "application_deadline", "experience"]
        base = dict(title="Software Engineer Intern", company="Acme Pvt. Ltd.", location="Pune, India", country_iso="IN", posted_at=self.NEW, uuid=None, url="https://acme.wd1.myworkdayjobs.com/x/job/1", description="Join us for a six month internship.",
                    application_deadline=None, experience=None)
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, "jobs.parquet").replace("\\", "/")
            with duckdb.connect() as db:
                db.execute(f"CREATE TABLE jobs ({', '.join(n + ' VARCHAR' for n in names)})")
                db.executemany(f"INSERT INTO jobs VALUES ({', '.join('?' * len(names))})", [[dict(base, **j)[n] for n in names] for j in jobs])
                db.execute(f"COPY jobs TO '{path}' (FORMAT parquet)")
            answer = mock.Mock(json=lambda: {"by_ats": {"workday": {"parquet": parquet or path, "columns": names}}, "stale_sources": stale or {}})
            with mock.patch.object(jf, "get", return_value=answer):
                return jf.read_dataset(self.CFG, log=lambda *a: None)

    def test_a_fresher_role_is_taken(self):
        jobs, rows = self.read({})
        self.assertEqual([(j["company"], j["title"], j["cities"], j["via"], j["source"]) for j in jobs], [("Acme", "Software Engineer Intern", ["Pune"], "stapply:workday", "Workday, via Stapply")])
        self.assertEqual([(r["status"], r["matched"]) for r in rows], [("ok", 1)])

    def test_other_jobs_are_left_out(self):
        jobs, _ = self.read(dict(title="Software Engineer", description="Requirements\n5+ years of experience in software development, not for freshers."), dict(location="Austin, Texas", country_iso="US"),
                            dict(company="Bright Staffing Services"), dict(posted_at=self.OLD), dict(description="Internship. Pay a registration fee to confirm your seat."),
                            dict(title="Marketing Intern"), dict(title="Senior Software Engineer"), dict(url="http://insecure.example/job/1"))
        self.assertEqual(jobs, [])

    def test_one_role_listed_per_city_is_one_opening(self):
        for more in ({}, dict(experience="0-1")):  # some job systems give the years in a field of their own
            jobs, _ = self.read(more, dict(more, location="Chennai, India", url="https://acme.wd1.myworkdayjobs.com/x/job/2"))
            self.assertEqual([sorted(j["cities"]) for j in jobs], [["Chennai", "Pune"]])

    def test_a_date_is_never_made_up(self):
        # the id holds the time the list first had the job: useful for its age, but not the day it was posted
        day = dt.datetime.now(dt.timezone.utc) - dt.timedelta(days=9)
        stamp = f"{int(day.timestamp() * 1000):012x}"
        jobs, _ = self.read(dict(posted_at=None, uuid=f"{stamp[:8]}-{stamp[8:]}-7000-8000-000000000000"))
        self.assertEqual([(j["posted"], j["first_seen"]) for j in jobs], [(None, day.date().isoformat())])
        self.assertNotIn("first_seen", self.read({})[0][0])

    def test_a_role_past_its_closing_date_is_left_out(self):
        day = lambda n: (jf.today() + dt.timedelta(days=n)).isoformat()  # noqa: E731
        jobs, _ = self.read(dict(application_deadline=day(3) + "T00:00:00+00:00"), dict(title="Software Engineer Trainee", application_deadline=day(0), url="https://acme.wd1.myworkdayjobs.com/x/job/2"))
        self.assertEqual([(j["title"], j["closes"]) for j in jobs], [("Software Engineer Intern", day(3))])

    def test_every_opening_of_our_own_companies_is_brought(self):
        senior = dict(title="Software Engineer 3", description="Requirements\n8+ years of experience in Java", url="https://acme.wd1.myworkdayjobs.com/careers/job/Pune/Senior_R9/apply")
        with mock.patch.dict(self.CFG, companies={"Acme Ltd": {"ats": ["workday:acme.wd1.myworkdayjobs.com|acme|Careers"]}}):
            jobs, rows = self.read(dict(company="Acme Talent"), senior, dict(senior, url="https://other.wd1.myworkdayjobs.com/careers/job/Pune/Senior_R9"), dict(senior, title="Baker", url=senior["url"] + "2"))
        self.assertEqual([(j["company"], j["title"], j["_fits"], j["_standin"]) for j in jobs], [("Acme Ltd", "Software Engineer Intern", True, True), ("Acme Ltd", "Software Engineer 3", False, True)])
        self.assertEqual(jobs[1]["apply_url"], "https://acme.wd1.myworkdayjobs.com/en-US/Careers/job/Pune/Senior_R9")  # as the company's own list has it
        self.assertEqual(rows[0]["matched"], 1)  # the ones for freshers

    def test_two_jobs_that_open_with_the_same_introduction_are_both_kept(self):
        about = "Acme makes software for shops. " * 40
        jobs, _ = self.read(dict(title="Software Engineer", description=about + "\nRequirements\n0-1 years of experience in Java", url="https://acme.wd1.myworkdayjobs.com/x/job/1"),
                            dict(title="Software Engineer", description=about + "\nRequirements\n1 year of experience in Python", url="https://acme.wd1.myworkdayjobs.com/x/job/2"),
                            dict(title="Software Engineer", description=about + "\nRequirements\n0-1 years of experience in Java", url="https://acme.wd1.myworkdayjobs.com/x/job/3", location="Chennai, India"))
        self.assertEqual([(j["url"][-1], j["cities"]) for j in jobs], [("1", ["Pune", "Chennai"]), ("2", ["Pune"])])  # the third is the first one again, in another city

    def test_a_file_that_cannot_be_read_does_not_stop_the_run(self):
        jobs, rows = self.read({}, parquet="no-such-file.parquet")
        self.assertEqual((jobs, [r["status"] for r in rows]), ([], ["error"]))

    def test_an_old_copy_is_not_used(self):
        jobs, rows = self.read({}, stale={"workday": "2026-12-12"})
        self.assertEqual((jobs, [r["status"] for r in rows]), ([], ["not read"]))


class SharedList(unittest.TestCase):
    """The small file the website's run writes and every other run reads."""
    TEXT = ("About us\nWe were founded 30 years ago and love our people.\nRequirements\n0-2 years of experience in Java. Write to hr@acme.example or call 98765 43210 about the 2027 batch.\n"
            "B.Tech in Computer Science\nYou will build great things with a great team.")
    JOB = dict(title="Software Engineer", company="Acme", location="Pune, India", cities=["Pune", "Chennai"], where="Pune, Chennai", role_family="Software Engineer", url="https://acme.example/1",
               apply_url="https://acme.example/1", posted=dt.date(2026, 12, 20), description=TEXT, source="Workday, via Stapply", via="stapply:workday")

    def read(self, cities=("Pune",), days_old=0, **profile):
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, jf.OPEN_JOBS_FILE)
            jf.share_open_jobs([self.JOB], [dict(feed="workday", status="ok"), dict(feed="oracle", status="error")], path)
            with open(path, encoding="utf-8") as f:
                self.shared = json.load(f)
        self.shared["date"] = (jf.today() - dt.timedelta(days=days_old)).isoformat()
        with mock.patch.object(jf, "get", return_value=mock.Mock(json=lambda: self.shared)):
            return jf.read_open_jobs(dict(open_jobs={"url": "https://site.example/list.json"}), list(cities), lambda t: "Software Engineer", dict(FRESHER, **profile), "", log=lambda *a: None)

    def test_it_reads_what_was_shared(self):
        jobs, rows, covered = self.read()
        self.assertEqual([(j["title"], j["cities"], j["where"], j["posted"]) for j in jobs], [("Software Engineer", ["Pune"], "Pune", dt.date(2026, 12, 20))])
        self.assertEqual(([r["status"] for r in rows], covered), (["ok"], ["workday"]))
        self.assertEqual(self.read(cities=["Mumbai"])[0], [])

    def test_each_run_judges_for_its_own_profile(self):
        self.assertEqual(len(self.read()[0]), 1)
        self.assertEqual(self.read(graduation_year=2025)[0], [])  # the posting is for the 2027 batch

    def test_a_day_when_nothing_could_be_read_keeps_the_last_list(self):
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, jf.OPEN_JOBS_FILE)
            for jobs, status, left in (([dict(self.JOB)], "ok", 1), ([], "error", 1), ([], "ok", 0)):
                with mock.patch.object(jf, "read_dataset", return_value=(jobs, [dict(feed="workday", status=status)])):
                    jf.read_open_jobs(dict(open_jobs={"read_dataset": True}), ["Pune"], lambda t: "Software Engineer", FRESHER, folder)
                with open(path, encoding="utf-8") as f:
                    self.assertEqual(len(json.load(f)["jobs"]), left)

    def test_a_role_past_its_closing_date_is_not_used(self):
        for days, left in ((1, 1), (0, 0)):  # today is the last day; it was yesterday
            with mock.patch.dict(self.JOB, closes=(jf.today() + dt.timedelta(days=days)).isoformat()):
                self.assertEqual(len(self.read()[0]), left)

    def test_an_old_or_missing_list_is_not_trusted(self):
        jobs, rows, covered = self.read(days_old=5)
        self.assertEqual((jobs, rows[0]["status"], covered), ([], "not read", []))
        with mock.patch.object(jf, "get", side_effect=OSError("no network")):
            self.assertEqual(jf.read_shared_list("https://site.example/list.json")[1][0]["status"], "error")

    def test_other_openings_are_only_for_runs_that_could_not_read_the_company(self):
        other = dict(self.JOB, title="Software Engineer 2", description="Requirements\n5+ years of experience in Java", url="https://acme.wd1.myworkdayjobs.com/en-US/x/job/2", _fits=False, _standin=True)
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, jf.OPEN_JOBS_FILE)
            jf.share_open_jobs([self.JOB, other, dict(other, title="Senior Software Engineer")], [dict(feed="workday", status="ok")], path)
            with open(path, encoding="utf-8") as f:
                shared = json.load(f)
        self.assertEqual(([j["title"] for j in shared["jobs"]], [j["title"] for j in shared["others"]]), (["Software Engineer"], ["Software Engineer 2"]))
        for refused, titles in (((), ["Software Engineer"]), ({"Acme"}, ["Software Engineer", "Software Engineer 2"])):
            with mock.patch.object(jf, "get", return_value=mock.Mock(json=lambda: json.loads(json.dumps(shared)))):
                jobs = jf.read_open_jobs(dict(open_jobs={"url": "https://site.example/list.json"}), ["Pune"], lambda t: "Software Engineer", FRESHER, "", log=lambda *a: None, refused=refused)[0]
            self.assertEqual([(j["title"], j["_no_check"]) for j in jobs], [(t, t != "Software Engineer") for t in titles])

    def test_only_the_deciding_lines_are_shared(self):
        self.read()
        text = self.shared["jobs"][0]["description"]
        for private in ("@", "98765", "great team"):
            self.assertNotIn(private, text)
        for year in (2026, 2027):
            self.assertEqual(jf.assess("Software Engineer", text, dict(FRESHER, graduation_year=year))["fit"], jf.assess("Software Engineer", self.TEXT, dict(FRESHER, graduation_year=year))["fit"])
        self.assertEqual(jf.assess("Software Engineer Intern", jf.brief("Join our team."), FRESHER)["fit"], "Apply")  # read, and it asks for nothing


class AWholeRun(unittest.TestCase):
    """A run on roles from the open jobs list only, with made-up answers instead of the internet."""
    CFG = dict(profile=FRESHER, companies={}, tech_parks={}, other_offices={}, fresher_programmes=[], roles={"Software Engineer": ["software engineer"]}, exclude_title_words=["senior"],
               cities={"Pune": ["pune"]}, open_jobs={"url": "https://site.example/list.json"})
    WORKDAY = "https://acme.wd1.myworkdayjobs.com/Careers/job/Pune/"

    def run_with(self, answers, folder, **more):
        """Statuses by link after a run on one role per link; `answers` holds what each link answers (an error is raised)."""
        jobs = [dict(title=f"Software Engineer Intern {n}", company=f"Acme {n}", location="Pune, India", cities=["Pune"], where="Pune", role_family="Software Engineer", url=url, apply_url=url, posted=None,
                     description="An internship.", source="Workday, via Stapply", via="stapply:workday", **more) for n, url in enumerate(answers)]
        shared = dict(date=jf.today().isoformat(), read=["workday"], jobs=jobs)

        def get(url, **kw):
            if url.endswith("list.json"):
                return mock.Mock(json=lambda: json.loads(json.dumps(shared)))
            code, text = next(a for link, a in answers.items() if url.endswith(link.rsplit("/", 1)[1]))
            if code is None:
                raise jf.requests.exceptions.SSLError(text)
            return mock.Mock(status_code=code, text=text, url=url, headers={"content-type": "text/html"}, json=lambda: json.loads(text))
        with mock.patch.object(jf, "get", side_effect=get), mock.patch.object(jf.WorkdayTurns, "GAP", 0), mock.patch.object(jf.WorkdayTurns, "REST", 0):
            result = jf.run_search(self.CFG, probe=False, data_dir=folder, log=lambda *a: None)
        return {j["url"]: (j["link_status"], j["closes"]) for j in result["jobs"]}

    def test_each_role_gets_an_honest_link_status(self):
        info = json.dumps({"jobPostingInfo": dict(jobDescription="An internship.", canApply=True, endDate="2099-01-31", location="Pune")})
        answers = {self.WORKDAY + "Open_R1": (200, info), self.WORKDAY + "Gone_R2": (403, '{"errorCode":"S22","httpStatus":403}'), self.WORKDAY + "Busy_R3": (429, ""),
                   "https://other.example/jobs/open": (200, "Apply now"), "https://other.example/jobs/filled": (200, "This job is no longer available"),
                   "https://other.example/jobs/certificate": (None, "certificate verify failed")}  # our check failed, not the job
        with tempfile.TemporaryDirectory() as folder:
            seen = self.run_with(answers, folder)
        self.assertEqual({link.rsplit("/", 1)[1]: seen.get(link) for link in answers}, dict(Open_R1=("LIVE", "2099-01-31"), Gone_R2=("CLOSED", ""), Busy_R3=("LIVE (in feed)", ""), open=("LIVE", ""),
                                                                                           filled=("CLOSED", ""), certificate=("LIVE (in feed)", "")))

    def run_feeds(self, feeds, folder, answer, ends="2099-01-31", **posted):
        """Jobs by link after a run on companies' own Workday lists ({company: [titles]}); `answer(n)` gives the nth answer's code."""
        info, asked = json.dumps({"jobPostingInfo": dict(jobDescription="Requirements\n0-1 years of experience in Java", canApply=True, location="Pune", endDate=ends)}), []

        def feed(spec, *rest):
            host, name, _ = spec.split("|")
            return [dict(title=t, location="2 Locations", url=f"https://{host}/x/job/{t}", apply_url="", posted=posted.get("posted"), description="", source="Workday", _india_only=True,
                         wd_detail=f"https://{host}/wday/cxs/{name}/x/job/{t}") for t in feeds[name]]

        def get(url, **kw):
            asked.append(url.rsplit("/", 1)[1])
            return mock.Mock(status_code=answer(len(asked)), text=info, json=lambda: json.loads(info))
        cfg = dict(self.CFG, open_jobs={}, companies={n: {"ats": [f"workday:{n}.wd1.myworkdayjobs.com|{n}|x"]} for n in feeds})
        with mock.patch.object(jf, "get", side_effect=get), mock.patch.object(jf, "fetch_workday", side_effect=feed), mock.patch.object(jf.WorkdayTurns, "GAP", 0), mock.patch.object(jf.WorkdayTurns, "REST", 0):
            jobs = jf.run_search(cfg, probe=False, data_dir=folder, log=lambda *a: None)["jobs"]
        return {j["title"]: j for j in jobs}, asked

    def test_fresher_postings_are_read_before_workday_refuses(self):
        feeds = {"big": [f"Software Engineer {n}" for n in "ABCDEF"], "small": ["Software Engineer G", "Software Engineer Intern", "Junior Software Engineer"]}
        with tempfile.TemporaryDirectory() as folder:
            jobs, asked = self.run_feeds(feeds, folder, lambda n: 200 if n <= 2 else 429)  # stops answering after two
        self.assertEqual(sorted(asked[:2]), ["Junior Software Engineer", "Software Engineer Intern"])
        self.assertEqual({(jobs[t]["fit"], jobs[t]["link_status"], jobs[t]["where"]) for t in asked[:2]}, {("Apply", "LIVE", "Pune")})
        self.assertEqual(len(asked), 2 + 2 * 2)  # and it isn't pushed: a site that refuses twice is left alone

    def test_a_posting_read_lately_is_not_asked_for_again(self):
        feeds, today = {"acme": ["Software Engineer A", "Software Engineer Intern"]}, jf.today()
        with tempfile.TemporaryDirectory() as folder:
            first, asked = self.run_feeds(feeds, folder, lambda n: 200)
            self.assertEqual(len(asked), 2)

            def later(days, answer=lambda n: 200, **posted):
                with mock.patch.object(jf, "today", return_value=today + jf.dt.timedelta(days=days)):
                    return self.run_feeds(feeds, folder, answer, **posted)
            jobs, asked = later(3)
            self.assertEqual(asked, [])
            for title, j in jobs.items():
                self.assertEqual((j["link_status"], j["link_note"], j["closes"]), ("LIVE", "on the company's own job list today", "2099-01-31"))
                self.assertEqual({k: j[k] for k in ("fit", "why", "where", "location")}, {k: first[title][k] for k in ("fit", "why", "where", "location")})
            self.assertEqual(len(later(4, posted=today + jf.dt.timedelta(days=4))[1]), 2)  # posted again since: it may say something else now
            feeds["acme"].pop(0)
            jobs, asked = later(5, lambda n: 404)  # no longer on the company's list: asked, and it's gone
            self.assertEqual((asked, list(jobs)), (["Software Engineer A"], ["Software Engineer Intern"]))
            self.assertEqual(later(4 + jf.WORKDAY_REREAD_DAYS)[1], ["Software Engineer Intern"])  # two weeks after the last read

    def test_a_moved_last_day_is_noticed(self):
        feeds, days = {"acme": ["Software Engineer Intern"]}, [jf.today() + jf.dt.timedelta(days=n) for n in range(31)]
        with tempfile.TemporaryDirectory() as folder:
            self.run_feeds(feeds, folder, lambda n: 200, ends=days[3].isoformat())
            for later, asks, ends in ((2, 0, 3), (3, 1, 30)):  # still on the company's list on the day it should have ended
                with mock.patch.object(jf, "today", return_value=days[later]):
                    jobs, asked = self.run_feeds(feeds, folder, lambda n: 200, ends=days[30].isoformat())
                self.assertEqual((len(asked), jobs["Software Engineer Intern"]["closes"]), (asks, days[ends].isoformat()))

    def test_the_open_list_stands_in_for_a_company_that_refuses(self):
        def job(n, text):
            url = f"https://acme.wd1.myworkdayjobs.com/en-US/x/job/{n}"
            return dict(title=n, company="acme", location="Pune", cities=["Pune"], where="Pune", role_family="Software Engineer", url=url, apply_url=url, posted=None, description=text, source="Workday, via Stapply", via="stapply:workday")
        junior, mid = job("Software Engineer Intern", "An internship."), job("Software Engineer", "Requirements\n4+ years of experience in Java")
        shared, asked = dict(date=jf.today().isoformat(), read=["workday"], jobs=[dict(junior, standin=True)], others=[mid]), []

        def get(url, **kw):
            if url.endswith("list.json"):
                return mock.Mock(json=lambda: json.loads(json.dumps(shared)))
            asked.append(url.rsplit("/", 1)[1])
            return mock.Mock(status_code=429, text="")
        cfg = dict(self.CFG, companies={"acme": {"ats": ["workday:acme.wd1.myworkdayjobs.com|acme|x"]}})
        with tempfile.TemporaryDirectory() as folder:
            with mock.patch.object(jf, "today", return_value=jf.today() - jf.dt.timedelta(days=4)):  # the company's own list was read then
                self.run_feeds({"acme": ["Software Engineer", "Software Engineer Intern", "Software Engineer in Test"]}, folder, lambda n: 200)
            with mock.patch.object(jf, "get", side_effect=get), mock.patch.object(jf, "fetch_workday", side_effect=RuntimeError("Workday HTTP 429")), \
                    mock.patch.object(jf.WorkdayTurns, "GAP", 0), mock.patch.object(jf.WorkdayTurns, "REST", 0):
                result = jf.run_search(cfg, probe=False, data_dir=folder, log=lambda *a: None)
        self.assertEqual(sorted((j["title"], j["fit"], j["link_status"]) for j in result["jobs"]), [("Software Engineer", "Not eligible", "LIVE (in feed)"), ("Software Engineer Intern", "Apply", "LIVE (in feed)")])
        self.assertEqual(set(asked), {"Software Engineer Intern"})  # the site refused, so only the role worth applying to is checked
        self.assertEqual([(r["status"], r["matched"]) for r in result["runlog"] if r["source"] == "workday" and r["company"] == "acme"], [("ok", 2)])

    def test_a_list_cut_short_closes_nothing(self):
        cfg = dict(self.CFG, open_jobs={}, companies={"acme": {"ats": ["workday:acme.wd1.myworkdayjobs.com|acme|x"]}})
        with tempfile.TemporaryDirectory() as folder:
            self.run_feeds({"acme": ["Software Engineer A", "Software Engineer B"]}, folder, lambda n: 200)
            with mock.patch.object(jf, "get", return_value=mock.Mock(status_code=429, text="")), mock.patch.object(jf, "fetch_workday", return_value=jf.PartOfAList()), \
                    mock.patch.object(jf.WorkdayTurns, "GAP", 0), mock.patch.object(jf.WorkdayTurns, "REST", 0):
                result = jf.run_search(cfg, probe=False, data_dir=folder, log=lambda *a: None)
        self.assertEqual({(j["title"], j["link_status"]) for j in result["jobs"]}, {("Software Engineer A", "LIKELY LIVE"), ("Software Engineer B", "LIKELY LIVE")})
        self.assertEqual([r["status"] for r in result["runlog"]], ["partial"])

    def test_of_two_postings_with_one_title_the_one_for_freshers_is_shown(self):
        texts = {"New": "Requirements\n6+ years of experience in Java", "Old": "Requirements\n0-1 years of experience in Java"}
        feed = [dict(title="Software Engineer", location="Pune", url=f"https://boards.example/{n}", apply_url="", posted=jf.today() - jf.dt.timedelta(days=d), description=texts[n], source="Greenhouse") for n, d in (("New", 1), ("Old", 20))]
        cfg = dict(self.CFG, open_jobs={}, companies={"Acme": {"ats": ["greenhouse:acme"]}})
        with tempfile.TemporaryDirectory() as folder, mock.patch.dict(jf.FETCHERS, greenhouse=lambda slug: feed), mock.patch.object(jf, "check_link", return_value=("LIVE", "", "")):
            jobs = jf.run_search(cfg, probe=False, data_dir=folder, log=lambda *a: None)["jobs"]
        self.assertEqual([(j["url"][-3:], j["fit"]) for j in jobs], [("Old", "Apply")])
        self.assertIn("1 more posting", jobs[0]["link_note"])

    def test_a_mistyped_company_does_not_stop_the_run(self):
        cfg = dict(self.CFG, open_jobs={}, companies={"Oops": {"ats": ["workday:acme"]}})
        with tempfile.TemporaryDirectory() as folder:
            log = jf.run_search(cfg, probe=False, data_dir=folder, log=lambda *a: None)["runlog"]
        self.assertEqual([(r["company"], r["status"]) for r in log], [("Oops", "error")])


class YearsInBusiness(unittest.TestCase):
    """"in business" is company history only after a number of years, not in "experience in Business Analysis"."""

    def fit(self, line):
        import jobfinder
        return jobfinder.assess("Associate Business Analyst", "Requirements\n" + line, dict(degree_level="bachelor", graduation_year=2027, experience_years=0))["fit"]

    def test_years_of_business_work_count(self):
        for line in ("3-5 years of experience in Business Analysis, Business Intelligence or a related role.",
                     "Master's/Bachelor's degree with 2 - 4 years of experience in Business, Engineering, IT or related field",
                     "8+ years in business intelligence", "We are hiring a Software Engineer (2-5 years of experience) to own this platform."):
            self.assertEqual(self.fit(line), "Not eligible", line)

    def test_company_history_does_not(self):
        for line in ("With 30 years in business, our experience is unmatched.", "We have been in business for 25 years and have deep industry experience."):
            self.assertEqual(self.fit(line), "Apply", line)


class OnlyPreferred(unittest.TestCase):
    """"Preferred" takes back its own part of a line, not the years asked in the rest of it."""

    def verdict(self, line, title="Software Engineer"):
        import jobfinder
        return jobfinder.assess(title, line if "\n" in line else "Requirements\n" + line, dict(degree_level="bachelor", graduation_year=2027, experience_years=0))

    def test_years_next_to_a_preference_still_count(self):
        for line in ("2+ years of development experience (PHP is preferred)",
                     "3+ years experience in programming market research surveys in Qualtrics (strongly preferred) or another online survey platform",
                     "3-6 years of coding experience in preferred programming language.",
                     "10+ years shipping full-stack products end-to-end (front-end + back-end + APIs) — startup or 0→1 experience strongly preferred.",
                     "Minimum of 3+ years experience in developing solutions with at least 2+ years using NLP with Deep Learning preferred.",
                     "4+ years of relevant working experience, with experience working as an AI / ML Operations Engineer a plus",
                     "A minimum of three years of demonstrated experience supporting a Manufacturing Execution System, Werum PAS-X would be an advantage.",
                     "Must have skills : SAP Good to have skills : NA Minimum 5 year(s) of experience is required Educational Qualification : 15 years full time education"):
            self.assertEqual(self.verdict(line)["fit"], "Not eligible", line)

    def test_years_that_are_only_preferred_do_not_block(self):
        for line in ("2+ years of experience in Master Data, Data Governance, Service Operations, or a related field preferred.",
                     "Preferred - 7+ years of software engineering experience", "3+ years of experience in data analytics (preferred)",
                     "3-5 years of experience in Java, Spring and Hibernate is preferred", "Preferred Qualifications: 4+ years of experience with location-based technologies"):
            self.assertEqual(self.verdict(line)["fit"], "Maybe", line)

    def test_a_junior_title_that_would_like_years_is_a_stretch(self):
        v = self.verdict("Requirements\nGood SQL\nPreferred Qualifications\n2-4 years of strong hands-on experience in DevSecOps", "Jr. DevOps Engineer")
        self.assertEqual((v["fit"], v["why"]), ("Stretch", "would like 2-4 yrs of experience, though it isn't required"))
        self.assertEqual(self.verdict("Requirements\nFreshers are welcome\nPreferred Qualifications\n2+ years of experience in testing", "Jr. DevOps Engineer")["fit"], "Apply")

    def test_a_posting_in_one_long_line(self):
        skills = "Strong programming skills in Java, Python, Go or Shell Hands-on work with monitoring and incident tools Clear communication with other teams "
        ask, wish = "Required Qualifications 10+ years of experience operating production platforms " + skills, "Nice to Have Experience with SRE frameworks and error budgets"
        self.assertEqual(self.verdict(ask + skills + wish)["fit"], "Not eligible")
        self.assertEqual(self.verdict("Exp Range 0-1 yr React and .NET development " + skills + skills + "Deployment knowledge on Azure desirable")["fit"], "Apply")
        self.assertEqual(self.verdict("Good analytical skills " + skills + skills + "Preferred Qualifications: 5+ years of experience in banking")["fit"], "Maybe")

    def test_degrees_next_to_a_preference(self):
        self.assertEqual(self.verdict("Master's degree in Computer Science required, PhD preferred")["why"], "needs a Master's or PhD")
        self.assertNotEqual(self.verdict("Bachelor's degree in Computer Science, Master's preferred")["fit"], "Not eligible")
        self.assertNotEqual(self.verdict("Master's degree in Statistics, Machine Learning is preferred")["fit"], "Not eligible")

    def test_each_degree_has_its_own_years(self):
        self.assertEqual(self.verdict("Master's Level Degree or work experience of 0 years , Bachelor's Level Degree or work experience of 1 years")["fit"], "Stretch")
        self.assertEqual(self.verdict("Typically requires a degree and 2-4 years experience; or no degree and 6-8 years combined education and equivalent work experience "
                                      "(typically 1 year experience = 1 year education).")["exp_text"], "2-4 yrs")

    def test_numbers_that_are_not_experience(self):
        for line in ("Experience: Less than 1 year 1+ years 3+ years 5+ years 7+ years 10+ years Other", "Educational Qualification : 15 years full time education",
                     "Bachelor's degree, cumulative 3.0/4.0 GPA or higher (for recent graduates)"):
            self.assertNotEqual(self.verdict(line)["fit"], "Not eligible", line)
        self.assertEqual(self.verdict("Bachelor's in Data Science 3+ years of professional experience in data science roles Cumulative 3.0/4.0 GPA or higher (for recent graduates)")["fit"], "Not eligible")


if __name__ == "__main__":
    unittest.main()
