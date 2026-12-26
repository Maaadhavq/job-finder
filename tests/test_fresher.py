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
from urllib.parse import unquote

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
                     "Whether you are looking for a career change or are a recent graduate, we have opportunities for you.", "Entry-level certifications such as CompTIA Security+ are a plus."):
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

    def test_years_after_a_part_about_the_company(self):
        about, years = "About Acme:\nWe make payments simple for 90 markets.\n", "3+ years of work experience in building data science solutions"
        for text in ("Requirements to be successful in this role:\nA degree in Statistics.\nShould have " + years, "What we need to see:\nYou have " + years, "Candidates must have " + years,
                     "We are looking for a data scientist with " + years):  # the last two without any heading
            self.assertEqual(fit("Data Scientist 1", about + text), "Not eligible", text)
        for text in ("With nearly 50 years of experience, we modernise IT.", "Our founders have more than 20 years of combined experience, and we expect to grow.", "What we can offer you:\nA mentor with 10+ years of experience"):
            self.assertEqual(fit("Data Scientist 1", about + text), "Apply", text)

    def test_batches_that_leave_you_out(self):
        for text in ("You are a CS/IT graduate from the 2025 or 2026 batch\nHave a CGPA of 7 or above", "a CS/IT graduate from the 2025 or 2026 batch Have a CGPA of 7 or above",  # Loyalty Juggernaut
                     "Only 2026 graduates, and candidates with an internship are preferred", "We hire 2026 graduates and those with an internship are preferred",
                     "Currently enrolled in a Bachelor's or Master's Degree in Computer Science -Year of Graduation 2028\nPreferred qualifications\n- Java"):  # Amazon
            self.assertEqual(fit("SDE I Intern", text), "Not eligible", text)
        for text in ("Freshers. Pass Out candidates of 2024/2025 batch will be preferred for this role.", "Freshers welcome. 2026 batch preferred.",
                     "Freshers graduating in 2026 or later.", "Freshers of the 2025 batch and onwards can apply.", "Freshers: class of 2026 or after."):
            self.assertEqual(fit("Software Engineer", text), "Apply", text)

    def test_experience_asked_without_a_number(self):
        for text in ("Must have experience in Order Management System (OMS).", "Relevant U.S. Tax experience in preparation of 1120/1065 returns is mandatory.",  # Blue Yonder, Thomson Reuters
                     "Experience in Performance Analysis and Tuning of storage subsystems is mandatory.",  # Genpact
                     "Strong hands-on experience in COBOL programming and IBM AS400 platforms.", "Proven experience as a Platform Engineer or in a similar role"):  # MetLife, NationsBenefits
            self.assertEqual([fit(x, "Requirements\n" + text) for x in ("Associate Software Engineer", "Software Engineer Intern")], ["Stretch", "Apply"], text)
            long = "\n".join(["Requirements"] + ["You work well with others and like to learn new things every day."] * 40 + [text])
            self.assertEqual(fit("Associate Software Engineer", jf.brief(long, "Associate Software Engineer")), "Stretch", text)
        for text in ("Good communication is mandatory. Experience in Python is a plus.", "Experience working independently and collaborating across teams is required."):
            self.assertEqual(fit("Associate Software Engineer", "Requirements\n" + text), "Apply", text)

    def test_a_walk_in_day_that_is_over(self):  # Rentokil Initial
        day = jf.today()
        name = lambda d: f"{d.day} {d.strftime('%B')}"
        for days, over in ((-3, True), (0, False), (3, False)):
            when = day + dt.timedelta(days=days)
            job = {"title": f"Walk In Drive - Trainee RPA Developer ({name(when)})", "posted": day - dt.timedelta(days=5)}
            self.assertEqual(jf.has_ended(job), over and when.year == job["posted"].year, name(when))
        self.assertFalse(jf.has_ended({"title": "Walk-in Interview", "posted": day}))
        self.assertFalse(jf.has_ended({"title": "Software Engineer - 1 January batch", "posted": "2026-01-01"}))

    def test_labels_after_a_nice_to_have_part(self):
        pwc = "Mandatory skill sets:\nSAP ABAP\nPreferred skill sets:\nSAP ABAP\nYears of experience required:\n{}\nEducation qualification:\nBE/B.Tech/MBA"
        self.assertEqual([fit("IN_Associate_SAP ABAP", pwc.format(y)) for y in ("2 yrs+", "0-1 yrs", "Fresher")], ["Not eligible", "Apply", "Apply"])
        boeing = "Preferred Qualifications (Desired Skills/Experience) :\nEducation/experience typically acquired through advanced technical education (e.g. Bachelor) and typically 4 or more years' related work experience"
        self.assertEqual(fit("Associate Software Engineer", boeing), "Not eligible")
        self.assertEqual(fit("Associate Software Engineer", "Preferred skill sets:\n4 years of experience in Java"), "Stretch")

    def test_a_minimum_counts_for_more_than_less_than(self):  # RTX
        grade = "Typically requires a University Degree or equivalent experience and less than 2 years prior relevant experience."
        asked = "Bachelor's degree in Computer Science, with minimum of 2+ years of Quality Assurance experience."
        self.assertEqual([fit("Testing Engineer", x) for x in (grade, asked + "\n" + grade, grade + "\n" + asked)], ["Apply", "Not eligible", "Not eligible"])

    def test_a_branch_named_after_engineering_graduate(self):
        text = "An Ideal Candidate 2027 Engineering graduate from ECE/EEE/Mechanical stream with a minimum CGPA of 7.5;"  # Loyalty Juggernaut
        a = jf.assess("Business Analyst", text, FRESHER)
        self.assertEqual((a["fit"], a["evidence"]), ("Stretch", text))  # quoted word for word
        for x in ("2027 Engineering graduate from CSE/ECE/EEE stream", "2027 Engineering graduates from any stream"):
            self.assertEqual(fit("Business Analyst", x), "Apply", x)
        # Coface: everything in one line, with the word "database" far from the degree
        text = "Qualifications Degree educated in Economics/Business/Finance with 0 to 1 yr experience Knowledge/skills essential to carry out the role: " + "- Basic financial analysis - Database knowledge - A team player " * 6
        self.assertEqual(fit("Data Analyst", text), "Stretch")

    def test_a_branch_in_a_posting_without_line_breaks(self):  # Airbus, through the open jobs list
        line = ("Knowledge in cloud infrastructure, Agentic AI and Gen AI Knowledge in Data analytics, Statistics, Machine Learning, NLP, REST API, Git Knowledge in Agile principles and methodologies "
                "EDUCATION: B.Tech. / B.E. / M.Tech. / M.E. in {} REQUIRED TECHNICAL EXPERTISE: Awareness on any equivalent platform Data Analytics skills (Programming & Data Interpretation).\n"
                "Employment Type: Permanent ------- Experience Level: Entry Level Job Family: Manufacturing Engineering")
        a = jf.assess("AI Engineer", line.format("Mechanical / Industrial / Aeronautical / EEE/ ECE"), FRESHER)
        self.assertEqual((a["fit"], a["why"]), ("Stretch", "asks for a degree in another branch (mechanical)"))
        self.assertEqual(a["evidence"], "B.Tech. / B.E. / M.Tech. / M.E. in Mechanical / Industrial / Aeronautical / EEE/ ECE")  # said once, and only that
        for x in ("Mechanical / ECE / Computer Science", "Computer Science", "any branch"):
            self.assertEqual(fit("AI Engineer", line.format(x)), "Apply", x)

    def test_optical_engineering_is_another_branch(self):  # Pixxel
        self.assertEqual(fit("Calibration Intern", "Educational Qualification: BS/MS in Mechanical or Optical Engineering or Quality Engineering"), "Stretch")
        self.assertEqual(fit("Calibration Intern", "Educational Qualification: BS/MS in Optical Engineering or Computer Science"), "Apply")

    def test_nice_to_have_in_other_words(self):  # Rockwell Automation, Grundfos, Qualcomm
        for head in ("The Preferred - You Might Also Have:", "It's a plus if you also have:", "• Preferred Qualifications:"):
            text = f"The essentials:\nPython and SQL.\n{head}\nMinimum of 3 years' experience as a VMware administrator."
            self.assertEqual([fit("Associate Engineer", x) for x in (text, jf.brief(text, "Associate Engineer"))], ["Stretch"] * 2, head)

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

    def test_only_for_people_who_have_graduated(self):
        coming = jf.today().year + (jf.today().month > 6)
        studying, done = dict(FRESHER, graduation_year=coming), dict(FRESHER, graduation_year=coming - 1)
        for text in ("Graduation must be completed – candidates pursuing their final year/degree are not eligible.", "Final year students cannot apply.", "Pursuing any degree or result awaited candidates are not eligible"):  # Cedar Group, WM
            for extract in (text, jf.brief("Qualification\n" + text)):
                self.assertEqual([jf.assess("Data Management Intern", extract, p)["fit"] for p in (studying, done)], ["Not eligible", "Apply"], text)
        for text in ("Currently pursuing or recently completed a degree in Computer Science.", "Students pursuing a degree in arts are not our focus. Final year students are eligible.", "If you are not eligible for a work visa, don't apply."):
            self.assertEqual(jf.assess("Data Management Intern", text, studying)["fit"], "Apply", text)

    def test_years_after_the_preferred_skills_on_one_line(self):
        text = "Mandatory skill sets: Python Preferred skill sets: Python, LangChain Years of experience required: {} Education qualification: BE, B. Tech, M. Tech"  # PwC
        self.assertEqual([fit("Associate_Gen AI_Data & Analytics", text.format(years)) for years in ("2-4 Years", "0-2 Years")], ["Not eligible", "Apply"])
        self.assertEqual(fit("Associate Data Engineer", "Requirements: SQL. Preferred: 3+ years of experience in retail."), "Stretch")

    def test_graduate_or_postgraduate(self):  # in India a "graduate" has a Bachelor's
        for text in ("Education qualification: Graduate/Post Graduate", "Graduates or post-graduates in any stream", "Graduate / Postgraduate in Computer Science", "Graduate, Post Graduate"):
            self.assertEqual(fit("Associate Data Analyst", text), "Apply", text)
        for text in ("Education qualification: Post Graduate", "Must be a postgraduate in Statistics", "Education: Post Graduate / PhD"):
            self.assertEqual(fit("Associate Data Analyst", text), "Not eligible", text)

    def test_scrum_masters_are_not_a_degree(self):
        self.assertEqual(fit("Software Developer in Test 1", "Work closely with Product Managers, QA and Scrum Masters."), "Apply")  # SOTI
        self.assertEqual(fit("Software Developer in Test 1", "Masters in Computer Science required."), "Not eligible")

    def test_a_graduate_degree_is_a_bachelors_in_india(self):
        text = "Graduate degree in Computer Science, Information Technology, Engineering, or a related discipline."
        self.assertEqual(fit("Jr. Software Programmer", text), "Apply")  # CCAvenue
        self.assertEqual(fit("Data Specialist Intern", "Key Requirements: Diploma or graduate degree in Engineering; MBA preferred."), "Apply")
        self.assertEqual(fit("Associate - Advanced Analytics", "Graduate/Master’s degree in statistics or engineering"), "Apply")
        verdict = jf.assess("Master Data Analyst", text, FRESHER)  # could be an American "graduate degree", a Master's
        self.assertEqual((verdict["fit"], "graduate degree" in verdict["why"]), ("Stretch", True))
        for harder in ("Graduate degree (MS or PhD) in Statistics", "Post graduate degree in Statistics", "Graduate degree in Statistics with 5+ years of experience"):
            self.assertEqual(fit("Data Analyst", harder), "Not eligible", harder)

    def test_a_bachelors_or_masters_in_one_long_line(self):
        long = "Required Skills Python programming with Pandas, NumPy and Matplotlib Basic SQL for querying data and a willingness to learn "
        self.assertEqual(fit("Data Scientist", long + "Nice to Have Exposure to LLM APIs, prompt engineering, LangChain, Hugging Face or vector databases Qualifications "
                             "Bachelor’s or Master’s degree in Computer Science or a related field. 0–1 years of experience in data science"), "Apply")  # Halliburton
        self.assertEqual(fit("Associate AI Scientist", long + "Education Bachelor’s degree required, preferably with a quantitative focus (statistics, economics, etc.) Master's degree preferred "
                             "(MBA/MS Computer Science/M.Tech Computer Science, etc.) Relevant Experience 1 - 2 years for Associate Data Scientist Worked on building intelligent AI Agents " + long), "Stretch")  # Circle K
        for text in ("Bachelor's with 5+ years, or Master's with 3+ years of experience", "5+ years of experience with a Bachelor's or Master's with 3+ years"):
            self.assertEqual(fit("Data Scientist", text), "Not eligible", text)

    def test_the_years_field_can_hold_the_most_that_is_asked(self):
        for title, text in (("AI Engineer", "Experience: 0–2 years, with hands-on experience building backend systems"), ("Junior C++ Developer", "0-2 years of experience in C++ (freshers with strong fundamentals)"),
                            ("Calibration Intern", "Work Experience : Fresher with background in optics")):  # Tribeca, Tradelab, Pixxel on Keka
            for posting in (text, jf.brief("Experience: 2 years\n" + text), "Experience: 2 years \r\n" + text):
                self.assertEqual(fit(title, posting), "Apply", text)
        for text in ("Python and SQL", "1+ years of experience in Kubernetes", "3-7 years of experience", "0-1 years of experience in Kafka"):  # the field says more than the text, or as much
            self.assertEqual(fit("Software Engineer", "Experience: 2 years\n" + text), "Not eligible", text)

    def test_recent_graduates_may_also_be_considered(self):
        text = "2-4 years of professional experience in Software Development. Recent graduates {}"
        self.assertEqual(fit("Software Engineer", text.format("holding a bachelor's degree in computer science, Information Technology, Engineering, or a related field may also be considered")), "Stretch")  # Smartstream
        self.assertIn("fresh graduates can apply", jf.assess("Custom Software Engineer", "Minimum 2 year(s) of experience is required. Recent graduates with relevant project experience are encouraged to apply.", FRESHER)["why"])  # Accenture
        self.assertEqual(fit("AR/AI Engineer", "1–3 years of experience (Freshers with an exceptional portfolio are welcome)."), "Apply")  # Lenskart
        self.assertEqual(fit("Software Engineer", text.format("report to you.")), "Not eligible")

    def test_minimum_to_maximum_years(self):
        for text, verdict in (("Minimum-2 Years to Maximum 3 Years.", "Not eligible"), ("Experience: min 3 to max 5 yrs", "Not eligible"), ("Minimum 0 to maximum 2 years of experience", "Apply")):  # Smiths Group
            self.assertEqual(fit("Cybersecurity Analyst", text), verdict, text)

    def test_freshers_with_an_mba_only(self):  # Citi
        self.assertEqual(fit("Reference Data Analyst", "Bachelor's degree. 2-3 years relevant experience or fresher with regular MBA"), "Not eligible")
        self.assertEqual(fit("Reference Data Analyst", "Bachelor's degree. 2-3 years relevant experience or fresher with good SQL"), "Apply")

    def test_bold_marks_inside_a_posting(self):
        self.assertEqual(fit("Software Engineer (Early Careers)", "**Experience:** You have 0**–1 years** of professional experience"), "Apply")  # SuperApp
        self.assertEqual(fit("Data Analyst I", "**Nice To Have:**\n- 1–3 years of experience in analytics\n- SQL"), "Apply")

    def test_the_batch_a_programme_page_names(self):
        text = "2027 Apprenticeship Program India\nA degree in Engineering with an expected graduation between March 2028 – August 2028\nOur 2025 results were strong\n© 2026 Acme"
        self.assertEqual(sorted(jf.batch_years(text)), [2027, 2028])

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

    def test_a_slogan_is_not_fresher_hiring(self):
        slogan = "Whether you are a professional looking for a career change, an undergraduate student exploring your first opportunity, or recent graduate with an advanced degree, we have a place for you."
        self.assertEqual(fit("Data Engineer", slogan + "\nRequirements\nHands-on work with dbt and SQL pipelines."), "Maybe")  # Copeland
        self.assertEqual(fit("Python Cloud Developer", "Requirements\nStrong Python. Entry level proficiency in UI development using React."), "Maybe")
        self.assertEqual(fit("Data Engineer", "Whether you like SQL or Python, you will fit in. Recent graduates are welcome.\nRequirements\nSQL"), "Apply")
        for text, want in (("Our team consists of individuals with varying levels of experience, from new graduates to domain experts.", "Maybe"), ("Requirements\nEntry level experience with AWS platform services.", "Maybe"),  # Skild AI, Corning
                           ("We invite applications from recent graduates to join our team.", "Apply"), ("Requirements\nEntry level experience is fine.", "Apply")):
            self.assertEqual(fit("Data Engineer", text), want, text)

    def test_a_degree_in_another_branch_is_a_stretch(self):
        for text in ("B.E. in Mechanical Engineering.", "Bachelor’s or Master’s degree in Mechanical Engineering.\n0-2 years of experience", "Fresh graduate with Industrial, instrumentation, Electronics engineering"):
            v = jf.assess("Associate QA", "Requirements\n" + text, FRESHER)
            self.assertEqual((v["fit"], v["why"][:36]), ("Stretch", "asks for a degree in another branch "), text)
            self.assertEqual(jf.assess("Associate QA", jf.brief("Requirements\n" + text), FRESHER)["fit"], "Stretch", text)
        for text in ("B.E. / B.Tech", "B.E./B.Tech in Computer Science, Electronics or related", "Bachelor's degree in Engineering", "Bachelor's in Electrical Engineering, Computer Science or a related field",
                     "B.Com, B.Sc or any graduate", "Bachelor's degree in Electronics is preferred", "Bachelor's degree in Statistics or Economics"):
            self.assertEqual(fit("Associate QA", "Requirements\n" + text), "Apply", text)
        self.assertEqual(jf.assess("Associate QA", "Requirements\nB.E. in Mechanical Engineering.", dict(FRESHER, degree="B.E. Mechanical"))["fit"], "Apply")

    def test_a_posting_without_real_text_was_not_read(self):
        for title, text in (("Associate Data Scientist", "Area(s) of responsibility ."), ("Junior Cloud Engineer", "Junior Cloud Engineer"),
                            ("Trainee Developer", "Brief Role Description\nPossible Tasks within this Role\nQualification requirements\nSkills")):
            v = jf.assess(title, text, FRESHER)
            self.assertEqual((v["fit"], v["why"][:26]), ("Maybe", "couldn't read the posting:"), title)
            self.assertEqual(jf.brief(text, title), "")  # the shared list must not call it read either
        for text in ("Java", "Join our team.", "0-1 yrs"):
            self.assertEqual(fit("Associate Software Engineer", text), "Apply", text)
        self.assertEqual(jf.brief("About us\nWe love our people.", "Associate Engineer"), jf.READ_IN_FULL)

    def test_a_bond_or_unpaid_work_is_mentioned(self):
        for text, note in (("8 Months (4years bond is mandatory post selection)", "bond"), ("A 4-year bond applies from confirmation as Trainee.", "bond"), ("Must be willing to sign a two-year non-monetary service agreement", "bond"),
                           ("This role begins as a 3-month onsite, unpaid internship.", "unpaid"), ("Full-Time Internship (6 Months)- Paid/ Unpaid", "unpaid"), ("There is no stipend.", "unpaid")):
            for t in (text, jf.brief("About us\nWe make shoes.\n" + text)):
                self.assertIn(note, jf.assess("Software Engineer Intern", t, FRESHER)["why"], t)
        for text in ("There is no service bond.", "Work on bond trading systems.", "Draft master service agreements.", "Benefits: unpaid leave", "Track unpaid invoices.", "Zero bond, zero stress."):
            why = jf.assess("Software Engineer Intern", text, FRESHER)["why"]
            self.assertFalse("bond" in why or "unpaid" in why, text)

    def test_the_text_shows_another_kind_of_work(self):
        design = "Create visuals in Photoshop, Illustrator and Midjourney. Video editing, animation and typography. Knows Python basics."
        long = "You will keep the records of our clients in order, answer their calls and letters, and pass their questions on to the right team. " * 6
        for title, text in (("Gen AI Designer - Intern", design), ("Trainee Associate - Data Management", long), ("Associate QA", long), ("Quality Analyst", long + "Test our patience, and keep the reports in Excel.")):
            self.assertTrue(jf.other_work(title, text), title)
        for title, text in (("AI Engineer Intern", design + " Java, SQL, AWS, Docker, Linux and Git."), ("Software Engineer Intern", long), ("Associate QA", long + "Write tests and report bugs."), ("Associate QA", "Join our team."), ("QA Intern", "")):
            self.assertFalse(jf.other_work(title, text), title)

    def test_automation_of_machines_is_not_software(self):  # Jabil
        machines = "Makes mechanical, electrical and pneumatic repairs to assembly automation equipment. Creates robot programs. Able to troubleshoot a PLC. Keeps all software backed up."
        software = "Write test automation in Python and Selenium for our web software and its APIs. Any degree, such as electrical or mechanical engineering."
        for title in ("Jr. Automation Engineer", "Test Engineer Trainee"):
            self.assertEqual((jf.other_work(title, machines), jf.other_work(title, software)), (True, False), title)
        plant = "You support our product manufacturing and the equipment of the plant. This is an entry-level role."  # P&G
        self.assertTrue(jf.other_work("Automation Engineer", plant))
        self.assertFalse(jf.other_work("QA Internship", "Open to freshers who have completed a course in software testing."))
        self.assertTrue(jf.office_work("Sourcing Specialist - Supplier Quality Assurance (Chemicals)"))
        for title in ("AI Evaluators, T2 | Manufacturing SME | Engineers", "Transportation Specialist I, Relay Ops", "Junior Project Coordinator", "She Builds 1:1 Resume & Interview Coaching, India"):
            self.assertTrue(jf.office_work(title), title)
        self.assertFalse(jf.office_work("System Development Engineer I, Transportation Finance"))
        cfg = jf.load_config()
        self.assertIsNone(jf.match_role("International Customer Support Specialist in BI BO", cfg["roles"], cfg["exclude_title_words"]))
        self.assertFalse(jf.other_work("Software Engineer, Factory Automation", machines))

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

    def test_guiding_freshers_is_not_for_freshers(self):
        for text in ("Estimate tasks and guide entry-level developers.", "Lead a small team of fresh graduates.", "Help hire and train entry-level engineers.", "Provide guidance to junior and entry-level staff."):
            self.assertEqual(fit("Software Engineer", text), "Maybe", text)
        for text in ("We hire and train freshers.", "Leading IT company looking for fresh graduates.", "Training will be provided, freshers can apply.", "Entry-level engineers will be guided by seniors."):
            self.assertEqual(fit("Software Engineer", text), "Apply", text)

    def test_senior_words_in_learner_titles(self):
        self.assertEqual(fit("Product Manager Intern", "Join us for a six month internship."), "Apply")
        for title in ("Internship Program Manager", "Data Engineer_Principal", "AVP - Data Science"):
            self.assertEqual(fit(title, "Join us."), "Not eligible", title)


class FresherTitles(unittest.TestCase):
    def test_role_words_in_other_forms(self):  # Netision's "Data Analysts" (0-1 year) went missing over one letter
        roles, analyst = {"Data / Product Analyst": ["data analyst"], "Software Engineer": ["software engineer", "back-end engineer"]}, "Data / Product Analyst"
        for title, role in (("Data Analysts", analyst), ("Data-Analyst", analyst), ("IN_Data_Analyst_Advisory", analyst), ("Freshers: Software  Engineers", "Software Engineer"), ("Back-End Engineers (Java)", "Software Engineer"),
                            ("Data, Analyst", None), ("Data Analysis", None), ("Software Engineering", None)):
            self.assertEqual(jf.match_role(title, roles, []), role, title)

    def test_the_text_decides_for_titles_that_could_be_any_work(self):
        for title in ("Systems Engineer I", "Engineer 1", "Design Engineer-1", "Technical Support Engineer I", "Talent Pool- GET/ Fresher", "GET 2027", "Early Talent Program 2027"):
            self.assertEqual(jf.fresher_role(title), "?", title)
        for title in ("Systems Engineer", "Financial Analyst 1", "Talent Acquisition Intern", "Field Service Engineer 1"):
            self.assertIsNone(jf.fresher_role(title), title)
        ask = "Build and run our cloud software with Python and Linux. %s of experience."
        self.assertEqual([jf.by_its_text(*x) for x in (("DevOps Engineer", ask % "0-1 years"), ("DevOps Engineer", ask % "3+ years"), ("DevOps Engineer", ""), ("Senior DevOps Engineer", ask % "0-1 years"),
                                                       ("Accounts Executive", ask % "0-1 years"), ("DevOps Sales Engineer", ask % "0-1 years"))], [jf.OTHER_TECH] + [None] * 5)

    def test_tech_titles_are_caught(self):
        for title, role in (("[Backend] Software Engineering Intern", "Software Engineer"), ("Junior AI Analyst", "AI Engineer"), ("FDE Intern", "AI Engineer"), ("Image Processing Intern", "AI Engineer"), ("Cloud Platform Engineer Intern", jf.OTHER_TECH), ("Data Engeering - Interns", "Data Engineer"),
                            ("Apprentice Power BI and SQL Associate", "Data / Product Analyst"), ("Graduate Engineer Trainee", "?"), ("Apprentice - Technology", jf.OTHER_TECH)):
            self.assertEqual(jf.fresher_role(title), role, title)

    def test_other_jobs_are_not(self):
        for title in ("Human Resources Intern", "Propulsion Intern", "Junior Structural Engineer", "SAP Freshers Training & Project", "Guest Service Associate", "Senior Software Engineer", "FP&A Intern", "Associate Professor"):
            self.assertIsNone(jf.fresher_role(title), title)

    def test_a_team_s_name_does_not_hide_a_software_job(self):
        roles, never = {"Software Engineer": ["software engineer", "sde", "developer"], "Data Engineer": ["data engineer"]}, ["talent acquisition", "tax ", "sales ", "driver", "mechanical", "hr "]
        for title, role in (("SDE I Intern, Amazon University Talent Acquisition", "Software Engineer"), ("Software Engineer, Tax Technology", "Software Engineer"), ("Software Engineer-Kernel/Driver", "Software Engineer"),
                            ("Data Engineer, Amazon Ads Sales Analytics", "Data Engineer"), ("Salesforce Developer - Sales Cloud", "Software Engineer"),
                            ("Talent Acquisition Intern - IT Developer Hiring", None), ("Associate Engineer - Mechanical", None), ("Tax Software Engineer", None), ("Driver", None)):
            self.assertEqual(jf.match_role(title, roles, never), role, title)
        self.assertEqual([jf.fresher_role(t, never) for t in ("Data Analytics Intern, Supply Chain", "Supply Chain Intern - Data", "HR Data Analyst Intern", "Trainee - Mechanical Software")], ["Data / Product Analyst", None, None, None])
        for title, role in (("Engineering Intern – Gen AI for FP&A Platform", "AI Engineer"), ("Sales Intern for AI Products", None), ("Marketing Intern - AI for Growth", None), ("Embedded Hardware Intern", None),
                            ("Entry-Level AI Data Rater - Swedish", None), ("SEO & Analytics Intern", None), ("SME - QA DI LR", None)):
            self.assertEqual(jf.fresher_role(title, never), role, title)

    def test_level_one_titles_are_for_freshers(self):
        for title, role in (("Cloud Engineer I", jf.OTHER_TECH), ("Computer Scientist-I (Python)", "Software Engineer"), ("Member Technical Staff I", "Software Engineer"), ("Systems Development Engineer I, FO Support", "Software Engineer"),
                            ("Application Development Engineer (I)-PLSQL, Oracle EBS", "Software Engineer"), ("Engineer 1- Embedded SW Quality Test", jf.OTHER_TECH), ("Software Test Engineer I", "Software Engineer"),
                            ("Cloud Engineer II", None), ("Cloud Engineer", None), ("Field Service Engineer 1", None), ("Software Engineer-1/2", None), ("Data Engineer ( AWS ) .1", None)):
            self.assertEqual(jf.fresher_role(title), role, title)
        self.assertEqual([fit(t, "You will build data pipelines with the team.") for t in ("Data Engineer 1", "Data Engineer ( AWS ) .1")], ["Apply", "Maybe"])  # ".1" only numbers a copy

    def test_a_title_that_names_a_coming_batch(self):
        coming = jf.today().year + (jf.today().month > 6)
        for title, role in ((f"Technology Consulting – Associate – {coming}", jf.OTHER_TECH), (f"Product Engineer ({coming} Grads.)", "?"), (f"Python Developer | Batch of {coming}", "Software Engineer"),
                            (f"Mechanical Engineer - {coming} Grads", None), (f"Technology Consulting – {coming - 3}", None), ("Technology Consulting", None)):
            self.assertEqual(jf.fresher_role(title), role, title)

    def test_associate_titles(self):
        for title, role in (("Tech Associate, Application Development 5A", "Software Engineer"), ("Associate Cybersecurity Ops - T1 Analyst", jf.OTHER_TECH), ("Associate ML Engineer", "AI Engineer"), ("Associate Technical Consultant", "?"),
                            ("Associate, ML Data Operations", "?"), ("Associate Consultant", None), ("Associate Director, Data", None)):  # "?": office work or software, its text tells
            self.assertEqual(jf.fresher_role(title), role, title)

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
        self.assertEqual(company(500)[0], 500)
        found, asked = company(501)  # a longer list takes more requests than searching it
        self.assertEqual({term for term, _, _ in asked[2:]}, set(jf.ROLE_SEARCH_TERMS))
        self.assertEqual(len(asked), 2 + 23)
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

    def read(self, *jobs, parquet=None, stale=None, days_old=0, cfg=None, pick=None):
        names = ["title", "company", "location", "country_iso", "posted_at", "uuid", "url", "description", "application_deadline", "experience"]
        base = dict(title="Software Engineer Intern", company="Acme Pvt. Ltd.", location="Pune, India", country_iso="IN", posted_at=self.NEW, uuid=None, url="https://acme.wd1.myworkdayjobs.com/x/job/1", description="Join us for a six month internship.",
                    application_deadline=None, experience=None)
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, "jobs.parquet").replace("\\", "/")
            with duckdb.connect() as db:
                db.execute(f"CREATE TABLE jobs ({', '.join(n + ' VARCHAR' for n in names)})")
                db.executemany(f"INSERT INTO jobs VALUES ({', '.join('?' * len(names))})", [[dict(base, **j)[n] for n in names] for j in jobs])
                db.execute(f"COPY jobs TO '{path}' (FORMAT parquet)")
            answer = mock.Mock(json=lambda: {"by_ats": {"workday": {"parquet": parquet or path, "columns": names}}, "stale_sources": stale or {}, "generated_at": f"{jf.today() - dt.timedelta(days=days_old)}T14:30:00Z"})
            with mock.patch.object(jf, "get", return_value=answer):
                return jf.read_dataset(cfg or self.CFG, log=lambda *a: None, pick=pick)

    def test_a_company_is_known_by_its_job_board(self):  # S&P Global is "SPGI" there, Yubi "go-yubi" and eBay "TCGplayer (Apply)"
        cfg = dict(self.CFG, companies={"S&P Global": {"ats": ["workday:spgi.wd5.myworkdayjobs.com|spgi|SPGI_Careers"]}, "Yubi": {"ats": ["zohorecruit:go-yubi.zohorecruit.in"]}, "Sister": {}})
        pick, site = jf.FresherRoles(cfg), "https://spgi.wd5.myworkdayjobs.com/SPGI_Careers/job/Pune"
        jobs, _ = self.read(dict(company="SPGI", url=f"{site}/Intern_1"), dict(company="SPGI", url=f"{site}/Cook_2", title="Cook"),
                            dict(company="go-yubi", url="https://go-yubi.zohorecruit.in/jobs/Careers/123456789012", description="A six month internship in Java."),
                            dict(company="Sister Ltd", url=f"{site}/Cook_3", title="Software Engineer Intern", description="An internship in Go."), cfg=cfg, pick=pick)
        self.assertEqual({j["company"] for j in jobs}, {"S&P Global", "Yubi"})
        self.assertEqual({name: found[:2] for name, found in pick.checked().items()}, {"S&P Global": [2, 1], "Yubi": [1, 1], "Sister": [1, 1]})  # (one of our companies on another's board keeps its name)
        pick = jf.FresherRoles(cfg)  # a name that others have too
        jobs, _ = self.read(dict(company="Careers", url=f"{site}/Intern_1"), dict(company="Careers", url="https://acme.wd1.myworkdayjobs.com/x/job/1", description="A six month internship in Java."), cfg=cfg, pick=pick)
        self.assertEqual((sorted(j["company"] for j in jobs), [*pick.checked()]), (["Careers", "S&P Global"], ["Careers"]))

    def test_a_fresher_role_is_taken(self):
        jobs, rows = self.read({})
        self.assertEqual([(j["company"], j["title"], j["cities"], j["via"], j["source"]) for j in jobs], [("Acme", "Software Engineer Intern", ["Pune"], "stapply:workday", "Workday, via Stapply")])
        self.assertEqual([(r["status"], r["matched"]) for r in rows], [("ok", 1)])

    def test_a_text_can_say_what_a_title_doesn_t(self):  # Apple's "Technical Analyst", Infineon's "Specialist": both for 0-2 years
        ask, little, much = "Requirements\n%s of experience. ", "You will write SQL and Python for our cloud.", "You will build web software with Python, SQL and Docker."
        jobs, _ = self.read(dict(title="Technical Analyst", description=ask % "0-1 years" + little), dict(title="Technical Consultant", description=ask % "4+ years" + much, company="Beta"),
                            dict(title="Specialist", description=ask % "0-1 years" + much, company="Gamma"), dict(title="Specialist", description=ask % "0-1 years" + little, company="Delta"),
                            dict(title="Sales Specialist", description=ask % "0-1 years" + much, company="Epsilon"), dict(title="Specialist", description=much, company="Zeta"))
        self.assertEqual([(j["company"], j["title"], j["role_family"], j["by_text"]) for j in jobs], [("Acme", "Technical Analyst", jf.OTHER_TECH, True), ("Gamma", "Specialist", jf.OTHER_TECH, True)])

    def test_an_office_s_name_instead_of_the_city(self):  # UPS gives "IN - TDC 1 (IN110)" for Chennai
        pick, ask, tower = jf.FresherRoles(self.CFG), "A six month internship. You will build web services in %s.", dict(location="IN - TDC 1 (IN110)")
        jobs, _ = self.read(dict(tower, description=ask % "Java"), dict(tower, title="Software Engineer Intern - Chennai", description=ask % "Go"),
                            dict(tower, description=ask % "Rust" + " You will join our team in Pune."), dict(location=None, description=ask % "Ruby"),
                            *(dict(location=place, description=ask % "Kotlin and " + place) for place in ("Kolkata Office 2", "Dharmapuri, India", "Santa Clara")), pick=pick)
        self.assertEqual([j["where"] for j in jobs], [jf.NO_CITY, "Chennai", "Pune", jf.NO_CITY])
        self.assertEqual({name: found[:2] for name, found in pick.checked().items()}, {"Acme": [4, 4]})  # (the other places aren't counted)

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

    def test_titles_with_underscores(self):  # PwC
        jobs, _ = self.read(dict(title="IN_Intern_Java Developer_SAP_Advisory_Gurgaon"), dict(title="IN_Senior Associate_Java Developer_Advisory", url="https://acme.wd1.myworkdayjobs.com/x/job/2"))
        self.assertEqual([(j["title"], j["role_family"]) for j in jobs], [("IN_Intern_Java Developer_SAP_Advisory_Gurgaon", "Software Engineer")])

    def test_another_kind_of_work_is_left_out(self):
        self.assertEqual(self.read(dict(title="AI Intern", description="Create visuals in Photoshop, Illustrator and Midjourney. Video editing and animation."))[0], [])

    def test_a_wrong_country_does_not_hide_a_job(self):
        self.assertEqual([j["cities"] for j in self.read(dict(location="Pune, IN", country_iso="US"))[0]], [["Pune"]])
        for place, where in (("IND07", jf.NO_CITY), ("IN; Makati City, NCR, PH", None), ("DEL SP", "Delhi NCR"), ("Indore Office 2", None)):  # the list says it's in India
            self.assertEqual(jf.where_label(place, jf.load_config()["cities"], self.CFG, True)[1], where, place)
        self.assertEqual([j["where"] for j in self.read(dict(location="Poland; India", country_iso="PL"), dict(location="Warsaw", country_iso="PL", description="An internship in Go."))[0]], [jf.NO_CITY])
        with mock.patch.dict(self.CFG, cities={"Hyderabad": ["hyderabad"], "Delhi NCR": ["delhi"]}):
            abroad = [dict(location=place, country_iso=country, url=f"https://acme.wd1.myworkdayjobs.com/x/job/{country}") for place, country in (("Hyderabad, Sindh, Pakistan", "PK"), ("Hyderabad", "PK"), ("Delhi, NY", "US"))]
            self.assertEqual(self.read(*abroad)[0], [])

    def test_a_plain_title_whose_text_takes_freshers(self):
        job = lambda title, years, n: dict(title=title, description=f"Requirements\n{years} years of experience in C++", url=f"https://acme.wd1.myworkdayjobs.com/x/job/{n}")  # noqa: E731
        jobs, _ = self.read(job("Software Engineer", "0-4", 1), job("Camera Firmware Engineer", "0-2", 2), job("Camera Firmware Engineer", "3+", 3), job("Production Firmware Engineer", "0-2", 4), job("Cloud Engineer I", "0 to 5", 5))
        self.assertEqual([(j["title"], j["role_family"], bool(j.get("by_text"))) for j in jobs], [("Software Engineer", "Software Engineer", False), ("Camera Firmware Engineer", jf.OTHER_TECH, True), ("Cloud Engineer I", jf.OTHER_TECH, False)])

    def test_a_posting_for_a_coming_batch_is_kept_longer(self):
        coming = jf.today().year + (jf.today().month > 6)
        for title, text, left in ((f"{coming} Campus Hire_Software Engineer", "Join us.", 1), ("Software Engineer Intern", f"For the {coming} batch.", 1), (f"{coming - 1} Campus Hire_Software Engineer", "Join us.", 0), ("Software Engineer Intern", "Join us.", 0)):
            self.assertEqual(len(self.read(dict(title=title, description=text, posted_at=self.OLD))[0]), left, (title, text))
        self.assertEqual(self.read(dict(title=f"{coming} Campus Hire_Software Engineer", posted_at=(jf.today() - dt.timedelta(days=jf.COMING_BATCH_DAYS + 5)).isoformat()))[0], [])
        self.assertEqual([len(self.read(dict(title=f"Technology Consulting – Associate – {year}", description="Join our Bengaluru team."))[0]) for year in (coming, coming - 3)], [1, 0])  # PwC

    def test_a_file_that_cannot_be_read_does_not_stop_the_run(self):
        jobs, rows = self.read({}, parquet="no-such-file.parquet")
        self.assertEqual((jobs, [r["status"] for r in rows]), ([], ["error"]))

    def test_an_old_copy_is_not_used(self):
        jobs, rows = self.read({}, stale={"workday": "2026-12-12"})
        self.assertEqual((jobs, [r["status"] for r in rows]), ([], ["not read"]))

    def test_a_list_that_stopped_is_not_used(self):
        self.assertEqual(len(self.read({}, days_old=jf.OPEN_JOBS_DAYS)[0]), 1)
        jobs, rows = self.read({}, days_old=jf.OPEN_JOBS_DAYS + 1)
        self.assertEqual((jobs, [(r["feed"], r["status"]) for r in rows]), ([], [("open_jobs", "not read")]))
        self.assertIn("hasn't been refreshed since", rows[0]["note"])


class SharedList(unittest.TestCase):
    """The small file the website's run writes and every other run reads."""
    TEXT = ("About us\nWe were founded 30 years ago and love our people.\nRequirements\n0-2 years of experience in Java. Write to hr@acme.example or call 98765 43210 about the 2027 batch.\n"
            "B.Tech in Computer Science\nYou will build great things with a great team.")
    CFG = dict(companies={}, tech_parks={}, other_offices={}, roles={"Software Engineer": ["software engineer"]}, exclude_title_words=["senior"], cities={"Pune": ["pune"]})
    JOB = dict(title="Software Engineer", company="Acme", location="Pune, India", cities=["Pune", "Chennai"], where="Pune, Chennai", role_family="Software Engineer", url="https://acme.example/1",
               apply_url="https://acme.example/1", posted=dt.date(2026, 12, 20), description=TEXT, source="Workday, via Stapply", via="stapply:workday")

    def read(self, cities=("Pune",), days_old=0, **profile):
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, jf.OPEN_JOBS_FILE)
            jf.share_open_jobs([self.JOB], ["workday"], path)
            with open(path, encoding="utf-8") as f:
                self.shared = json.load(f)
        self.shared["date"] = (jf.today() - dt.timedelta(days=days_old)).isoformat()
        with mock.patch.object(jf, "get", return_value=mock.Mock(json=lambda: self.shared)):
            return jf.read_open_jobs(dict(self.CFG, open_jobs={"url": "https://site.example/list.json"}), list(cities), lambda t: "Software Engineer", dict(FRESHER, **profile), "", log=lambda *a: None)

    def test_it_reads_what_was_shared(self):
        jobs, rows, covered = self.read()
        self.assertEqual([(j["title"], j["cities"], j["where"], j["posted"]) for j in jobs], [("Software Engineer", ["Pune"], "Pune", dt.date(2026, 12, 20))])
        self.assertEqual(([r["status"] for r in rows], covered), (["ok"], ["workday"]))
        self.assertEqual(self.read(cities=["Mumbai"])[0], [])

    def test_each_run_judges_for_its_own_profile(self):
        self.assertEqual(len(self.read()[0]), 1)
        self.assertEqual(self.read(graduation_year=2025)[0], [])  # the posting is for the 2027 batch

    def test_a_role_that_only_its_text_showed(self):
        picked = lambda title, found=None: found  # the title alone says nothing  # noqa: E731
        with mock.patch.dict(self.JOB, title="Camera Firmware Engineer", role_family=jf.OTHER_TECH):
            for more, left in (({"by_text": True}, 1), ({}, 0)):
                with tempfile.TemporaryDirectory() as folder, mock.patch.object(jf, "read_dataset", return_value=([dict(self.JOB, **more)], [dict(feed="workday", status="ok")])):
                    self.assertEqual(len(jf.read_open_jobs(dict(self.CFG, open_jobs={"read_dataset": True}), ["Pune"], picked, FRESHER, folder)[0]), left)
                    with open(os.path.join(folder, jf.OPEN_JOBS_FILE), encoding="utf-8") as f:
                        self.assertEqual(json.load(f)["jobs"][0].get("by_text", False), bool(more))

    def test_a_day_when_nothing_could_be_read_keeps_the_last_list(self):
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, jf.OPEN_JOBS_FILE)
            for jobs, status, left in (([dict(self.JOB)], "ok", 1), ([], "error", 1), ([], "ok", 0)):
                with mock.patch.object(jf, "read_dataset", return_value=(jobs, [dict(feed="workday", status=status)])):
                    jf.read_open_jobs(dict(self.CFG, open_jobs={"read_dataset": True}), ["Pune"], lambda t: "Software Engineer", FRESHER, folder)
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
            jf.share_open_jobs([self.JOB, other, dict(other, title="Senior Software Engineer")], ["workday"], path)
            with open(path, encoding="utf-8") as f:
                shared = json.load(f)
        self.assertEqual(([j["title"] for j in shared["jobs"]], [j["title"] for j in shared["others"]]), (["Software Engineer"], ["Software Engineer 2"]))
        for refused, titles in (((), ["Software Engineer"]), ({"Acme"}, ["Software Engineer", "Software Engineer 2"])):
            with mock.patch.object(jf, "get", return_value=mock.Mock(json=lambda: json.loads(json.dumps(shared)))):
                jobs = jf.read_open_jobs(dict(self.CFG, open_jobs={"url": "https://site.example/list.json"}), ["Pune"], lambda t: "Software Engineer", FRESHER, "", log=lambda *a: None, refused=refused)[0]
            self.assertEqual([(j["title"], j["_no_check"]) for j in jobs], [(t, t != "Software Engineer") for t in titles])

    def test_a_list_too_long_to_read_whole_can_miss_roles_that_name_no_years(self):
        """Genpact has 1,637 Indian openings, so its own list is searched by role words: "Full stack Engineer 4A" isn't found."""
        other = dict(self.JOB, url="https://acme.wd1.myworkdayjobs.com/en-US/x/job/2", _fits=False, _standin=True)
        unsure, asks_five = dict(other, title="Software Engineer 4A", description="Requirements\nGood knowledge of Java"), dict(other, title="Software Engineer 2", description="Requirements\n5+ years of experience in Java")
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, jf.OPEN_JOBS_FILE)
            jf.share_open_jobs([self.JOB, unsure, asks_five], ["workday"], path)
            with open(path, encoding="utf-8") as f:
                shared = json.load(f)
        for searched, titles in (((), ["Software Engineer"]), ({"Acme"}, ["Software Engineer", "Software Engineer 4A"])):
            with mock.patch.object(jf, "get", return_value=mock.Mock(json=lambda: json.loads(json.dumps(shared)))):
                jobs = jf.read_open_jobs(dict(self.CFG, open_jobs={"url": "https://site.example/list.json"}), ["Pune"], lambda t: "Software Engineer", FRESHER, "", log=lambda *a: None, searched=searched)[0]
            self.assertEqual([(j["title"], j["_no_check"], j["_standin"]) for j in jobs], [(t, False, False) for t in titles])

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

    def run_feeds(self, feeds, folder, answer, ends="2099-01-31", place="2 Locations", **posted):
        """Jobs by link after a run on companies' own Workday lists ({company: [titles]}); `answer(n)` gives the nth answer's code."""
        info, asked = json.dumps({"jobPostingInfo": dict(jobDescription="Requirements\n0-1 years of experience in Java", canApply=True, location="Pune", endDate=ends)}), []

        def feed(spec, *rest):
            host, name, _ = spec.split("|")
            return [dict(title=t, location=place, url=f"https://{host}/x/job/{t}", apply_url="", posted=posted.get("posted"), description="", source="Workday", _india_only=True, _loc_pending=not place,
                         wd_detail=f"https://{host}/wday/cxs/{name}/x/job/{t}") for t in feeds[name]]

        def get(url, **kw):
            asked.append(unquote(url.rsplit("/", 1)[1]))
            return mock.Mock(status_code=answer(len(asked)), text=info, json=lambda: json.loads(info))
        cfg = dict(self.CFG, open_jobs={}, companies={n: {"ats": [f"workday:{n}.wd1.myworkdayjobs.com|{n}|x"]} for n in feeds})
        with mock.patch.object(jf, "get", side_effect=get), mock.patch.object(jf, "fetch_workday", side_effect=feed), mock.patch.object(jf.WorkdayTurns, "GAP", 0), mock.patch.object(jf.WorkdayTurns, "REST", 0):
            jobs = jf.run_search(cfg, probe=False, data_dir=folder, log=lambda *a: None)["jobs"]
        return {j["title"]: j for j in jobs}, asked

    def test_a_company_s_own_list_is_judged_by_its_texts_too(self):
        texts = {"DevOps Engineer": "0-1 years of experience with AWS, Docker and Linux.", "Cloud Engineer": "5+ years of experience with AWS, Docker and Linux.", "Software Engineers": "0-1 years of experience in Java.",
                 "Office Assistant": "0-1 years of experience."}
        feed = [dict(title=t, location="Pune", url=f"https://acme.example/{n}", apply_url=f"https://acme.example/{n}", posted=jf.today(), description="Requirements\n" + x, source="Lever") for n, (t, x) in enumerate(texts.items())]
        cfg = dict(self.CFG, open_jobs={}, companies={"Acme": {"ats": ["lever:acme"]}})
        page = mock.Mock(status_code=200, text="Apply now", url="https://acme.example/", headers={"content-type": "text/html"})
        lists = mock.Mock(side_effect=[feed, RuntimeError("HTTP 500")])  # the second time its list can't be read: the openings are remembered
        with tempfile.TemporaryDirectory() as folder, mock.patch.dict(jf.FETCHERS, lever=lists), mock.patch.object(jf, "get", return_value=page):
            for again in ("", " (earlier run)"):
                found = {j["title"]: (j["role_family"], j["fit"], j["source"]) for j in jf.run_search(cfg, probe=False, data_dir=folder, log=lambda *a: None)["jobs"]}
                self.assertEqual(found, {"DevOps Engineer": (jf.OTHER_TECH, "Apply", "Lever" + again), "Software Engineers": ("Software Engineer", "Apply", "Lever" + again)})

    def test_a_list_without_places(self):  # Accenture's: each job's own page says where it is
        for code, where in ((200, ["Pune"]), (429, [])):
            with tempfile.TemporaryDirectory() as folder:
                jobs, _ = self.run_feeds({"acme": ["Software Engineer Intern"]}, folder, lambda n: code, place="")
            self.assertEqual([j["where"] for j in jobs.values()], where)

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
            asked.append(unquote(url.rsplit("/", 1)[1]))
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

    def test_another_kind_of_work_is_left_out(self):
        feed = [dict(title=f"{t} Software Engineer Intern", location="Pune", url=f"https://boards.example/{t}", apply_url="", posted=None, description=d, source="Greenhouse")
                for t, d in (("Java", "An internship."), ("AI", "Create visuals in Photoshop, Illustrator and Midjourney. Video editing and animation."))]
        cfg = dict(self.CFG, open_jobs={}, companies={"Acme": {"ats": ["greenhouse:acme"]}})
        with tempfile.TemporaryDirectory() as folder, mock.patch.dict(jf.FETCHERS, greenhouse=lambda slug: feed), mock.patch.object(jf, "check_link", return_value=("LIVE", "", "")):
            jobs = jf.run_search(cfg, probe=False, data_dir=folder, log=lambda *a: None)["jobs"]
        self.assertEqual([j["title"] for j in jobs], ["Java Software Engineer Intern"])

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
