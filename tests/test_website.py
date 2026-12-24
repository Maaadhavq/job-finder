"""Checks for the public website: nothing personal can be published, and refused link checks don't hide open jobs.

    python -m unittest discover tests
"""
import json
import os
import pathlib
import sys
import tempfile
import types
import unittest
from unittest import mock

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path[:0] = [ROOT, os.path.join(ROOT, "web")]
import build_site  # noqa: E402
import jobfinder as jf  # noqa: E402


def results(**profile):
    job = dict(company="Acme", title="Data Analyst", city="Chennai", role_family="Data / Product Analyst", fit="Stretch",
               why="asks 1+ yrs; you have about 0 yr plus internships", exp_text="1+ yrs", degree="Bachelor's", batch="", evidence="",
               apply_url="https://example.com/1", url="https://example.com/1", link_status="LIVE", link_note="", legit="Verified", legit_note="",
               posted="2026-12-01", first_seen="2026-12-18", parks="", source="Lever", location="Chennai", my_private_field="secret")
    return dict(ran_at="2026-12-18T07:20", date="2026-12-18", cities=["Chennai"], roles=["Data / Product Analyst"], jobs=[job],
                runlog=[dict(company="Acme", source="lever", status="error", jobs_total=0, matched=0, note="RuntimeError: Workday HTTP 429")],
                careers=[], parks=[], park_lists=[], programmes=[], boards=[], fresher_boards=[], seconds=60, timings={},
                companies=[dict(company="Acme", city="Chennai", parks="", how="Live job feed (auto)", link="", openings=1, found_via="")],
                profile=dict(dict(degree_level="bachelor", graduation_year=2027, experience_years=0, college="", skip_companies=[]), **profile))


class Website(unittest.TestCase):
    def build(self, result, read=None):
        out = os.path.join(tempfile.mkdtemp(), "_site")
        build_site.build(result, out, read)
        return {n: json.loads(pathlib.Path(out, "data", n).read_text(encoding="utf-8")) for n in os.listdir(os.path.join(out, "data"))}

    def test_personal_results_are_refused(self):
        for personal in (dict(college="Some College"), dict(skip_companies=["Acme"])):
            with self.assertRaises(SystemExit):
                self.build(results(**personal))
        skipped = results()
        skipped["companies"][0]["how"] = jf.SKIPPED
        with self.assertRaises(SystemExit):
            self.build(skipped)

    def test_only_listed_fields_are_published(self):
        files = self.build(results())
        self.assertNotIn("secret", json.dumps(files))
        self.assertEqual(set(files["meta.json"]["profile"]), {"degree_level", "graduation_year", "experience_years"})

    def test_wording_suits_any_visitor(self):
        files = self.build(results())
        self.assertEqual(files["jobs.json"][0]["why"], "asks 1+ yrs, a little more than a fresher has")
        self.assertNotIn("Error", files["runlog.json"][0]["note"])

    def test_the_last_day_to_apply_is_shown(self):
        r = results()
        self.assertEqual(self.build(r)["jobs.json"][0]["apply_by"], "")
        r["jobs"][0]["closes"] = "2027-01-01"  # the company takes it down as this day begins
        self.assertEqual(self.build(r)["jobs.json"][0]["apply_by"], "2026-12-31")

    def test_old_postings_are_not_called_new(self):
        self.assertEqual(self.build(results())["jobs.json"][0]["seen"], "2026-12-01")

    def test_fresher_roles_come_first_newest_first(self):
        r = results()
        base = r["jobs"][0]
        r["jobs"] = [dict(base, title=title, fit=fit, posted=posted, apply_url=f"https://example.com/{n}",
                          role_family="Other tech roles" if "Network" in title else base["role_family"]) for n, (title, fit, posted) in enumerate((
            ("Network Intern", "Apply", "2026-12-18"), ("Data Analyst", "Stretch", "2026-12-17"), ("Data Analyst", "Maybe", "2026-12-18"), ("Junior Data Analyst", "Apply", "2026-12-02"),
            ("Graduate Engineer Trainee", "Apply", "2026-12-10"), ("Data Analyst Intern", "Apply", "2026-12-16")))]
        jobs = self.build(r)["jobs.json"]
        self.assertEqual([(j["title"], j["fit"], j["kind"]) for j in jobs], [
            ("Data Analyst Intern", "Apply", "Internship"), ("Graduate Engineer Trainee", "Apply", "Trainee or graduate"), ("Junior Data Analyst", "Apply", "Fresher job"),
            ("Network Intern", "Apply", "Internship"),  # newest, but after the main role types
            ("Data Analyst", "Stretch", ""), ("Data Analyst", "Maybe", "")])

    def test_unread_postings_are_never_an_apply(self):
        r = results()
        r["jobs"][0]["fit"] = "Apply"
        self.assertEqual(self.build(r, read=set())["jobs.json"][0]["fit"], "Maybe")
        self.assertEqual(self.build(r, read={"https://example.com/1"})["jobs.json"][0]["fit"], "Apply")

    def test_site_profile_is_neutral(self):
        with open(os.path.join(ROOT, "web", "site_profile.json"), encoding="utf-8") as f:
            p = json.load(f)
        self.assertEqual((p["college"], p["skip_companies"]), ("", []))


class LinkCheck(unittest.TestCase):
    def status(self, code):
        page = types.SimpleNamespace(status_code=code, url="https://example.com/1", text="", headers={})
        with mock.patch.object(jf, "get", return_value=page):
            return jf.check_link("https://example.com/1")[0]

    def test_a_refused_check_is_not_a_broken_link(self):
        self.assertEqual([self.status(c) for c in (401, 403, 406)], ["NOT CHECKED"] * 3)

    def test_other_answers_are_unchanged(self):
        self.assertEqual([self.status(c) for c in (200, 404, 410, 429, 400, 500)],
                         ["LIVE", "BROKEN / CLOSED", "BROKEN / CLOSED", "LIVE (in feed)", "BROKEN", "UNREACHABLE"])


class FarFewerOpenings(unittest.TestCase):
    """A run that went wrong must not empty the public page."""
    LAST = dict(date="2026-12-20", live=2500, apply=160, cities=["Chennai"], roles=["Data Analyst"])

    def problem(self, last=LAST, **now):
        return build_site.too_few(dict(self.LAST, **dict(dict(date="2026-12-21"), **now)), last)

    def test_the_page_stays_as_it_was(self):
        self.assertEqual(self.problem(live=300, apply=150), "300 live openings instead of 2500")
        self.assertEqual(self.problem(live=2400, apply=10), "10 a fresher can apply to instead of 160")
        self.assertIn("300 live openings instead of 2500 and 5", self.problem(live=300, apply=5))

    def test_a_usual_day_is_published(self):
        self.assertEqual([self.problem(), self.problem(live=1400, apply=90), self.problem(live=4000)], ["", "", ""])

    def test_after_three_days_the_new_number_is_believed(self):
        self.assertTrue(self.problem(live=300, date="2026-12-22"))
        self.assertEqual(self.problem(live=300, date="2026-12-23"), "")

    def test_nothing_to_compare_with(self):
        self.assertEqual([self.problem(last={}, live=3), self.problem(cities=["Pune"], live=3), self.problem(last=dict(self.LAST, live=12, apply=3), live=2, apply=0)], ["", "", ""])


if __name__ == "__main__":
    unittest.main()
