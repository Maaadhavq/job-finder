"""
Builds the public website from the last run's results.

    python web/build_site.py                          # reads data/, writes _site/
    python web/build_site.py --data-dir data --out _site

Copies web/index.html and writes the small JSON files it reads. Only the fields listed here are published, and it stops
if the results were made with someone's own profile (a college or a skip list), so nothing personal can reach the site.
"""
import argparse
import datetime as dt
import hashlib
import json
import os
import re
import shutil
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
import jobfinder as jf  # noqa: E402

PATIENCE = 3  # days that the page stays as it was when a run finds far fewer openings
NEW_DAYS = 3  # "New" means first seen today and posted within this many days
UNREAD = "couldn't read this posting today: open it to check what it asks for"


def plain_why(why, year):
    """The verdict's reason, worded for any visitor instead of one person."""
    why = re.sub(r"; you have about [\d.]+ yrs? plus internships", ", a little more than a fresher has", why or "")
    why = why.replace(f"(you graduate {year})", f"(this site checks for {year})")
    return why.replace("internship: check it takes final-year students", "internship: check that it takes final-year students") \
              .replace("for current students: you're in your final year", "for current students")


def too_few(now, last):
    """Why the new page shouldn't take the old one's place, or "". Far fewer openings than last time are nearly always our own
    failure (most job sites couldn't be reached, or a change went wrong). So the page stays as it is, for a few days at most."""
    if not last or now["cities"] != last.get("cities") or now["roles"] != last.get("roles") or \
            (dt.date.fromisoformat(now["date"]) - dt.date.fromisoformat(last["date"])).days >= PATIENCE:
        return ""
    return " and ".join(f"{now[k]} {what} instead of {last[k]}" for k, what in (("live", "live openings"), ("apply", "a fresher can apply to"))
                        if last[k] >= 20 and now[k] < last[k] / 2)


INTERN = re.compile(r"\bintern(?:ship)?s?\b", re.I)
TRAINEE = re.compile(r"\b(?:trainees?|apprentice\w*|graduate|" + jf._CAMPUS + r"|new grads?|early careers?|freshers?|young graduate)\b|(?-i:\bGET\b)", re.I)


def kind_of(title, fit):
    """What sort of fresher role it is, for the page's quick filter."""
    return "Internship" if INTERN.search(title) else "Trainee or graduate" if TRAINEE.search(title) else "Fresher job" if fit == "Apply" else ""


def first_seen(job, date):
    """The day an opening counts as new. One that was posted a while ago and only just found isn't new."""
    seen, posted = job.get("first_seen") or date, job.get("posted") or ""
    if seen == date and posted and (dt.date.fromisoformat(date) - dt.date.fromisoformat(posted)).days > NEW_DAYS:
        return posted
    return seen


def build(result, out, read=None):
    """Writes the site into `out` and returns what it shows, in numbers. `read` holds the links whose posting text was read. An opening judged by its title alone is never shown as Apply
    or Stretch: titles like "Associate" and "Intern" often hide years of experience or other batches."""
    profile = result.get("profile") or {}
    personal = [k for k in ("college", "skip_companies") if profile.get(k)]
    if personal or any(r.get("how") == jf.SKIPPED for r in result["companies"]):
        raise SystemExit(f"These results were made with a personal profile ({', '.join(personal) or 'skip list'}). Run the search "
                         "with web/site_profile.json as profile.json, then build the site again.")
    if not result["jobs"]:
        raise SystemExit("The last run found no openings, so the site was not rebuilt.")
    date, year = result["date"], profile.get("graduation_year")
    ran = dt.datetime.fromisoformat(result["ran_at"])
    pick = lambda row, names: {new: row.get(old, "") for new, old in names.items()}  # noqa: E731
    same = lambda *names: {n: n for n in names}  # noqa: E731

    jobs = []
    for j in result["jobs"]:
        link = j.get("apply_url") or j.get("url") or ""
        jobs.append(dict(id=hashlib.sha1(link.encode()).hexdigest()[:16], **pick(j, {
            **same("company", "title", "city"), "role": "role_family", "fit": "fit", "exp": "exp_text", **same("degree", "batch", "evidence"),
            "status": "link_status", "note": "link_note", **same("legit", "legit_note", "posted", "parks", "source", "location")}), apply_by=jf.last_day(j),
            why=plain_why(j.get("why"), year), link=link, seen=first_seen(j, date)))
        if read is not None and link not in read and j.get("fit") in ("Apply", "Stretch"):
            jobs[-1].update(fit="Maybe", why=UNREAD)
    for j in jobs:
        j["kind"] = kind_of(j["title"], j["fit"])
    jobs.sort(key=lambda j: j["posted"] or j["seen"], reverse=True)  # newest first...
    jobs.sort(key=lambda j: (jf.VERDICTS.index(j["fit"]), not j["status"].startswith("LIVE"), j["role"] == jf.OTHER_TECH))  # ...within each verdict, main roles first
    names, careers = {}, {}  # what a search for one company says when it shows nothing
    for r in result.get("checked") or []:
        names[r["company"]] = [r["openings"], r["tech"], r["unsure"], [[x["title"], x["city"], x["link"], x["posted"]] for x in r["newest"]], r["note"]]
    for r in result["companies"] if names else []:
        names.setdefault(r["company"], 0)  # nobody reads its job list
        if r["link"] and "linkedin.com/jobs/search" not in r["link"]:
            careers.setdefault(r["company"], r["link"])
    files = {
        "jobs": jobs,
        "checked": dict(companies=names, careers=careers),
        "companies": [pick(r, same("company", "city", "parks", "how", "openings", "link", "found_via")) for r in result["companies"]],
        "parks": [pick(r, {**same("city", "park", "area", "top20", "list", "company", "how", "openings"), "link": "careers"}) for r in result["parks"]],
        "park_sources": [pick(r, same("city", "park", "list", "source", "url")) for r in result["park_lists"]],
        "runlog": [dict(pick(r, {**same("company", "source", "status", "matched"), "jobs": "jobs_total"}), note=jf.plain_note(r.get("note"))) for r in result["runlog"]],
        "meta": dict(ran_at=ran.astimezone().isoformat(timespec="minutes"), date=date, seconds=result["seconds"], timings=result.get("timings") or {},
                     cities=result["cities"], roles=result["roles"], also=result.get("also") or {},
                     profile={k: profile.get(k) for k in ("degree_level", "graduation_year", "experience_years")},
                     programmes=[pick(r, same("company", "programme", "url", "status", "evidence", "changed", "notes")) for r in result["programmes"]],
                     careers=[pick(r, same("company", "city", "parks", "url")) for r in result["careers"]],
                     boards=[pick(r, same("city", "search", "board", "url")) for r in result["boards"]],
                     fresher_boards=[pick(r, same("city", "kind", "role", "what", "site", "url")) for r in result["fresher_boards"]]),
    }
    shutil.rmtree(out, ignore_errors=True)
    os.makedirs(os.path.join(out, "data"))
    shutil.copy(os.path.join(HERE, "index.html"), os.path.join(out, "index.html"))
    open(os.path.join(out, ".nojekyll"), "w").close()  # serve the files as they are
    for name, rows in files.items():
        with open(os.path.join(out, "data", name + ".json"), "w", encoding="utf-8") as f:
            json.dump(rows, f, ensure_ascii=False, separators=(",", ":"))
    live = [j for j in jobs if j["status"].startswith(("LIVE", "LIKELY"))]
    print(f"Site built in {out}: {len(live)} live openings, " + ", ".join(f"{sum(j['fit'] == v for j in live)} {v}" for v in jf.VERDICTS))
    return dict(date=date, live=len(live), apply=sum(j["fit"] == "Apply" for j in live), cities=result["cities"], roles=[r for r in result["roles"] if r != jf.OTHER_TECH])


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Build the public website from the last run's results.")
    ap.add_argument("--data-dir", default=jf.DATA_DIR)
    ap.add_argument("--out", default=os.path.join(os.path.dirname(HERE), "_site"))
    ap.add_argument("--anyway", action="store_true", help="publish even if there are far fewer openings than last time")
    args = ap.parse_args()
    latest = jf.load_latest(args.data_dir)
    if not latest:
        raise SystemExit(f"No results in {args.data_dir}: run jobfinder.py first.")
    cache = jf._read_json(os.path.join(args.data_dir, "jobfinder_cache.json"), {})
    now = build(latest, args.out, {link for link, j in cache.items() if j.get("description")} if cache else None)
    published = os.path.join(args.data_dir, "published.json")
    problem = too_few(now, jf._read_json(published, {}))
    if problem and not args.anyway:
        raise SystemExit(f"Not published: this run found {problem}. The page stays as it was, for {PATIENCE} days at most. If the new number is right, "
                         "run the Website workflow with \"Publish even if there are far fewer openings\" ticked.")
    jf._save_json(published, now, indent=1)
    shared = os.path.join(args.data_dir, jf.OPEN_JOBS_FILE)
    if os.path.exists(shared):  # the fresher roles the app reads on its own runs (config.json, open_jobs.url)
        shutil.copy(shared, os.path.join(args.out, "data", jf.OPEN_JOBS_FILE))
