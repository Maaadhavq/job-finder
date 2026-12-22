#!/usr/bin/env python3
"""
Job Finder engine.

Pulls openings for your target roles straight from companies' own job systems
(Greenhouse, Lever, Ashby, SmartRecruiters, Workable, Workday, Amazon Jobs) for
the cities you pick, checks every apply link is live, scores how legit each
posting looks, maps companies to each city's IT/tech parks, and writes an Excel
sheet you can apply from.

Two ways to use it:
    python -m streamlit run app.py         # the browser app (or double-click start_app.bat)
    python jobfinder.py                     # command line, all cities in config.json
    python jobfinder.py --cities Bengaluru Pune --no-probe

Edit config.json to change cities, roles, tech parks or companies.
"""
import argparse
import datetime as dt
import functools
import hashlib
import html
import json
import os
import re
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from urllib.parse import quote, urlparse

import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

HERE = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(HERE, "data")
# How the engine introduces itself to job sites. The website's daily run sets its own plain name.
UA = os.environ.get("JOBFINDER_USER_AGENT") or ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                                                "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")
TIMEOUT = 25

session = requests.Session()
session.headers.update({"User-Agent": UA, "Accept-Language": "en-US,en;q=0.9"})

OFFICIAL_ATS_HOSTS = ("greenhouse.io", "lever.co", "ashbyhq.com", "smartrecruiters.com",
                      "workable.com", "myworkdayjobs.com", "amazon.jobs", "oraclecloud.com",
                      "successfactors.com", "icims.com", "taleo.net", "keka.com", "freshteam.com",
                      "zohorecruit.com", "zohorecruit.in", "darwinbox.in", "darwinbox.com")
SCAM_PATTERNS = [r"registration fee", r"security deposit", r"pay (?:a|the) fee", r"processing fee",
                 r"whatsapp\s*(?:only|us|me)", r"telegram", r"refundable", r"\bpay\b.{0,20}\bto (?:apply|join)",
                 r"@gmail\.com", r"@yahoo\.com", r"wire transfer", r"guaranteed (?:job|placement)"]
CLOSED_MARKERS = [r"no longer (?:accepting|available|open)", r"position has been filled", r"job (?:is )?(?:not found|closed|expired)",
                  r"this job (?:has )?expired", r"posting (?:has been )?closed", r"page (?:you are looking for )?(?:could not be|cannot be|not) found",
                  r"the job you are looking for", r"this position is closed", r"job has been removed"]
WORKDAY_PAGES = 20  # a company's list on Workday is read whole up to this many pages of 20 jobs
WORKDAY_REREAD_DAYS = 14  # a posting on the company's list today isn't asked for again this soon after it was read
ROLE_SEARCH_TERMS = ["data", "machine learning", "AI", "analyst", "software", "developer", "intern", "graduate"]   # where a job system needs a search term


def today():
    return dt.date.today()


PROFILE_PATH = os.path.join(HERE, "profile.json")  # your own profile; git-ignored, overrides config.json's


def load_config(path=None):
    with open(path or os.path.join(HERE, "config.json"), encoding="utf-8") as f:
        cfg = json.load(f)
    if os.path.exists(PROFILE_PATH):
        with open(PROFILE_PATH, encoding="utf-8") as f:
            cfg["profile"] = dict(cfg.get("profile") or {}, **json.load(f))
    return cfg


def save_profile(profile):
    with open(PROFILE_PATH, "w", encoding="utf-8") as f:
        json.dump({k: v for k, v in profile.items() if not k.startswith("_")}, f, indent=1, ensure_ascii=False)


# ----------------------------------------------------------------- companies you chose to skip
SKIPPED = "Skipped (on your skip list)"


def skip_match(name, skip):
    """True when a company is on your skip list (profile `skip_companies`): the same name, a longer name that starts
    with it ("Infosys BPM"), or one that names it in brackets ("LTM (LTIMindtree)"). Case is ignored."""
    n = " ".join((name or "").lower().split())
    for s in skip or []:
        s = " ".join(str(s).lower().split())
        if s and (n == s or n.startswith(s + " ") or n.startswith(s + "(") or f"({s})" in n):
            return True
    return False


def apply_skip(result, skip):
    """Leaves out the companies on your skip list: their openings, careers pages and fresher programmes. The park and
    company lists still name them, marked as skipped. Works on saved results too, so a change shows straight away."""
    skip = [s for s in (skip or []) if str(s).strip()]
    if not result or not skip:
        return result
    out = dict(result)
    for key in ("jobs", "careers", "programmes"):
        out[key] = [r for r in result.get(key) or [] if not skip_match(r.get("company"), skip)]
    for key in ("companies", "parks"):
        out[key] = [dict(r, how=SKIPPED, openings=0) if skip_match(r.get("company"), skip) else r
                    for r in result.get(key) or []]
    return out


# ----------------------------------------------------------------- http helpers
def get(url, retry=(429, 500, 502, 503, 504), **kw):
    """GET with retries on 429/5xx. A host blocked by the network fails at once."""
    r = None
    for attempt in range(3):
        try:
            r = session.get(url, timeout=TIMEOUT, **kw)
        except requests.exceptions.ProxyError:
            raise
        except requests.RequestException:
            if attempt == 2:
                raise
            time.sleep(2 * (attempt + 1))
            continue
        if r.status_code in retry and attempt < 2:
            time.sleep(3 * (attempt + 1))
            continue
        return r
    return r


def post(url, payload):
    """A Workday job search. A refused one (429) comes back at once: WorkdayTurns says when to ask again."""
    r = None
    for attempt in range(3):
        r = session.post(url, json=payload, timeout=TIMEOUT,
                         headers={"Accept": "application/json", "Content-Type": "application/json"})
        if r.status_code in (422, 500, 502, 503, 504) and attempt < 2:
            time.sleep(5 * (attempt + 1))
            continue
        return r
    return r


def strip_html(s):
    """HTML to plain text with one line per paragraph or bullet, so separate requirements stay separate."""
    s = html.unescape(s or "")
    s = re.sub(r"(?i)<\s*(?:br|/p|/li|li|/div|/h[1-6]|/tr|/ul|/ol)\b[^>]*>", "\n", s)
    s = html.unescape(re.sub(r"<[^>]+>", " ", s))
    s = re.sub(r"[ \t\r\f\v\xa0\u200b]+", " ", s)
    return re.sub(r" *\n[\s]*", "\n", s).strip()


def parse_date(s):
    if not s:
        return None
    if isinstance(s, (int, float)):  # epoch ms
        return dt.datetime.fromtimestamp(s / 1000, dt.timezone.utc).date()
    s = str(s)
    m = re.match(r"(\d{4}-\d{2}-\d{2})", s)
    if m:
        return dt.date.fromisoformat(m.group(1))
    for fmt in ("%B %d, %Y", "%b %d, %Y", "%d %B %Y"):
        try:
            return dt.datetime.strptime(s.strip(), fmt).date()
        except ValueError:
            pass
    m = re.search(r"Posted (\d+)\+? Days? Ago", s, re.I)
    if m:
        return today() - dt.timedelta(days=int(m.group(1)))
    if re.search(r"Posted Today", s, re.I):
        return today()
    if re.search(r"Posted Yesterday", s, re.I):
        return today() - dt.timedelta(days=1)
    return None


# ----------------------------------------------------------------- sources
# Every fetcher returns a list of dicts: title, location, url, apply_url, posted, description, source

def fetch_greenhouse(slug):
    """The job list only (light); the text of the jobs that match is read in the details step."""
    r = get(f"https://boards-api.greenhouse.io/v1/boards/{slug}/jobs")
    if r.status_code != 200:
        return None
    return [dict(title=j.get("title", ""), location=(j.get("location") or {}).get("name", ""),
                 url=j.get("absolute_url"), apply_url=j.get("absolute_url"),
                 posted=parse_date(j.get("first_published") or j.get("updated_at")),
                 description="", source="Greenhouse", _company=j.get("company_name"),
                 _detail=("greenhouse", f"https://boards-api.greenhouse.io/v1/boards/{slug}/jobs/{j.get('id')}"))
            for j in r.json().get("jobs", [])]


def fetch_lever(slug):
    r = get(f"https://api.lever.co/v0/postings/{slug}?mode=json")
    if r.status_code != 200:
        return None
    data = r.json()
    if not isinstance(data, list):
        return None
    out = []
    for j in data:
        cats = j.get("categories") or {}
        locs = cats.get("allLocations") or [cats.get("location", "")]
        wt = j.get("workplaceType") or ""
        out.append(dict(title=j.get("text", ""), location="; ".join(l for l in locs if l) + (f" ({wt})" if wt else ""),
                        url=j.get("hostedUrl"), apply_url=j.get("applyUrl") or j.get("hostedUrl"),
                        posted=parse_date(j.get("createdAt")),
                        description="\n".join([j.get("descriptionPlain") or ""] + [
                            (x.get("text") or "") + "\n" + strip_html(x.get("content", "")) for x in j.get("lists", [])]
                            + [j.get("additionalPlain") or ""]),
                        source="Lever"))
    return out


def fetch_ashby(slug):
    r = get(f"https://api.ashbyhq.com/posting-api/job-board/{slug}")
    if r.status_code != 200:
        return None
    out = []
    for j in r.json().get("jobs", []):
        locs = [j.get("location", "")] + [a.get("location", "") for a in j.get("secondaryLocations") or []]
        pa = (j.get("address") or {}).get("postalAddress") or {}  # "HQ" as the location, the city in the address
        place = _join_place(pa.get("addressLocality"), pa.get("addressRegion"), pa.get("addressCountry"))
        if place and pa.get("addressLocality", "").lower() not in " ".join(locs).lower():
            locs.append(place)
        if j.get("isRemote"):
            locs.append("Remote")
        out.append(dict(title=j.get("title", ""), location="; ".join(l for l in locs if l),
                        url=j.get("jobUrl"), apply_url=j.get("applyUrl") or j.get("jobUrl"),
                        posted=parse_date(j.get("publishedAt")),
                        description=j.get("descriptionPlain") or strip_html(j.get("descriptionHtml", "")),
                        source="Ashby"))
    return out


def fetch_smartrecruiters(slug):
    out, offset = [], 0
    while True:
        r = get(f"https://api.smartrecruiters.com/v1/companies/{slug}/postings?limit=100&offset={offset}&country=in")
        if r.status_code != 200:
            return None if offset == 0 else out
        data = r.json()
        if offset == 0 and data.get("totalFound", 0) == 0:
            return None
        for j in data.get("content", []):
            loc = j.get("location") or {}
            out.append(dict(title=j.get("name", ""),
                            location=", ".join(x for x in [loc.get("city"), loc.get("region"), loc.get("country")] if x)
                            + (" (Remote)" if loc.get("remote") else ""),
                            url=f"https://jobs.smartrecruiters.com/{slug}/{j.get('id')}",
                            apply_url=f"https://jobs.smartrecruiters.com/{slug}/{j.get('id')}",
                            posted=parse_date(j.get("releasedDate")), description="",
                            source="SmartRecruiters", _sr_ref=j.get("ref")))
        offset += 100
        if offset >= data.get("totalFound", 0) or offset > 1000:
            return out


def fetch_workable(slug):
    """Workable's public job widget; details=true brings each posting's full text in the same request."""
    r = get(f"https://apply.workable.com/api/v1/widget/accounts/{slug}", params={"details": "true"})
    if r.status_code != 200:
        return None
    out = []
    for j in r.json().get("jobs", []):
        loc = ", ".join(x for x in [j.get("city"), j.get("state"), j.get("country")] if x)
        if j.get("telecommuting"):
            loc += " (Remote)"
        out.append(dict(title=j.get("title", ""), location=loc, url=j.get("url") or j.get("shortlink"),
                        apply_url=j.get("application_url") or j.get("url"),
                        posted=parse_date(j.get("published_on") or j.get("created_at")),
                        description="".join(f"{k}: {v}\n" for k, v in (("Experience", j.get("experience")),
                                                                       ("Education", j.get("education"))) if v)
                        + strip_html(j.get("description") or ""), source="Workable"))
    return out


# Job systems that many Indian companies use. Each company has its own address on the vendor's site,
# e.g. acme.keka.com; the slug in config.json is that first part ("keka:acme").
def _join_place(*parts):
    seen = []
    for p in parts:
        p = str(p or "").strip().strip(",")
        if p and p.lower() not in (x.lower() for x in seen):
            seen.append(p)
    return ", ".join(seen)


def _years(exp):
    """An experience value from a job system as text for the profile check, e.g. '0 - 2 years'."""
    if exp in (None, "", [], {}):
        return ""
    if isinstance(exp, dict):
        lo, hi = (next((exp[k] for k in keys if exp.get(k) not in (None, "")), None)
                  for keys in (("min", "from", "minimum"), ("max", "to", "maximum")))
        exp = f"{lo} - {hi}" if hi not in (None, "") else lo
        if exp in (None, ""):
            return ""
    exp = str(exp).strip()
    return exp + " years" if re.fullmatch(r"[\d.]+(?:\s*(?:-|–|to)\s*[\d.]+)?\s*\+?", exp) else exp


def fetch_keka(slug):
    base = f"https://{slug}.keka.com/careers"
    r = get(f"{base}/api/jobs/default/active", allow_redirects=False)  # an unknown company is redirected away
    if r.status_code != 200:
        return None
    try:
        data = r.json()
    except ValueError:
        return None
    if not isinstance(data, list):
        return None
    company = None
    if data:
        try:
            info = get(f"{base}/api/organization/default/careerportalinfo", allow_redirects=False)
            if info.status_code == 200:
                company = (info.json() or {}).get("name")
        except (requests.RequestException, ValueError, AttributeError):
            pass
    out = []
    for j in data:
        if not isinstance(j, dict) or not j.get("id"):
            continue
        locs = [_join_place(l.get("city") or l.get("name"), l.get("state"), l.get("countryName"))
                for l in j.get("jobLocations") or [] if isinstance(l, dict)]
        exp = _years(j.get("experience"))
        url = f"{base}/jobdetails/{j['id']}"
        out.append(dict(title=j.get("title") or "", location="; ".join(l for l in locs if l), url=url, apply_url=url,
                        posted=parse_date(j.get("publishedOn")),
                        description=(f"Experience: {exp}\n" if exp else "") + strip_html(j.get("description") or ""),
                        source="Keka", _company=company))
    return out


def _json_ld_job(page):
    """The schema.org JobPosting a job page embeds for search engines, or {}."""
    for blk in re.findall(r'<script[^>]*application/ld\+json[^>]*>(.*?)</script>', page, re.S | re.I):
        try:
            d = json.loads(blk)
        except ValueError:
            continue
        for it in d if isinstance(d, list) else d.get("@graph", [d]):
            if isinstance(it, dict) and it.get("@type") == "JobPosting":
                return it
    return {}


def _json_ld_place(jp):
    locs = jp.get("jobLocation") or []
    out = []
    for l in locs if isinstance(locs, list) else [locs]:
        a = (l or {}).get("address") or {} if isinstance(l, dict) else {}
        if isinstance(a, str):
            out.append(a)
            continue
        c = a.get("addressCountry")
        c = c.get("name") if isinstance(c, dict) else c
        out.append(_join_place(a.get("addressLocality"), a.get("addressRegion"), c))
    if jp.get("jobLocationType") == "TELECOMMUTE":
        out.append("Remote")
    return "; ".join(x for x in out if x)


def fetch_freshteam(slug):
    base = f"https://{slug}.freshteam.com"
    r = get(f"{base}/jobs")
    if r.status_code != 200 or not urlparse(r.url).netloc.endswith("freshteam.com"):
        return None
    out, seen = [], set()
    for attrs, inner in re.findall(r"<a\b([^>]*)>(.*?)</a>", r.text, re.S | re.I):
        m = re.search(r'href="(/jobs/[A-Za-z0-9_-]+/[^"]*)"', attrs)
        if not m or m.group(1) in seen:
            continue
        href = html.unescape(m.group(1))
        seen.add(m.group(1))
        meta = {k.lower(): html.unescape(v) for k, v in re.findall(r'data-portal-([a-z-]+)="([^"]*)"', attrs, re.I)}
        lines = [x for x in strip_html(inner).split("\n") if x.strip()]
        title = meta.get("title") or (lines[0] if lines else "") or href.rsplit("/", 1)[-1].replace("-", " ").title()
        loc = meta.get("location") or ""
        if not loc:
            lm = re.search(r'class="[^"]*location[^"]*"[^>]*>(.*?)</', inner, re.S | re.I)
            loc = strip_html(lm.group(1)) if lm else ""
        if meta.get("remote-location") == "true":
            loc = (loc + " (Remote)").strip()
        out.append(dict(title=title.strip(), location=loc, url=base + href, apply_url=base + href, posted=None,
                        description="", source="Freshteam", _detail=("freshteam", base + href), _loc_pending=not loc))
    return out


def _hidden_json(page, element_id):
    """The JSON in <input type="hidden" id="..." value="...">, or None."""
    for tag in re.findall(r"<input\b[^>]*>", page, re.I):
        if re.search(r'\bid="' + re.escape(element_id) + '"', tag):
            v = re.search(r'\bvalue="([^"]*)"', tag)
            try:
                return json.loads(html.unescape(v.group(1))) if v else None
            except ValueError:
                return None
    return None


_JS_ESC = re.compile(r"\\(x[0-9a-fA-F]{2}|u[0-9a-fA-F]{4}|.)", re.S)
_JS_MAP = {"n": "\n", "t": "\t", "r": "\r", "b": "\b", "f": "\f", "v": "\v", "0": "\0"}


def _zoho_record(page):
    """The job record a Zoho Recruit job page holds in JSON.parse('...'), or {}."""
    for lit in re.findall(r"JSON\.parse\('(.*?)'\)", page, re.S):
        if "Posting_Title" not in lit:
            continue
        try:
            d = json.loads(_JS_ESC.sub(lambda m: chr(int(m.group(1)[1:], 16)) if len(m.group(1)) > 1
                                       else _JS_MAP.get(m.group(1), m.group(1)), lit))
        except ValueError:
            continue
        if isinstance(d, list) and d and isinstance(d[0], dict):
            return d[0]
    return {}


def fetch_zohorecruit(slug):
    for tld in ("in", "com"):  # a company's site is on one of Zoho's two data centres
        base = f"https://{slug}.zohorecruit.{tld}"
        try:
            r = get(f"{base}/jobs/Careers")
        except requests.exceptions.ProxyError:
            raise
        except requests.RequestException:
            continue
        if r.status_code != 200 or urlparse(r.url).netloc != urlparse(base).netloc:
            continue
        listed = _hidden_json(r.text, "jobs")
        if not isinstance(listed, list):
            continue
        meta = _hidden_json(r.text, "meta")
        org = meta.get("org_info") if isinstance(meta, dict) else None
        company = org.get("company_name") if isinstance(org, dict) else None
        out = []
        for j in listed:
            if not isinstance(j, dict) or not j.get("id") or j.get("Publish") is False:
                continue
            loc = _join_place(j.get("City"), j.get("State"), j.get("Country"))
            if j.get("Remote_Job") is True:
                loc = (loc + " (Remote)").strip()
            url = f"{base}/jobs/Careers/{j['id']}"
            exp = _years(j.get("Work_Experience"))
            desc = strip_html(j.get("Job_Description") or "")
            out.append(dict(title=j.get("Posting_Title") or j.get("Job_Opening_Name") or "", location=loc, url=url,
                            apply_url=url, posted=parse_date(j.get("Date_Opened")),
                            description=(f"Experience: {exp}\n" if exp else "") + desc, source="Zoho Recruit",
                            _company=company, **({} if desc else {"_detail": ("zohorecruit", url)})))
        return out
    return None


def _epoch(v):
    """Seconds or milliseconds since 1970 as a date."""
    try:
        v = float(v)
    except (TypeError, ValueError):
        return None
    return parse_date(v * 1000 if v < 1e11 else v) if v > 0 else None


def fetch_darwinbox(slug):
    base = f"https://{slug}.darwinbox.in"
    api = f"{base}/ms/candidateapi/job"
    items, page, link = [], 1, f"{base}/ms/candidate/careers/" + "{id}"
    while page <= 40:  # older portals: GET with page and limit
        r = get(api, params={"page": page, "limit": 50}, headers={"Accept": "application/json"})
        try:
            msg = (r.json() or {}).get("message") if r.status_code == 200 else None
        except ValueError:
            msg = None
        got = (msg or {}).get("jobs") if isinstance(msg, dict) else None
        if not isinstance(got, list) or not got:
            break
        items += got
        page += 1
        if len(items) >= int((msg or {}).get("jobscount") or 0):
            break
    if not items:  # newer portals: POST, ten jobs a page
        link = f"{base}/ms/candidatev2/main/careers/jobDetails/" + "{id}"
        for page in range(1, 61):
            try:
                r = session.post(f"{api}/alljobs", params={"companyId": "main"}, timeout=TIMEOUT,
                                 json={"companyId": "main", "page": page, "sort_option": "new", "limit": 10},
                                 headers={"Accept": "application/json", "Origin": base,
                                          "Referer": f"{base}/ms/candidatev2/main/careers/allJobs"})
                d = r.json() if r.status_code == 200 else {}
            except ValueError:
                d = {}
            got = d.get("data") if isinstance(d, dict) and d.get("status") == "success" else None
            if not isinstance(got, list) or not got:
                break
            items += got
            if len(items) >= int(d.get("job_counts") or 0) or len(got) < 10:
                break
        if not items and page == 1:
            return None
    out = []
    for j in items:
        if not isinstance(j, dict) or not j.get("id"):
            continue
        locs = next((v for v in (j.get("tool_tip_locations"), j.get("officelocation_show_arr_list")) if isinstance(v, list) and v), None)
        loc = "; ".join(dict.fromkeys(str(x).strip().rstrip(",") for x in locs if str(x).strip())) if locs else \
            str(j.get("locations") or j.get("officelocation_show_arr") or "")
        url = link.replace("{id}", str(j["id"]))
        exp = j.get("experience_from") if j.get("experience_from") not in (None, "") else None
        desc = strip_html(j.get("jd") or "")
        out.append(dict(title=j.get("designation_display_name") or j.get("title") or j.get("designation_name") or "",
                        location=loc, url=url, apply_url=url,
                        posted=_epoch(j.get("posted_on")) or parse_date(j.get("created_on")),
                        description=(f"Experience: {exp}+ years\n" if exp is not None else "") + desc, source="Darwinbox",
                        **({} if desc else {"_detail": ("darwinbox", f"{api}/{j['id']}")})))
    return out


def _detail_greenhouse(j, url):
    r = get(url)
    if r.ok:
        j["description"] = strip_html(r.json().get("content", ""))


def _detail_freshteam(j, url):
    r = get(url)
    jp = _json_ld_job(r.text) if r.ok else {}
    if jp:
        j["description"] = strip_html(jp.get("description") or "")
        j["posted"] = j.get("posted") or parse_date(jp.get("datePosted"))
        if j.get("_loc_pending"):
            j["location"] = _json_ld_place(jp)
        org = jp.get("hiringOrganization")
        if isinstance(org, dict) and org.get("name"):
            j["_company"] = org["name"]


def _detail_zohorecruit(j, url):
    r = get(url)
    rec = _zoho_record(r.text) if r.ok else {}
    if rec:
        exp = _years(rec.get("Work_Experience"))
        j["description"] = (f"Experience: {exp}\n" if exp else "") + strip_html(rec.get("Job_Description") or "")


def _detail_darwinbox(j, url):
    r = get(url, headers={"Accept": "application/json"})
    msg = (r.json() or {}).get("message") if r.ok else None
    rows = msg.get("job") if isinstance(msg, dict) else None
    o = rows[0] if isinstance(rows, list) and rows and isinstance(rows[0], dict) else {}
    text = strip_html(o.get("jd") or o.get("job_description") or "")
    if text:
        exp = _years(o.get("experience"))
        j["description"] = (f"Experience: {exp}\n" if exp else "") + text


DETAILERS = {"greenhouse": _detail_greenhouse, "freshteam": _detail_freshteam,
             "zohorecruit": _detail_zohorecruit, "darwinbox": _detail_darwinbox}


def _walk_facets(facets, parent=None):
    """Yield (facetParameter, descriptor, id) for every value in Workday's nested facet tree."""
    for f in facets or []:
        param = f.get("facetParameter") or parent
        for v in f.get("values") or []:
            if isinstance(v, dict) and "values" in v:
                yield from _walk_facets([v], v.get("facetParameter") or param)
            elif isinstance(v, dict):
                yield param, (v.get("descriptor") or ""), v.get("id")


class WorkdayTurns:
    """Spaces out the requests to Workday, which limits each group of its servers (wd1, wd3, wd5...) as a whole.
    Requests to a group start at least 0.5 s apart. When one is refused the whole group rests: 10 s, then 20 s, 30 s...
    while it keeps refusing. After two minutes of rest in all, the group is left alone until the next run."""
    GAP, REST, LIMIT = 0.5, 10, 120

    def __init__(self):
        self.lock, self.groups = threading.Lock(), {}

    @staticmethod
    def group(site):
        return (site.split(".") + [""])[1]  # "acme.wd5.myworkdayjobs.com" -> "wd5"

    def ask(self, site, send):
        """The answer to send(), asked when its group's turn comes and once more if refused. None: left for the next run."""
        with self.lock:
            g = self.groups.setdefault(self.group(site), dict(next=0, resting=0, in_a_row=0, rested=0, answered=0, refused=0))
        answer = None
        for _ in range(2):
            while True:
                with self.lock:
                    if g["rested"] > self.LIMIT:
                        return answer
                    now = time.monotonic()
                    wait = max(g["next"], g["resting"]) - now
                    if wait <= 0:
                        g["next"] = now + self.GAP
                        break
                time.sleep(wait)
            answer = send()
            with self.lock:
                if answer.status_code != 429:
                    g["answered"], g["in_a_row"] = g["answered"] + 1, 0
                    return answer
                g["refused"] += 1
                now = time.monotonic()
                if now >= g["resting"]:  # refusals that arrive together count once
                    g["in_a_row"] += 1
                    g["rested"] += self.REST * g["in_a_row"]
                    g["resting"] = now + self.REST * g["in_a_row"]
        return answer

    def report(self):
        return "; ".join(f"{name} {g['answered']} answered" + (f", {g['refused']} refused, rested {g['rested']} s" if g["refused"] else "")
                         for name, g in sorted(self.groups.items()))


class PartOfAList(list):
    """The jobs read before the site stopped answering: some of the company's list, so the others may still be open."""


def fetch_workday(spec, cities_kw, turns=None):
    """Workday: narrow to India with the site's own location facet, then read the whole list. A company with more than
    400 jobs there is searched by role term instead, which takes fewer requests."""
    host, tenant, site = spec.split("|")
    base = f"https://{host}/wday/cxs/{tenant}/{site}"
    turns = turns or WorkdayTurns()

    def ask(facets, term="", page=0, limit=20):
        r = turns.ask(host, lambda: post(f"{base}/jobs", {"appliedFacets": facets, "limit": limit, "offset": page * 20, "searchText": term}))
        return (429, {}) if r is None else (r.status_code, r.json() if r.status_code == 200 else {})

    status, first = ask({}, limit=1)
    if status != 200:
        raise RuntimeError(f"Workday HTTP {status}")
    facets = list(_walk_facets(first.get("facets")))
    applied = {}
    for param, desc, fid in facets:
        if param and fid and desc.strip().lower() == "india" and "country" in param.lower():
            applied = {param: [fid]}
            break
    if not applied:  # no country facet: pick the location values that name one of our cities
        by_param = {}
        all_kw = [k for kws in cities_kw.values() for k in kws]
        for param, desc, fid in facets:
            d = desc.lower()
            if param and fid and "loc" in param.lower() and (any(k in d for k in all_kw) or "india" in d):
                by_param.setdefault(param, []).append(fid)
        if by_param:
            p = max(by_param, key=lambda k: len(by_param[k]))
            applied = {p: by_param[p]}
    seen, out = set(), []

    def read(term="", page=0):
        """Keeps the new jobs on one page of the list. Returns the site's answer, and whether a next page may follow."""
        status, data = ask(applied, term, page)
        posts = data.get("jobPostings") or []
        for j in posts:
            path = j.get("externalPath", "")
            if not path or path in seen:
                continue
            seen.add(path)
            out.append(dict(title=j.get("title", ""), location=j.get("locationsText", ""),
                            url=f"https://{host}/en-US/{site}{path}", apply_url=f"https://{host}/en-US/{site}{path}",
                            posted=parse_date(j.get("postedOn")), description="", source="Workday",
                            wd_detail=f"{base}{path}", _india_only=bool(applied)))
        return status, data, len(posts) == 20

    status, data, _ = read()
    if status != 200:
        raise RuntimeError(f"Workday HTTP {status}")
    pages = -(-(data.get("total") or 0) // 20)
    if pages <= WORKDAY_PAGES:
        searches = [("", range(1, pages))]
    else:
        searches = [(term, range(3 if term == "data" else 1 if term in ("intern", "graduate") else 2)) for term in ROLE_SEARCH_TERMS]
    for term, numbers in searches:
        for page in numbers:
            status, _, more = read(term, page)
            if status != 200:
                return PartOfAList(out)
            if not more:
                break
    return out


def fetch_amazon(cities):
    """amazon.jobs ignores its location filters, so search each city name and page through."""
    out, seen = [], set()
    for city in cities:
        offset = 0
        while True:
            r = get("https://www.amazon.jobs/en/search.json",
                    params={"base_query": city, "result_limit": 100, "offset": offset, "sort": "recent"})
            if r.status_code != 200:
                break
            data = r.json()
            for j in data.get("jobs", []):
                if j.get("id_icims") in seen:
                    continue
                seen.add(j.get("id_icims"))
                url = "https://www.amazon.jobs" + j.get("job_path", "")
                out.append(dict(title=j.get("title", ""), location=j.get("normalized_location") or j.get("location", ""),
                                url=url, apply_url=url, posted=parse_date(j.get("posted_date")),
                                description=strip_html(j.get("description") or "") + "\nBasic qualifications\n"
                                + strip_html(j.get("basic_qualifications") or "") + "\nPreferred qualifications\n"
                                + strip_html(j.get("preferred_qualifications") or ""),
                                source="Amazon Jobs", campus=bool(j.get("university_job") or j.get("is_intern")),
                                manager=bool(j.get("is_manager"))))
            offset += 100
            if offset >= data.get("hits", 0) or offset >= 1000:
                break
    return out


# These feeds list every open job, so a job that was there before and isn't now has closed. (Workday and Amazon are searched
# by keyword instead: a job missing from their results may still be open.)
FULL_FEEDS = {"greenhouse": "Greenhouse", "lever": "Lever", "ashby": "Ashby", "smartrecruiters": "SmartRecruiters", "workable": "Workable",
              "keka": "Keka", "freshteam": "Freshteam", "zohorecruit": "Zoho Recruit", "darwinbox": "Darwinbox"}
FETCHERS = {"greenhouse": fetch_greenhouse, "lever": fetch_lever, "ashby": fetch_ashby,
            "smartrecruiters": fetch_smartrecruiters, "workable": fetch_workable, "keka": fetch_keka,
            "freshteam": fetch_freshteam, "zohorecruit": fetch_zohorecruit, "darwinbox": fetch_darwinbox}
PROBE_KINDS = ("greenhouse", "lever", "ashby", "smartrecruiters", "workable")  # where a bare name is looked up


# ----------------------------------------------------------------- matching
def match_role(title, roles, excludes):
    t = " " + title.lower() + " "
    if any(x in t for x in excludes):
        return None
    for role, kws in roles.items():
        for kw in kws:
            if re.search(r"(?<![a-z])" + re.escape(kw) + r"(?![a-z])", t):
                return role
    return None


# "Campus Hiring", but not a building: "Mumbai (I-Think Techno Campus)"
_CAMPUS = "".join(f"(?<!{w} )" for w in ("tech", "techno", "technology", "business", "office", "corporate", "park", "city")) + "campus"
OTHER_TECH = "Other tech roles"  # QA, cloud, security, graduate trainee... only looked for at fresher level
EARLY_TITLE = (r"\b(?:interns?|internships?|trainees?|apprentice\w*|freshers?|graduate|new (?:college )?grads?|campus|entry[- ]level|early[- ](?:careers?|talent)|"
               r"university|students?|junior|jr|associate (?:software|engineer|developer|data|analyst|technolog\w+|systems?|product analyst|qa|test|cloud|security|applications?)\w*)\b")
_EARLY_TITLE = re.compile(EARLY_TITLE.replace("|campus|", f"|{_CAMPUS}|") + r"|(?-i:\bGET\b)", re.I)
_NOT_TECH_T = re.compile(
    r"\b(?:sales|marketing|hr|human resources?|talent|recruit\w*|financ\w+|account(?:s|ing|ant|ancy)?|tax\w*|audit|legal|law|procurement|purchase|buyer|supply|logistics|shipping|warehouse|stores?|"
    r"mechanical|civil|electrical|chemical|structur\w+|production|manufactur\w*|maintenance|machin\w+|mould\w*|weld\w*|paint\w*|masking|crane|propulsion|hvac|mep|bim|cad|site|field|installation|service engineer|"
    r"quality control|ipqa|nurse|clinical|pharma\w*|medical|bio\w*|lab|hotel|guest|food|kitchen|culinary|housekeeping|front office|customer (?:service|care)|voice process|tele\w*|collections|"
    r"business development|growth|social media|content|graphic|video|animation|3d|2d|artist|cgi|admin\w*|secretar\w*|communications?|public relations?|driver|retail|teach\w*|faculty|professor|curriculum|trainer|"
    r"insurance|underwrit\w*|actuar\w*|compliance|kyc|aml|payroll|event|fashion|merchandis\w*|market research|architecture|urban planner|planning|ca fresher|diploma|iti|homologation|acoustic|solar|oil|gas|people|"
    r"training(?! engineer)|course|bootcamp|unpaid|volunteers?|fp&a|shareholder|consumer|designer|game design|bms|project management)\b", re.I)
_FAMILY_T = (
    ("AI Engineer", re.compile(r"\b(?:ai|ml|aiml|gen ?ai|agentic|machine learning|deep learning|nlp|llms?|computer vision|image processing|artificial intelligence|generative|fde|forward[- ]deployed)\b", re.I)),
    ("Data Scientist", re.compile(r"\bdata scien", re.I)),
    ("Data Engineer", re.compile(r"\bdata eng\w+|\b(?:etl|database|data platform|big data|data warehouse|data steward)\b", re.I)),
    ("Data / Product Analyst", re.compile(r"\b(?:data(?! cent(?:er|re))|analytics|business analy\w+|bi|power bi|reporting|insights|product (?:management|operations|analy\w+|intern|trainee|specialist))\b", re.I)),
    ("Software Engineer", re.compile(r"\b(?:software|developer|programm(?:er|ing)|sde|swe|full[- ]?stack|back[- ]?end|front[- ]?end|web|android|ios|mobile app\w*|python|java|javascript|dot ?net|react|node|angular|php|shopify|flutter|golang|salesforce|power platform|abap|sql)\b|\.net\b", re.I)),
    (OTHER_TECH, re.compile(r"\b(?:qa|sdet|quality (?:assurance|analyst)|software test\w*|test(?:ing)? (?:engineer|analyst|automation|associate)|automation (?:engineer|test\w*)|devops|sre|site reliability|cloud|cyber\w*|"
                            r"security (?:engineer|analyst|research\w*|consultant|platform)|embedded|firmware|vlsi|network engineer|it (?:intern|apprentice|development|trainee)|technology (?:intern|apprentice|analyst|trainee)|"
                            r"(?:intern|apprentice|trainee)\W+(?:it|technology)|robotics|research engineer\w*)\b", re.I)))
_OPEN_T = re.compile(r"\b(?:engineer\w*|technolog\w+|technical|it|r&d|research|consultant|analyst|programmes?|programs?|interns?|internships?|trainees?|campus|freshers?|graduate|systems?|solutions?|platform)\b", re.I)
_SOFTWARE = re.compile(r"\b(?:computer science|software|programming|coding|python|java(?:script)?|sql|html|react|node|cloud|aws|azure|apis?|databases?|data structures|algorithms|machine learning|web|linux|git|scripting|information technology)\b|c\+\+|\.net\b", re.I)
_HARDWARE = re.compile(r"\b(?:mechanical|civil|electrical|chemical|autocad|solidworks|hvac|plc|welding|machining|assembly line|shop ?floor|production line|tooling|casting|gd&t|hydraulics?|pneumatics?)\b", re.I)


def about_software(text):
    """True when a posting's text is plainly about software or data, for titles that don't say ("Graduate Engineer Trainee")."""
    soft, hard = ({m.group(0).lower() for m in rx.finditer(text or "")} for rx in (_SOFTWARE, _HARDWARE))
    return len(soft) >= 4 and len(soft) > 2 * len(hard)


def fresher_role(title, excludes=()):
    """The role family of a fresher role whose title the role words miss ("Software Engineering Intern"), "?" when only
    its text can tell ("Graduate Engineer Trainee"), or None."""
    t = (title or "").replace("_", " ")
    if not _EARLY_TITLE.search(t) or _NOT_TECH_T.search(t) or any(x in f" {t.lower()} " for x in excludes):
        return None
    return next((family for family, rx in _FAMILY_T if rx.search(t)), "?" if _OPEN_T.search(t) else None)


_BANKS = re.compile(r"goldman sachs|morgan stanley|jp ?morgan|j\.p\. morgan|bank of america|\bciti\b|barclays|deutsche bank|\bubs\b|nomura|bnp paribas|blackrock|state street|wells fargo", re.I)


def says_software(title):
    """False for titles such as "Associate Engineer" or "Product Developer" that could be any kind of engineering."""
    t = re.sub(r"\bproduct develop\w+", "", (title or "").replace("_", " "), flags=re.I)
    return any(rx.search(t) for _, rx in _FAMILY_T)


def bank_associate(job):
    """At investment banks an Associate has about three years behind them; the entry level is Analyst."""
    if job.get("fit") != "Apply" or job.get("exp_text") != "not stated" or "new-grad" in job.get("why", ""):
        return False
    return bool(_BANKS.search(job.get("company") or "") and re.search(r"\bassociate\b", job["title"], re.I) and not _LEARNER_T.search(job["title"]))


def match_cities(loc, cities_kw):
    l = (loc or "").lower()
    return [c for c, kws in cities_kw.items()
            if any(re.search(r"(?<![a-z])" + re.escape(k) + r"(?![a-z])", l) for k in kws)]


def where_label(loc, cities_kw, cfg):
    """Returns (cities matched, label) or ([], None) when the job is not in a wanted place."""
    hit = match_cities(loc, cities_kw)
    if hit:
        return hit, ", ".join(hit)
    l = (loc or "").lower()
    if re.search(r"(?<![a-z])(?:india|ind)(?![a-z])", l):  # not "Indiana"
        if cfg.get("accept_remote_india", True) and any(w in l for w in ("remote", "anywhere", "work from home", "virtual")):
            return [], "Remote (India)"
        # "India" alone, with no city named anywhere in the location
        if cfg.get("accept_india_unspecified", True) and re.fullmatch(r"[\s,;()-]*(india|ind|in)[\s,;()-]*", l):
            return [], "India (city not stated)"
    return [], None


# ----------------------------------------------------------------- can you apply? (checked against your profile)
VERDICTS = ["Apply", "Stretch", "Maybe", "Not eligible"]
DEFAULT_PROFILE = {"degree_level": "bachelor", "graduation_year": 2026, "experience_years": 0}
_NUMW = {"one": 1, "two": 2, "three": 3, "four": 4, "five": 5, "six": 6, "seven": 7, "eight": 8, "nine": 9, "ten": 10,
         "eleven": 11, "twelve": 12, "fifteen": 15}
_N = r"\b(\d{1,2}(?:\.\d)?|" + "|".join(_NUMW) + r")"
YEARS_RX = re.compile(
    _N + r"\s*(?:\(\s*\d{1,2}\s*\)\s*)?(\+|plus|or more|or above|and above)?\s*(?:(?:-|–|—|to)\s*" + _N +
    r"\s*\+?\s*)?(?:years?|yrs?)(?![a-z])", re.I)
MONTHS_RX = re.compile(_N + r"\s*\+?\s*(?:(?:-|–|—|to)\s*" + _N + r"\s*\+?\s*)?months?(?![a-z])", re.I)
_EXP_MONTHS = re.compile(r"experience|\bexp\b|exposure|hands[- ]on", re.I)  # other months are lengths: "a 6 months contract", "after 3 months"
_EXP_WORDS = re.compile(r"experience|\bexp\b|\bexpertise|hands[- ]on|industry|professional|working|\bwork|track record|"
                        r"\b(?:intermediate|advanced|expert|proficient|entry[- ]level)\s*\(|"
                        r"\bin (?:a|an|the) (?:similar|related|relevant)|background|\bas an? |\bof (?:building|develop|design|"
                        r"work|deliver|lead|manag|programming|coding|analy|using|apply|deploy)", re.I)
# "30 years in business" is about the company, "3 years in business analysis" is about you
_IN_BUSINESS = (r"in business(?!\s*[/&]?\s*(?:analy|intel|develop|process|operat|system|applic|consult|function|domain|manag|admin|financ|"
                r"strateg|transform|report|research|require|partner|unit|role|or\b))")
_NOT_EXP_AFTER = re.compile(r"\s*(?:-|\s)?(?:(?:of )?(?:full[- ]?time |regular |formal )?(?:education|schooling)\b|old|of age|ago|degree|bachelor|program|course|college|university|undergrad|"
                            r"warranty|contract|bond|tenure|horizon|plan\b|roadmap|anniversary|journey|history|" + _IN_BUSINESS + r"|"
                            r"(?:government |paid |full[- ]time )?(?:apprentice|(?:internship|training|traineeship|rotation\w*)\b(?! (?:or |and )?(?:\w+ )?experience)))", re.I)  # "1 Year Apprenticeship"
_NOT_EXP_BEFORE = re.compile(r"(?:within|after|every|first|next|last|past|since|founded|established|over the|for the|"
                             r"in the|gain|earn|duration of|tenure of|bond of|aged?|age of|"
                             r"(?<!experience )(?:period|duration|tenure|term|length)\s*[:–-])\s*(?:the\s+)?(?:last\s+|past\s+|next\s+)?$", re.I)  # "Period: 1 Year"
_DEGREE_PLUS = re.compile(r"(?:\+|&|\band|\bwith|\bplus)\s*(?:a\s+)?(?:min(?:imum)?\.?\s+(?:of\s+)?|at least\s+)?$", re.I)  # "Bachelors + 7 years"
_POST_ADV = re.compile(r"\b(?:post|after)[- ]+(?:an?\s+|your\s+|the\s+)?(?:master(?:'|’)?s\b|mba\b|ph\.?\s?d|doctora)", re.I)  # "2 years post-PhD"
_COMPANY_CTX = re.compile(r"\b(?:we have|we've|we are|we were|our (?:company|history|founders?|clients?|journey)|founded|"
                          r"established|legacy|trusted by|serving (?:clients|customers)|(?:years?|yrs?|been) " + _IN_BUSINESS + r")\b", re.I)
_CANDIDATE_CTX = re.compile(r"\b(?:you|your|candidate|applicant|someone|individual|looking for|seeking|need|require|"
                            r"must|should|minimum|at least|ideal|targeting|hiring (?:for|an?|our))\w*", re.I)
_PREF_CLAUSE = re.compile(r"\b(?:preferred(?!\s+(?:programming|coding|scripting|languages?)\b)|a plus|is a plus|plus point|nice[- ]to[- ]have|good[- ]to[- ]have|desirable|"
                          r"added advantage|an advantage|advantageous|bonus|would be great|beneficial|not required|"
                          r"not mandatory|optional)\b|^\W*(?:preferably|ideally)\b", re.I)
_HEAD_VOCAB = set("""basic minimum required requirement requirements qualification qualifications experience experiences
    skill skills education educational eligibility criteria and & / must have has must-have must-haves key essential technical
    job who you are what you'll you’ll youll need bring we're we’re looking for about your profile the role responsibilities
    responsibility description do will candidate desired preferred nice to good bonus points plus additional information
    work professional background ideal our benefits perks offer us company team why join a an of in is this core primary
    secondary area areas expertise knowledge competencies competency tools technologies tech stack mandatory optional
    specific general overview summary position opportunity details you've you’ve got should would great it be if stand out
    nice-to-have nice-to-haves good-to-have haves extra credit brownie added advantage desirable likely succeed success
    shine ideally requisites pre-requisites prerequisites set we offer life at that make makes really certification
    certifications or""".split())
_HEAD_PREF = re.compile(r"\b(?:preferred|nice|bonus|plus|desirable|advantage|brownie|extra|stand out|ideally|good to have|"
                        r"good-to-have|optional)\b")
_HEAD_OTHER = re.compile(r"\b(?:benefits|perks|offer|why join|about us|about the company|about the team|our company|life at|"
                         r"compensation)\b")
_HEAD_REQ = re.compile(r"\b(?:qualification|requirement|experience|skill|education|eligibility|must|essential|mandatory|"
                       r"who you are|need|bring|looking for|about you|your profile|candidate|role|responsibilit|description|"
                       r"succeed|background|knowledge|expertise|competenc|prerequisite|pre-requisite|requisite)")
_KV_REQ = re.compile(r"^[\W_]*(?:total |relevant |work |minimum |required )?(?:experience(?: required| level| range)?|exp|"
                     r"years of experience|qualifications?|education(?:al qualifications?)?|degree)\s*[:\-–]", re.I)
_OTHER_HEAD = re.compile(r"^[\W_]*(?:about (?:us|the company|the team|(?!the\b|you\b)[A-Z][\w&.]+(?:\s[A-Z][\w&.]+)?)|"
                         r"who we are|our (?:story|mission|culture|values|commitment|company)|(?:our |the )?benefits|perks|"
                         r"what we offer|why (?:join|work)[^:]{0,30}|equal (?:employment|opportunity)[^:]{0,30}|eeo\w*|"
                         r"diversity[^:]{0,30}|life at [^:]{1,30}|compensation[^:]{0,20}|salary[^:]{0,20})\s*:?\s*$", re.I)


def _heading(s):
    """'req' / 'pref' / 'other' when the line is a section heading, else None."""
    if len(s) > 60 or re.match(r"^[-•*·▪●◦\d]", s):
        return None
    if _OTHER_HEAD.match(s):
        return "other"
    words = re.findall(r"[\w'’&/-]+", s.lower())
    if not words or len(words) > 7 or any(w not in _HEAD_VOCAB for w in words):
        return None
    low = " ".join(words)
    if _HEAD_PREF.search(low) and re.search(r"\b(?:requirements?|required|minimum|basic|mandatory)\b", low):
        return "req"  # "Requirements and preferred experience": the lines say which is which
    for kind, rx in (("pref", _HEAD_PREF), ("other", _HEAD_OTHER), ("req", _HEAD_REQ)):
        if rx.search(low):
            return kind
    return None


_SENT_SPLIT = re.compile(r"(?<=[.!?;])\s+(?=[A-Z0-9(])|(?<=[a-z]{2}\.)(?=[A-Z0-9])|\s*[•·▪●◦➢➤►✓✔]\s*")
_ABBREV_END = re.compile(r"(?:\b(?:e\.g|i\.e|etc|vs|incl|approx|no|sr|jr|min|max|[A-Za-z])\.|\b[A-Z][a-z]?\.[A-Z]?[a-z]*\.?)$")


def _sentences(line):
    """Split a long line into sentences and inline bullets, without breaking 'e.g.', 'Ph.D.' or 'B.Tech.'"""
    out = []
    for piece in _SENT_SPLIT.split(line):
        piece = piece.strip()
        if not piece:
            continue
        if out and _ABBREV_END.search(out[-1]):
            out[-1] += " " + piece
        else:
            out.append(piece)
    return out


_PHD = re.compile(r"\b(?:ph\.?\s?d\.?|doctorate|doctoral)(?![a-z])", re.I)
_MASTER = re.compile(r"(?:\bmaster(?:'|’|´)s\b|\bmasters\b(?!\s+data)|\bmaster\s+(?:of|degree|in|program\w*)\b|\bm\.?\s?tech\b|\bm\.\s?sc\b|\bmsc\b|\bm\.?\s?stat\b|\bmca\b|\bmba\b|\bpgdm\b|"
                     r"\bpost[- ]?graduat\w*|\badvanced degree|(?<!under)(?<!under-)\bgraduate degree|\bgraduate studies)", re.I)
_AFTER_A = r"(?:(?<=\ba )|(?<=\ban )|(?<=ing )|(?<=\bor )|(?<=[,:(/] ))"  # "pursuing a B.S." at the end of a clause
_MASTER_CS = re.compile(r"\b(?:M\.S\.?|MS|M\.E\.?|ME)(?=\s*(?:/|\bin\b|\bdegree|\bor\s+Ph|,\s*(?:or\s+)?Ph|\())|(?<=/)\s?(?:MS|ME|M\.S\.?)\b|" +
                        r"(?=M)" + _AFTER_A + r"(?:M\.S\.?|MS|M\.E\.?|ME)\s*$")
_BACH = re.compile(r"(?:\bbachelor(?:'|’|´)?s?\b|\bundergrad\w*|\bb\.?\s?tech\b|\bb\.\s?sc\b|\bbsc\b|\bbca\b|\bb\.\s?com\b|\bbba\b|"
                   r"\bany graduate\b|\bengineering (?:degree|students?|graduates?)\b|\bdegree or (?:a )?post[- ]?graduat|(?<!post )(?<!post-)\bgraduate (?:in|with|from)\b|"
                   # "graduation" is a Bachelor's in India, but not in "expected graduation within 12 months"
                   r"(?=graduation)(?<!post )(?<!post-)" + "".join(f"(?<!{w} )" for w in ("expected", "anticipated", "until", "before", "after", "upon", "of", "your", "their", "to", "from", "near", "on")) +
                   r"\bgraduation\b(?!\s*(?:dates?|years?|within|by|between|status|timeline|on|no later|is|month|ceremony|gown|in\s+(?:20|the|spring|summer|fall|winter|may|june|dec)|\(?20)\b)|"
                   r"\b(?:4|four)[- ]year (?:college |university )?degree)", re.I)
_BACH_CS = re.compile(r"\b(?:B\.S\.?|BS|B\.E\.?|BE|UG)(?=\s*(?:/|,|&|\||\bin\b|\bdegree|\bor\b|\band\b|\())|(?<=/)\s?(?:BS|BE|B\.S\.?|B\.E\.?)\b|" +
                      r"(?=[BU])" + _AFTER_A + r"(?:B\.S\.?|BS|B\.E\.?|BE|UG)\s*$")
# "Master's or equivalent experience" leaves a door open; "Master's in an equivalent field" and "with equivalent experience" don't
_SOFT_ADV = re.compile(r"\bor\s+(?:an?\s+|its\s+|the\s+)?equivalent\b(?!\s+(?:[\w’'-]+\s+){0,2}(?:fields?|disciplines?|degrees?|majors?|programs?|programmes?|subjects?|branch))|"
                       r"(?<!with )(?<!and )(?<!plus )\bequivalent\s+(?:\w+\s+){0,2}experience\b|" +
                       "".join(f"(?<!{w} )" for w in ("research", "academic", "project", "internship", "industrial", "professional", "relevant", "practical", "work", "clinical")) +
                       r"\bor\s+(?:relevant\s+|practical\s+|professional\s+|industry\s+|work\s+)?experience\b", re.I)
_ANY_DEGREE = re.compile(r"\b(?:degree|diploma)\b", re.I)
# "An MBA, complemented by a Bachelor's in engineering" asks for both; "enrolled in an MBA program" is for MBA students
_AND_BACH = re.compile(r"\b(?:complemented|coupled|combined|along|together|in addition)\b[\s\w]{0,12}?\b(?:bachelor|undergrad|b\.?\s?tech)", re.I)
_MBA_STUDENT = re.compile(r"\b(?:enrolled|pursuing|students?|studying)\b[^.;]{0,50}\b(?:MBA|PGDM)\b|\b(?:MBA|PGDM) (?:students?|interns?|candidates?)\b", re.I)
# colleges an opening can be limited to: "IIT or NIT freshers", "B.Tech from a Tier-1 college". Not a limit: "founded by IIT alumni"
_TOP_COLLEGE = (r"(?:\b(?:IITs?|NITs?|IIITs?|IISc|BITS)\b|(?i:\b(?:tier[\s-]*(?:1|one|I\b)|top[- ]tier|premier|top)(?:[\s/&-]+\w+){0,2}?[\s/-]+"
                r"(?:colleges?|institut\w+|universit\w+|programs?|campus(?:es)?|b[- ]?schools?)\b))")
_TOP_ANY = re.compile(_TOP_COLLEGE)
_TOP_ONLY = re.compile(r"(?i:\b(?:from|out of|at))\s+(?:[\w()'’-]+[\s,/]+){0,3}?" + _TOP_COLLEGE + r"|" + _TOP_COLLEGE +
                       r"(?i:[\s/,-]+(?:\w+[\s/,-]+){0,3}?(?:only|freshers?|graduates?|grads?|students?|candidates?)\b)|^\W*" + _TOP_COLLEGE + r"\W*$")
_NO_LIMIT = re.compile(r"\balum|\b(?:co-?)?found(?:ed|ers?|ing)\b|\b(?:built|led|backed|started|run) by\b|\bteam (?:of|from|with|has|is)\b|\btier[\s-]*(?:2|3|two|three|II)\b|"
                       r"\bprefer|\bideally\b|\bplus\b|\badvantage|\bdesirable\b|\bbonus\b|\bnot (?:just|only|limited|necessarily)\b", re.I)
_OWN_TOP = re.compile(r"\b(?:IIT|NIT|IIIT|IISc|BITS)\b|\b(?:Indian|National) Institute of (?:Information )?(?:Technology|Science)\b|\bBirla Institute of Technology and Science\b", re.I)
_SPLIT_HARD = re.compile(r";|\bOR\b")
_OR_DEGREE = re.compile(r",?\s+or\s+(?=(?:an?\s+)?(?:bachelor|master|ph\.?\s?d|doctor|b\.?s\b|m\.?s\b|b\.?\s?tech|m\.?\s?tech|"
                        r"b\.?e\b|m\.?e\b|mba|mca|post|under))|"
                        r"(?<=years)\s*,\s*(?=(?:bachelor|master|ph\.?\s?d|doctor)[^,]{0,80}\d\s*\+?\s*years)", re.I)


def _clauses(line):
    """Split alternatives such as "Bachelor's with 5+ years, or Master's with 3+ years" into separate clauses,
    but keep short lists like "MS or PhD" and "Bachelor's or Master's degree" together."""
    out = []
    for part in _SPLIT_HARD.split(line):
        last = 0
        for m in _OR_DEGREE.finditer(part):
            if len(part[last:m.start()].split()) >= 3:
                out.append(part[last:m.start()])
                last = m.end()
        out.append(part[last:])
    return out
_SENIOR_T = re.compile(r"\b(?:senior|sr|lead|leader|(?<!technical )staff|smts|lmts|pmts|principal|manager|mgr|director|head|vp|avp|svp|evp|vice president|architect|"
                       r"chief|distinguished|fellow)\b|\b(?:III|IV|V)\b|(?<![\w-])(?:3|4|5)$|\bL[5-9]\b", re.I)
_LEVEL2_T = re.compile(r"\bII\b|(?<![\w-])2(?:$|\s*[,(-])")
_EARLY_T = re.compile(r"\b(?:intern|interns|internship|trainee|apprentice\w*|fresher|freshers|graduate|grad|new grad|" + _CAMPUS + r"|"
                      r"entry[- ]level|junior|jr|early[- ]careers?|university|student|co-?op|summer analyst)\b", re.I)
# "Software Developer, 2027 Leadership Development Program": a yearly intake, usually for that year's graduates
_INTAKE_T = re.compile(r"(?=.*\b(20(?:2[4-9]|30))\b).*\b(?:development|leadership|rotation\w*|talent|career|technology|engineering|analyst) program(?:me)?\b"
                       r"(?! (?:manage\w+|lead|director|coordinator|analyst)\b)", re.I)
_LEVEL1_T = re.compile(r"(?<=[a-z] )I\b(?=\s*(?:$|[,(\-–]))|(?<![\w-])1(?=\s*(?:$|[,(\-–]))")
_ASSOC_T = re.compile(r"\bassociate\b(?!\s+(?:director|manager|principal|vice|vp|partner|architect|lead))", re.I)
_EARLY_D = re.compile(r"\b(?:freshers?|fresh graduates?|recent graduates?|new grads?|new graduates?|entry[- ]level|early[- ]career|"
                      r"no (?:prior |previous )?(?:work )?experience (?:is )?(?:required|needed)|campus (?:hire|hiring|recruitment|drive)|"
                      r"final[- ]year students?|currently (?:pursuing|enrolled)|students? graduating|university graduates?)\b", re.I)
# blurbs that mention freshers without hiring them, and skill tables ("Power BI - Entry Level (1-3 Years)")
_BLURB = re.compile(r"\bfrom entry[- ]level\b|\bwhether you|\bmillions of\b|\b(?:every|all|any) (?:career )?(?:levels?|stages?)\b|\bGPA\b|\bentry[- ]level\s*\(\s*\d|"
                    r"\b(?:intermediate|advanced|expert)\s*\(\s*\d|\bmentor(?:ing)?\b", re.I)


_INVITES = re.compile(r"\bfreshers?\b[^.\n]{0,90}?\b(?:encouraged|welcomed?|eligible|(?:can|may|could) (?:also )?apply|considered|invited|preferred)\b|"
                      r"\bopen (?:to|for) (?:all )?freshers?\b|\bfreshers? only\b|\bonly freshers?\b|\b(?:welcom|accept)\w* freshers?\b", re.I)


def _early_wording(desc, words=_EARLY_D):
    """The first place where a posting itself says it takes freshers, or None. `words=_INVITES`: only a plain invitation."""
    for m in words.finditer(desc):
        line = desc[desc.rfind("\n", 0, m.start()) + 1:].split("\n", 1)[0]
        at = m.start() - (desc.rfind("\n", 0, m.start()) + 1)
        if not _BLURB.search(line[max(0, at - 110):at + 80]):
            return m
    return None


_BATCH_KW = re.compile(r"batch|graduat\w*|pass(?:ing|ed)?[- ]?outs?|class of|year of passing|\byop\b|completion of", re.I)
_LATER = re.compile(r"or later|onwards?|and after|or after|and beyond|& after|or above", re.I)


def _num(s):
    s = (s or "").lower()
    return float(_NUMW[s]) if s in _NUMW else float(s)


_NOT_EXP_CLAUSE = re.compile(r"\b(?:bond|service agreement|agreement|contract|commitment|lock[- ]in|tenure|duration|notice period|"
                             r"probation|stipend|internship period|training period|age|aged|age limit|gap|warranty)\b", re.I)


_AT_MOST = re.compile(r"(?:\bup ?to|\b(?:no|not) more than|\bless than|\bfewer than|\bunder|\bbelow|\bmax(?:imum)?\.?(?: of)?|[<≤])\s*[~≈]?\s*$", re.I)


_NOT_ASKED = re.compile(r"\(?(?:typically\s+)?\b(?:\d|one)\+? (?:year|yr)s?(?: of)?(?: \w+)? experience\s*(?:=|equals)\s*(?:\d|one) (?:year|yr)s?(?: of)? \w+\)?|"  # "1 year experience = 1 year education"
                        r"(?:\b\d{1,2}\s*\+?\s*(?:years?|yrs?)\s*[,|/]?\s*){4,}", re.I)  # a form's tick boxes: "1+ years 3+ years 5+ years 7+ years"
_YEARS_DOING = re.compile(r"^[\W_]*\d{1,2}\s*\+?\s*(?:years?|yrs?)\s+(?:shipping|building|developing|designing|writing|coding|programming|managing|leading|"
                          r"operating|delivering|maintaining|testing|using|deploying|implementing|supporting)\b", re.I)


def _years_in(clause):
    """Experience years asked in one clause: list of (min, max or None, text)."""
    out = []
    clause = _NOT_ASKED.sub(" ", clause)
    if _NOT_EXP_CLAUSE.search(clause) and not re.search(r"experience", clause, re.I):
        return out  # "Service bond: 2 years", "Age limit: 18-24 years"
    for rx, scale in ((YEARS_RX, 1.0), (MONTHS_RX, 1 / 12)):
        for m in rx.finditer(clause):
            lo = _num(m.group(1)) * scale
            hi_raw = m.group(3) if rx is YEARS_RX else m.group(2)
            hi = _num(hi_raw) * scale if hi_raw else None
            if lo > 20 or (hi and hi > 25) or (hi is not None and hi < lo):
                continue
            if rx is MONTHS_RX and not _EXP_MONTHS.search(clause):
                continue
            before, after = clause[max(0, m.start() - 40):m.start()], clause[m.end():m.end() + 45]
            if _NOT_EXP_AFTER.match(after) or _NOT_EXP_BEFORE.search(before):
                continue
            near = clause[max(0, m.start() - 70):m.end() + 70]
            bare = len(clause.strip(" .:-–")) <= len(m.group(0)) + 14
            if not (bare or _EXP_WORDS.search(near) or re.match(r"\s*(?:of|in|as|with|'|’)\b", after) or _YEARS_DOING.match(clause)
                    or (_DEGREE_PLUS.search(before) and _degrees(clause[:m.start()]))):
                continue
            if _COMPANY_CTX.search(clause) and not _CANDIDATE_CTX.search(clause):
                continue
            if hi is None and _AT_MOST.search(before):  # "up to 2 years", "no more than 18 months": freshers fit
                lo, hi = 0.0, lo
                txt = f"up to {hi:g} yrs" if rx is YEARS_RX else f"up to {m.group(1)} months"
            elif rx is YEARS_RX:
                txt = f"{lo:g}-{hi:g} yrs" if hi is not None else f"{lo:g}+ yrs"
            else:
                txt = f"{m.group(1)}{'-' + m.group(2) if m.group(2) else '+'} months"
            out.append((lo, hi, txt))
    return out


def _title_years(title):
    """Years named in the title itself ("Java Developer (3-5 years)"), as a list like _years_in gives."""
    out = []
    for m in YEARS_RX.finditer(title):
        lo, hi, before, after = _num(m.group(1)), _num(m.group(3)) if m.group(3) else None, title[:m.start()], title[m.end():]
        lasts = re.match(r"\W*(?:graduate|trainee|fellowship|residency|development)\b", after, re.I) \
            or re.search(r"\b(?:program(?:me)?|fellowship|apprenticeship|internship|traineeship|scheme|contract)\W*$", before, re.I)  # "2 Year Graduate Programme"
        if lo <= 20 and (hi is None or lo <= hi <= 25) and not lasts and not _NOT_EXP_AFTER.match(after) and not _NOT_EXP_BEFORE.search(before):
            out.append((lo, hi, f"{lo:g}-{hi:g} yrs" if hi is not None else f"{lo:g}+ yrs"))
    return out


def _degrees(clause):
    d = set()
    if _PHD.search(clause):
        d.add("phd")
    if _MASTER.search(clause) or _MASTER_CS.search(clause):
        d.add("master")
    if _BACH.search(clause) or _BACH_CS.search(clause):
        d.add("bachelor")
    if not d and _ANY_DEGREE.search(clause) and not re.search(r"\bdegree of\b", clause, re.I):
        d.add("bachelor")
    return d


# "preferred" often covers only part of a line: a bracket "(PHP is preferred)", the end ", Databricks would be a plus" or,
# in a posting that comes as one long line, what follows "Preferred Qualifications" and the item just before "is a plus"
_PREF_AHEAD = re.compile(r"\b(?:preferred|desired|desirable|optional|bonus|nice[- ]to[- ]have|good[- ]to[- ]have)\b\s*(?:\w+\s+(?:and|&|/)\s+)?"
                         r"(?:qualif|skills?\b|requirements?\b|experience\s*:|education|attributes?\b|criteria|points?\b|:)|\ba plus if\b", re.I)
_PREF_HEAD = re.compile(r"(?:Nice|Good)[- ][Tt]o[- ]Have\s+(?=[A-Z])|NICE[- ]TO[- ]HAVE|GOOD[- ]TO[- ]HAVE")
_REQ_AHEAD = re.compile(r"\b(?:required|minimum|basic|mandatory|must[- ]have|essential)\s+(?:qualif|skills?\b|requirements?\b|experience|education)|\bminimum (?:of )?\d", re.I)
_PREF_FILLER = re.compile(r"\b(?:strongly|highly|much|is|are|be|would|will|should|an?|the|it|but|also|considered|as|not|added|advantage|advantageous|preferred|"
                          r"preferably|ideally|plus|points?|nice|good|to|have|desirable|bonus|great|beneficial|required|mandatory|optional)\b|[\W_]+", re.I)
_PREF_CUT = re.compile(r"\s+[–—-]\s+|,?\s+(?=(?:including|with (?:at least|a minimum|overall|experience|prior|exposure|knowledge))\b)|,\s+(?=(?:preferably|ideally)\b)", re.I)
_WISH_VERB = re.compile(r"\b(?:is|are|would be|will be)\s+(?:an?\s+|strongly\s+|highly\s+|considered\s+|added\s+)*(?:preferred|plus|advantage|desirable|nice|good|bonus|beneficial)", re.I)
_KNOW_HOW = re.compile(r"\b(?:experience|knowledge|exposure|familiarity|familiar|certifi\w+|skills?)\b", re.I)
_ITEM_START = re.compile(r"(?<=[a-z0-9)\].,;:]) (?=[A-Z][a-z]+ [a-z0-9])")


def _own_words(part):
    return len(_PREF_FILLER.sub(" ", part).split())


def _required(clause):
    """What a line really asks for, without the part that is only preferred; "" when all of it is."""
    if not _PREF_CLAUSE.search(clause):
        return clause

    def bracket(m):  # "(PHP is preferred)" or "Qualtrics (preferred) or another tool" is about one item, "3+ years (preferred)" isn't
        about_all = not _own_words(m[0]) and not re.match(r"\s*(?:or|and)\b", clause[m.end():], re.I)
        return m[0] if about_all or not _PREF_CLAUSE.search(m[0]) else " "

    c = re.sub(r"\([^()]*\)", bracket, clause)
    keep, at = [], 0
    for m in _PREF_CLAUSE.finditer(c):
        if m.start() < at:
            continue
        if _PREF_AHEAD.match(c, m.start()) or _PREF_HEAD.match(c, m.start()):  # a heading: all that follows, up to the next one
            keep.append(c[at:m.start()])
            after = _REQ_AHEAD.search(c, m.end())
            at = after.start() if after else len(c)
        elif len(c) > 300:  # one long line: only the item that ends here
            start = max(at, m.start() - 160)
            items = [i.end() for i in _ITEM_START.finditer(c, start, m.start())]
            keep.append(c[at:items[-1] if items else start])
            at = m.end()
    c = " … ".join(x.strip() for x in keep + [c[at:]] if x.strip(" .:-–"))
    if not _PREF_CLAUSE.search(c):
        return c
    parts = [x for x in _PREF_CUT.split(c) if x.strip()]
    if len(parts) == 1 and "," in c:
        head, tail = c.rsplit(",", 1)
        alone = not re.match(r"\s*(?:or|and|is|are|as|etc)\b", tail, re.I) and not re.search(r"\band\b", tail, re.I)
        if alone and (_degrees(tail) or _WISH_VERB.search(tail) or (_KNOW_HOW.search(tail) and _KNOW_HOW.search(head))):
            parts = [head, tail]
    wishes = [x for x in parts if _PREF_CLAUSE.search(x)]
    asked = " … ".join(x for x in parts if not _PREF_CLAUSE.search(x))
    if not all(_own_words(x) for x in wishes):  # "3+ years of experience - preferred"
        return ""
    if {"master", "phd"} & _degrees(asked) and not any(_degrees(x) or _KNOW_HOW.search(x) for x in wishes):
        return ""  # "Master's in Statistics, Machine Learning is preferred": the end is still about the degree
    return asked


_ASKS_YEARS = re.compile(r"^[\W_]*(?:(?:a |an )?(?:min(?:imum)?|at least|over|around|about|overall|total)\b[\s:of.]*)?\d{1,2}\s*(?:\+|-|–|—|to\b|years?|yrs?)", re.I)
_MUST = re.compile(r"^[\W_]*(?:you |candidates? )?must (?:have|be|hold|possess)\b", re.I)


def _sections(text):
    """(required, preferred) sentences of a posting. Company blurbs and benefits are dropped. Section headings must
    be short lines made of heading words, so a bullet such as "Experience with Spark" never switches section."""
    req, pref, mode = [], [], "req"
    for line in (text or "").split("\n"):
        s = line.strip()
        if not s:
            continue
        kind = _heading(s)
        if kind:
            mode = kind
            continue
        for sent in _sentences(s):
            asks = _ASKS_YEARS.match(sent) and re.search(r"experience|years?['’]?\s+(?:of|in|as|with)\b|yrs?\b", sent, re.I) and not _COMPANY_CTX.search(sent)
            # "Experience: 3-5 years" counts wherever it sits, so do "4+ years of Python experience" after an "About us"
            # whose next heading wasn't recognised, and "Must have a Master's degree" under "Preferred qualifications"
            degree_first = mode == "other" and re.match(r"[\W_]*(?:an? |minimum )?(?:bachelor|master|b\.?\s?tech\b|b\.?e\.?\b|ph\.?\s?d\b)", sent, re.I)
            if mode == "req" or _KV_REQ.match(sent) or (mode == "other" and asks) or degree_first or (mode == "pref" and _MUST.match(sent)):
                req.append(sent)
            elif mode == "pref":
                pref.append(sent)
    return req, pref


def _clip(s, n=150):
    s = re.sub(r"\s+", " ", s).strip(" -•*·")
    return s if len(s) <= n else s[:n - 1].rstrip() + "…"


_PATENT_BLURB = re.compile(r"\b(?:we|our|us|hundreds|thousands|\d{2,}\+?)\b[^.]{0,70}\b(?:patents?|publications?)\b", re.I)  # about the company, not you
_GRADS = r"(?:recent|fresh|new)\s+(?:college\s+|university\s+)?grad(?:uate)?s?\b"
_OR_FRESHER = re.compile(rf"\bfreshers?\b|\bfinal[- ]year (?:\w+ )?students?\b[^.;]{{0,30}}\bor\b|\bor\b[^.;]{{0,40}}\b{_GRADS}|\b{_GRADS}[^.;]{{0,30}}\bor\b", re.I)
# "not for freshers", "except tech freshers", "freshers need not apply" (but not "freshers with no PF account")
_NOT_FRESHER = re.compile(r"\b(?:not (?:for|open to|suitable for|considering|hiring|accepting)|no|non|except|excluding)[\s-]+(?:(?!experience)\w+[\s-]+)?freshers?\b|"
                          r"\bfreshers?\b,?\s+(?:\w+\s+){0,2}(?:not|cannot|don['’]t)\s+(?:be\s+|to\s+)?(?:apply|eligible|considered|allowed|accepted|qualif\w+|suitable)\b|"
                          r"\bfreshers?\b,?\s+(?:please\s+|kindly\s+)?excuse\b", re.I)
_LEARNER_T = re.compile(r"\b(?:interns?|internship|trainee|apprentice\w*|freshers?)\b(?!\s+(?:program\w*\s+)?(?:manager|lead|coordinator|head)\b)", re.I)


def assess(title, desc, profile=None, campus=False, manager=False):
    """Can someone with this profile apply? Returns fit (Apply / Stretch / Maybe / Not eligible), why, exp_text,
    degree, batch and the evidence line, read from the posting's required qualifications."""
    p = dict(DEFAULT_PROFILE, **(profile or {}))
    have = float(p.get("experience_years", 0))
    grad = int(p.get("graduation_year", 2027))
    own_level = p.get("degree_level", "bachelor")
    t = re.sub(r"\b(sde|swe|mts)\s*[-–]\s*", r"\1 ", (title or "").replace("_", " "), flags=re.I)  # "SDE-2" reads like "SDE 2"
    desc = desc or ""
    out = dict(exp_text="not stated", degree="not stated", batch="", evidence="")

    # ---- batch / graduation year (anywhere in the posting)
    years = set()
    later = False
    for m in _BATCH_KW.finditer(desc):
        win = desc[max(0, m.start() - 40):m.end() + 40]
        ys = {int(y) for y in re.findall(r"(?<![\w©-])(20(?:2[2-9]|30))(?![\w-])", win)}
        if ys and _PREF_CLAUSE.search(win):  # "2026 batch preferred" is not a rule
            continue
        if ys:
            years |= ys
            later = later or bool(_LATER.search(win))
            out["evidence"] = out["evidence"] or _clip(win)
    batch_ok = None
    if years:
        out["batch"] = ", ".join(str(y) for y in sorted(years))
        batch_ok = grad in years or (later and min(years) <= grad)

    # ---- required qualifications: degree and years
    bach_years, gen_years, adv_clauses, bach_any, soft_adv = [], [], [], False, False
    ev_years, ev_degree, adv_years, after_adv = "", "", [], ""
    ys = _title_years(t)
    if ys:
        gen_years.append((max(y[0] for y in ys), ys, title))
    req_lines, pref_lines = _sections(desc)
    pref_adv = any({"master", "phd"} & _degrees(x) for x in pref_lines)
    pref_research = any(re.search(r"\bpublications?\b|peer[- ]reviewed|\bpatents?\b", x, re.I) for x in pref_lines)
    research = next((x for x in req_lines if re.search(r"\bpublications?\b|\bpatents?\b|peer[- ]reviewed", x, re.I)
                     and not _PREF_CLAUSE.search(x) and not _PATENT_BLURB.search(x)), "")
    needs_both = next((x for x in req_lines if (_AND_BACH.search(x) and {"master", "phd"} & _degrees(x[:_AND_BACH.search(x).start()]))
                       or (_MBA_STUDENT.search(x) and "bachelor" not in _degrees(x) and not _PREF_CLAUSE.search(x))), "")
    limit = None  # the line that asks for graduates of top colleges
    if (_TOP_ANY.search(desc) or _TOP_ANY.search(t)) and not _OWN_TOP.search(p.get("college") or ""):
        limit = next((m for m in (_TOP_ONLY.search(x) for x in [t] + req_lines if not _NO_LIMIT.search(x)) if m), None)
    wishes = list(pref_lines)  # what would be nice to have
    for line in req_lines:
        bare_bachelor = False  # a Bachelor's earlier in this line, with no years of its own
        for clause in _clauses(line):
            clause = clause.strip(" ,.")
            if not clause:
                continue
            asked = _required(clause)
            if asked != clause:
                pref_adv = pref_adv or bool({"master", "phd"} & (_degrees(clause) - _degrees(asked)))
                wishes.append(clause)
                clause = asked
                if not clause:
                    continue
            deg = _degrees(clause)
            ys = _years_in(clause)
            after_adv = after_adv or (clause if _POST_ADV.search(clause) and re.search(r"experience|years?\b", clause, re.I) else "")
            if not ys and re.search(r"\b(?:extensive|significant|several|many|multiple|substantial)\s+years\b", clause, re.I) \
                    and _EXP_WORDS.search(clause):
                ys = [(3.0, None, "several yrs")]
            open_to = ys and _OR_FRESHER.search(clause)
            if open_to and not re.search(r"\bC?GPA\b", clause[max(0, open_to.start() - 40):open_to.end()]) and not _NOT_FRESHER.search(clause):  # "freshers or 2+ years", "2 years, or a recent graduate"
                ys = [(0.0, None, "fresher")]
            if "bachelor" in deg:
                bach_any = True
                bare_bachelor = not ys
                if ys:
                    bach_years.append((min(y[0] for y in ys), ys, clause))
            elif deg and ys and _ASKS_YEARS.match(clause):  # "5+ years of ML experience, or relevant work in a PhD"
                gen_years.append((max(y[0] for y in ys), ys, clause))
            elif deg:
                if ys and bare_bachelor:
                    bach_years.append((min(y[0] for y in ys), ys, clause))
                elif ys:
                    adv_years.append((max(y[0] for y in ys), ys, clause))
                adv_clauses.append(clause)
                soft_adv = soft_adv or bool(_SOFT_ADV.search(clause))
                ev_degree = ev_degree or clause
            elif ys:
                gen_years.append((max(y[0] for y in ys), ys, clause))
    if bach_any:
        out["degree"] = "Bachelor's" + (" or higher" if adv_clauses else "")
    elif adv_clauses:
        out["degree"] = "PhD" if all(_PHD.search(c) and not (_MASTER.search(c) or _MASTER_CS.search(c)) for c in adv_clauses) \
            else "Master's or PhD"
        if soft_adv:
            out["degree"] += " (or equivalent experience)"
    if adv_years and not bach_any:  # only a Master's or PhD is named, and it asks for years on top
        gen_years += adv_years
    min_years, ev = None, ""
    if bach_years:
        lo, ys, ev = min(bach_years, key=lambda x: x[0])
        min_years, out["exp_text"] = lo, min(ys, key=lambda y: y[0])[2]
    if gen_years:
        lo, ys, clause = max(gen_years, key=lambda x: x[0])
        if min_years is None or lo > min_years:
            min_years, out["exp_text"], ev = lo, max(ys, key=lambda y: y[0])[2], clause
    ev_years = ev

    intake = _INTAKE_T.search(t)
    intake = intake and int(intake[1]) >= grad and intake[1]
    early_t = bool(_EARLY_T.search(t) or campus or intake or _ASSOC_T.search(t) or _LEVEL1_T.search(t))
    intern = bool(re.search(r"\bintern(?:ship)?s?\b", t, re.I))
    refused = _NOT_FRESHER.search(desc)
    invited = None if refused else _early_wording(desc, _INVITES)
    if min_years is not None and min_years > have and (invited or (not refused and re.search(r"\bfreshers?\b", t, re.I))):
        min_years, out["exp_text"] = 0.0, "fresher"  # "1-3 years ... Freshers with a security internship are encouraged to apply"
        ev_years = desc[invited.start():invited.end() + 60].strip() if invited else title
    early_m = None if refused else _early_wording(desc)
    early_d = bool(early_m)
    if min_years is None and early_d:
        out["exp_text"] = "fresher / new grad"
    senior = None if _LEARNER_T.search(t) else _SENIOR_T.search(t)  # "Product Manager Intern", "Lead Generation Intern"
    adv_t = None  # "PhD Research Intern", "Masters Intern" (but not "BS/MS/PhD Intern")
    if not re.search(r"\b(?:bachelor(?:'|’)?s?|undergrad\w*|b\.?\s?tech|b\.?\s?e|b\.?\s?sc?|bs)\b", t, re.I):
        if _PHD.search(t) and own_level != "phd":
            adv_t = "PhD"
        elif re.search(r"\bmaster(?:'|’)?s\b|\bm\.?\s?tech\b", t, re.I) and own_level == "bachelor":
            adv_t = "Master's"

    # ---- verdict
    adv_only = bool(adv_clauses) and not bach_any and own_level == "bachelor"
    if senior or manager:
        fit, why = "Not eligible", f"senior role (title says “{senior.group(0).strip() if senior else 'manager'}”)"
    elif adv_t:
        fit, why = "Not eligible", f"the title says it's for {adv_t} students or graduates"
    elif adv_only and not soft_adv:
        fit, why = "Not eligible", f"needs a {out['degree']}"
        out["evidence"] = _clip(ev_degree)
    elif needs_both and own_level == "bachelor":
        mba = re.search(r"\b(?:MBA|PGDM)\b", needs_both)
        fit, why = "Not eligible", "needs an MBA" if mba else "needs a Master's as well as a Bachelor's"
        out["evidence"] = _clip(needs_both[max(0, mba.start() - 60):] if mba else needs_both)
    elif after_adv and own_level == "bachelor":
        fit, why = "Not eligible", "asks for experience after a Master's or PhD"
        out["evidence"] = _clip(after_adv)
    elif batch_ok is False:
        fit, why = "Not eligible", f"only for {out['batch']} graduates (you graduate {grad})"
    elif refused and have < 1 and not batch_ok:
        fit, why = "Not eligible", "says freshers can't apply"
        out["evidence"] = _clip(desc[max(0, refused.start() - 60):refused.end() + 60])
    elif min_years is not None and min_years > have + 1:
        fit, why = "Not eligible", f"asks {out['exp_text']} of experience"
        out["evidence"] = _clip(ev_years)
    elif adv_only:
        fit, why = "Stretch", f"asks a {out['degree']}"
        out["evidence"] = _clip(ev_degree)
    elif min_years is not None and min_years > have and not (intern and min_years <= 0.5):  # "3-6 months" is how long the internship lasts
        fit, why = "Stretch", f"asks {out['exp_text']}; you have about {have:g} yr plus internships"
        out["evidence"] = _clip(ev_years)
    elif research and not (early_t or early_d or batch_ok):
        fit, why = "Stretch", "asks for published research (papers or patents)"
        out["evidence"] = _clip(research)
    elif batch_ok:
        fit, why = "Apply", f"open to {grad} graduates"
    elif min_years is not None:
        fit, why = "Apply", {"0+ yrs": "asks for no experience", "fresher": "takes freshers"}.get(out["exp_text"], f"asks {out['exp_text']}")
        out["evidence"] = _clip(ev_years)
    elif intern:
        fit, why = "Apply", "internship: check it takes final-year students"
    elif early_d and re.search(r"currently (?:pursuing|enrolled)|final[- ]year", desc, re.I):
        fit, why = "Apply", "for current students: you're in your final year"
    elif early_d or _EARLY_T.search(t) or campus:
        fit, why = "Apply", "entry-level / new-grad role"
        if early_d and not _EARLY_T.search(t):
            out["evidence"] = _clip(desc[max(0, early_m.start() - 60):early_m.end() + 70])
    elif intake:
        fit, why = "Apply", f"{intake} programme: usually for new graduates"
    elif early_t:
        fit, why = "Apply", "associate / level-I title and no years asked"
    elif _LEVEL2_T.search(t):
        fit, why = "Stretch", "level II role: these usually want 2+ yrs"
    elif not desc.strip():
        fit, why = "Maybe", "couldn't read the requirements here: open the posting"
    else:
        fit, why = "Maybe", "no years or degree asked: read the posting"
    if fit in ("Apply", "Stretch") and _LEVEL2_T.search(t) and min_years is None:
        fit, why = "Stretch", "level II role: these usually want 2+ yrs"
    if min_years is None and fit in ("Apply", "Maybe") and not (batch_ok or intern or early_d or campus or intake or fit == "Maybe" and not desc.strip()):
        liked = [(y, x) for x in wishes for y in _years_in(x) if y[0] >= 2 and re.search(r"experience|\bexp\b", x, re.I)]
        if liked and fit == "Apply":  # only the title looks entry-level, and the wish list says otherwise
            y, x = min(liked, key=lambda z: z[0][0])
            fit, why, out["evidence"] = "Stretch", f"would like {y[2]} of experience, though it isn't required", _clip(x)
        elif liked:
            why = f"no years required, but it would like {min(liked, key=lambda z: z[0][0])[0][2]}: read the posting"
    if (pref_adv or pref_research) and fit in ("Apply", "Maybe") and re.search(r"scientist|research", t, re.I):
        fit, why = "Stretch", ("Master's/PhD" if pref_adv else "published research") + " preferred for this scientist role (not required)"
    elif pref_adv and fit in ("Apply", "Maybe"):
        why += "; Master's/PhD preferred, not required"
    if limit and fit in ("Apply", "Maybe"):
        fit, why = "Stretch", "asks for graduates of top colleges, such as IIT or NIT"
        out["evidence"] = _clip(limit.string[max(0, limit.start() - 60):limit.end() + 60])
    elif limit and fit == "Stretch":
        why += "; also asks for graduates of top colleges, such as IIT or NIT"
    if fit == "Apply" and not desc.strip() and not campus and str(grad) not in t:
        # The posting couldn't be read (a Workday rate limit, say), so the title is all there is, and a title can't
        # show the years or the batch asked: "Associate Engineer" postings often want 2-3 years.
        fit, why = "Maybe", ("couldn't read the posting: it's an internship, but check which batch it takes" if intern
                             else "couldn't read the posting: the title looks entry-level, but check the years asked")
    out.update(fit=fit, why=why)
    return out


_DECIDES = (YEARS_RX, MONTHS_RX, _BATCH_KW, _EARLY_D, _NOT_FRESHER, _PHD, _MASTER, _MASTER_CS, _BACH, _BACH_CS, _ANY_DEGREE, _TOP_ANY,
            re.compile(r"\bfinal[- ]year|\byears\b|\bpublications?\b|\bpatents?\b|\bpeer[- ]reviewed", re.I))
_CONTACT = re.compile(r"\S+@\S+|(?:\+\d{1,3}[\s-]?)?(?<!\d)\d{5}[\s-]?\d{5}(?!\d)|(?:https?://|www\.)\S+", re.I)


def brief(text):
    """The part of a posting that decides who can apply: its headings and the sentences on years, degrees, batches and
    freshers. assess() reads the same from it as from the whole posting. Contact details are left out."""
    keep, after_heading = [], False
    for line in (text or "").split("\n"):
        s = line.strip()
        if s and _heading(s):
            keep[-1:] = [s] if after_heading else keep[-1:] + [s]  # of two headings in a row, only the last one counts
            after_heading = True
            continue
        for sent in _sentences(s):
            if any(rx.search(sent) for rx in _DECIDES):
                keep.append(sent)
                after_heading = False
    return _CONTACT.sub("", "\n".join(keep)) or "(Read in full.)"  # it was read, and asks for none of these


READ_FIELDS = ("fit", "why", "exp_text", "degree", "batch", "evidence")
_READ_NOTE = re.compile(r" \(posting as read on [^)]*\)$")


def read_fields(d):
    """The verdict fields a job got from reading its posting, or None. Kept so that a run that can't read the posting
    (Workday often rate-limits) reuses the last read instead of guessing from the title."""
    if d.get("last_read"):
        return d["last_read"]
    proof = (d.get("exp_text", "not stated") != "not stated" or d.get("degree", "not stated") != "not stated"
             or d.get("batch") or d.get("evidence") or str(d.get("why", "")).startswith("no years or degree asked"))
    if d.get("why") and proof:  # saved by an older version, which kept no last_read
        return dict({k: d.get(k) or "" for k in READ_FIELDS}, why=_READ_NOTE.sub("", d["why"]),
                    on=d.get("date_checked") or d.get("first_seen") or "")
    return None


FITS = ("Apply", "Stretch", "Maybe", "Not eligible")  # best first


def role_key(j):
    """One role = same company, title and city, whichever posting id it was listed under."""
    title = re.sub(r"\s+", " ", re.sub(r"\s*-?\s*r\d{5,}$", "", (j.get("title") or "").lower().strip()))
    return "|".join([(j.get("company") or "").lower(), title, ",".join(j.get("cities") or [j.get("where") or ""])])


def _day(iso):
    try:
        d = dt.date.fromisoformat(iso[:10])
    except (TypeError, ValueError):
        return iso
    return f"{d.day} {d.strftime('%b')}"


# ----------------------------------------------------------------- verification
def check_link(url):
    """Returns (status, http_code, note)."""
    try:
        r = get(url, allow_redirects=True)
    except requests.exceptions.ProxyError:
        return "NOT CHECKED", "", "couldn't check from this network: open the link to confirm"
    except requests.RequestException as e:
        return "UNREACHABLE", "", type(e).__name__
    final = r.url
    body = r.text[:200000].lower() if "text" in r.headers.get("content-type", "") else ""
    if r.status_code in (404, 410):
        return "BROKEN / CLOSED", r.status_code, "page not found"
    if r.status_code == 429:
        return "LIVE (in feed)", r.status_code, "site rate-limited the check; posting is in the company's live feed"
    if r.status_code in (401, 403, 406):  # the site refuses automated checks, which says nothing about the job itself
        return "NOT CHECKED", r.status_code, "the site turns away automated checks: open the link"
    if r.status_code >= 400:
        return "BROKEN", r.status_code, f"HTTP {r.status_code}"
    if "greenhouse" in final and "error=true" in final:
        return "CLOSED", r.status_code, "Greenhouse redirected: job closed"
    for pat in CLOSED_MARKERS:
        if re.search(pat, body):
            return "CLOSED", r.status_code, "page says the job is closed"
    note = "redirected to " + urlparse(final).netloc if urlparse(final).netloc != urlparse(url).netloc else ""
    return "LIVE", r.status_code, note


def workday_api(url):
    """The address of Workday's job API for a posting's page, or "" for any other page."""
    m = re.match(r"https://([\w-]+)(\.(?:[\w-]+\.)?myworkdayjobs\.com)/(?:[a-z]{2}(?:-[A-Z]{2})?/)?([^/?#]+)(/job/[^?#]+?)(?:/apply)?/?(?:[?#].*)?$", url or "")
    return f"https://{m[1]}{m[2]}/wday/cxs/{m[1]}/{m[3]}{m[4]}" if m else ""


def workday_detail(job, turns=None):
    """Fetch Workday's job API once; used for the description, the real location, the closing date and the live check."""
    try:
        r = (turns or WorkdayTurns()).ask(urlparse(job["wd_detail"]).netloc, lambda: get(
            job["wd_detail"], retry=(500, 502, 503, 504), headers={"Accept": "application/json"}))
    except requests.exceptions.ProxyError:
        job["_wd_resp"] = ("blocked", {})
        return
    except requests.RequestException:
        job["_wd_resp"] = ("error", {})
        return
    info, status = {}, 429 if r is None else r.status_code
    if status == 200:
        try:
            info = r.json().get("jobPostingInfo") or {}
        except ValueError:
            info = {}
    elif status == 403 and '"S22"' in (r.text or "")[:300]:  # Workday's own "permission denied": the posting was taken down (a blocked check looks different)
        status = 404
    job["_wd_resp"] = (status, info)
    if info:
        job["description"] = strip_html(info.get("jobDescription", ""))
        job["closes"] = (info.get("endDate") or "")[:10]
        if info.get("startDate"):
            job["posted"] = parse_date(info["startDate"]) or job.get("posted")
        locs = [info.get("location") or ""] + [l for l in (info.get("additionalLocations") or []) if isinstance(l, str)]
        locs = [l for l in locs if l]
        if locs:
            job["location"] = "; ".join(locs)


def check_workday(job):
    """Workday job pages are JavaScript shells that load for closed jobs too, so ask Workday's job API."""
    status, info = job.get("_wd_resp") or (None, None)
    if status is None:
        workday_detail(job)
        status, info = job["_wd_resp"]
    if status == "listed":
        return "LIVE", "", "on the company's own job list today"
    if status == "open list":
        return "LIVE (in feed)", "", "on today's list of open jobs"
    if status == "blocked":
        return "NOT CHECKED", "", "couldn't check from this network: open the link to confirm"
    if status == "error":
        return "UNREACHABLE", "", "network error"
    if status == 200 and info:
        if info.get("canApply") is False:
            return "CLOSED", status, "the company has closed applications"
        return "LIVE", status, "confirmed with the company's own job system"
    if status in (404, 410) or status == 200:
        return "CLOSED", status, "the company has taken this job down"
    if status == 429:
        return "LIVE (in feed)", status, "the site limits automated checks; the job is in the company's live feed"
    return "BROKEN", status, f"HTTP {status}"


FEED_SOURCES = ("Greenhouse", "Lever", "Ashby", "SmartRecruiters", "Workable", "Workday", "Amazon Jobs",
                "Keka", "Freshteam", "Zoho Recruit", "Darwinbox")
NEGATION = re.compile(r"\b(no|not|never|don't|doesn't|won't|will not|do not|does not|without|any)\b[^.]{0,60}$")


def scam_flags(text):
    """Scam phrases, ignoring anti-fraud notices such as 'we never charge a registration fee'."""
    flags = []
    for p in SCAM_PATTERNS:
        for m in re.finditer(p, text):
            before = text[max(0, m.start() - 90):m.start()]
            if NEGATION.search(before) or re.search(r"fraud|scam|beware|caution", text[max(0, m.start() - 250):m.end() + 150]):
                continue
            flags.append(p)
            break
    return flags


def legit(job, company_cfg):
    reasons, score = [], 0
    host = urlparse(job.get("apply_url") or "").netloc.lower()
    from_feed = job.get("source", "").split(" (")[0] in FEED_SOURCES or bool(job.get("via"))
    if from_feed or any(host.endswith(h) for h in OFFICIAL_ATS_HOSTS):
        score += 2
        reasons.append("on the company's own job system" if job.get("via") else "from the company's official job feed" if from_feed else "official company job system")
    posted = job.get("posted")
    if posted:
        age = (today() - posted).days
        reasons.append(f"posted {age}d ago" + (" (long-open or evergreen role)" if age > 60 else ""))
    text = (job["title"] + " " + (job.get("description") or "")).lower()
    flags = scam_flags(text)
    if flags:
        score -= 3
        reasons.append("red flags: " + ", ".join(f.replace("\\", "") for f in flags[:3]))
    verdict = "Verified" if score >= 2 and not flags else ("Check manually" if score >= 0 else "Suspicious")
    return verdict, "; ".join(reasons)


# ----------------------------------------------------------------- fresher roles from the open jobs list
# Stapply (github.com/kalil0321/ats-scrapers) publishes every opening it reads from companies' own job systems as one
# free, public-domain dataset, refreshed daily. It covers systems this app can't read itself (Oracle, SuccessFactors,
# Phenom, Eightfold...) and Workday, which limits cloud servers. Reading it takes about 2 GB, so only the website's daily
# run does that (--read-dataset). It shares the fresher-level part as one small file, which every other run reads.
OPEN_JOBS_URL = "https://storage.stapply.ai/jobs/v1/manifest.json"
OPEN_JOBS_FILE = "fresher_jobs.json"
OPEN_JOBS_KINDS = {
    "workday": "Workday", "successfactors": "SuccessFactors", "oracle": "Oracle", "phenom": "Phenom", "eightfold": "Eightfold",
    "avature": "Avature", "taleo_enterprise": "Taleo", "cornerstone": "Cornerstone", "icims": "iCIMS", "jobvite": "Jobvite",
    "ukg": "UKG", "dayforce": "Dayforce", "keka": "Keka", "darwinbox": "Darwinbox", "zoho_recruit": "Zoho Recruit",
    "smartrecruiters": "SmartRecruiters", "greenhouse": "Greenhouse", "lever": "Lever", "ashby": "Ashby", "workable": "Workable",
    "recruitee": "Recruitee", "bamboohr": "BambooHR", "teamtailor": "Teamtailor", "rippling": "Rippling",
    "google": "Google careers", "apple": "Apple careers", "meta": "Meta careers", "uber": "Uber careers"}
_ENTRY_TEXT = (r"(?i)(fresher|entry[- ]level|new grad|recent graduate|fresh graduate|final[- ]year|BATCH_YEARS (batch|graduat|pass)|(batch|graduat[a-z]*|class)( of| in)? BATCH_YEARS|"
               r"\b0 ?(\+|-|–|to) ?[0-3]? ?\+? ?(years|yrs)|up ?to (1|2|one|two) (year|yr)|less than (1|one|2|two) year|\b(6|six) months|\b(1|one) ?(\+|-|–|to)? ?[0-3]? ?\+? ?(year|yr)|no (prior |previous )?experience)")
_SENIOR_SQL = r"(?i)\b(senior|sr|lead|leader|staff|principal|manager|mgr|director|head|avp|svp|vp|vice president|architect|chief|iii|iv|professor)\b"
_AGENCY = re.compile(r"training|academy|academia|institute|bootcamp|consultanc|staffing|recruit|placement|manpower|talent|hiring|\bhr\b|human resource|\bjobs?\b|careers? (?:services|consult)|search partners", re.I)
_COMPANY_TAIL = re.compile(r"\s*\((?:[^)]*(?:careers|private|external|emea|apac|lateral)[^)]*)\)|\s*\b(?:candidate portal|careers?(?: site| page)?|(?:pvt|private)\.? (?:ltd|limited)\.?|ltd\.?|limited|llp|inc\.?|gmbh|plc)(?=\W*$)", re.I)
_SAME_COMPANY = {"tata consultancy services": "TCS", "hcl technologies": "HCLTech", "hcl tech": "HCLTech", "international business machines": "IBM"}


def _plain(s):
    return re.sub(r"[^a-z0-9]", "", (s or "").lower())


def tidy_company(name, known):
    """"Birlasoft Limited" -> "Birlasoft", spelled the way the park and company lists spell it."""
    n = html.unescape(name or "").strip()
    for _ in range(3):
        n = _COMPANY_TAIL.sub("", n).strip(" ,.-|")
    return _SAME_COMPANY.get(n.lower()) or known.get(_plain(n)) or n or (name or "").strip()


def _open_jobs_row(kind, status, total=0, matched=0, note=""):
    return dict(company="Open jobs list (Stapply)", source=OPEN_JOBS_KINDS.get(kind, kind), feed=kind, status=status, jobs_total=total, matched=matched, note=note)


def fits_a_fresher(title, text):
    """True when someone who graduates around now, with up to a year of work, could apply."""
    year = today().year
    return any(assess(title, text, dict(degree_level="master", graduation_year=y, experience_years=1))["fit"] in ("Apply", "Stretch") for y in (year, year + 1, year - 1))


def our_workday_sites(cfg):
    """The Workday careers sites of the config's companies: {host: (company, {site in lower case: site})}."""
    out = {}
    for name, c in cfg["companies"].items():
        for spec in c.get("ats") or []:
            parts = spec.partition(":")[2].split("|")
            if spec.startswith("workday:") and len(parts) == 3:
                out.setdefault(parts[0], (name, {}))[1][parts[2].lower()] = parts[2]
    return out


def own_workday_url(url, sites):
    """A posting's address as the company's own list gives it, so a job keeps one address (and your Applied tick) whichever list it comes from."""
    m = re.match(r"(https://[^/]+)/(?:[a-z]{2}(?:-[A-Z]{2})?/)?([^/?#]+)(/job/[^?#]+?)(?:/apply)?/?(?:[?#].*)?$", url)
    return f"{m[1]}/en-US/{sites.get(m[2].lower(), m[2])}{m[3]}" if m else url


def read_dataset(cfg, log=print):
    """Fresher-level roles in every city and role of the config, from Stapply's files: (jobs, run log rows). Of the
    config's own Workday companies it brings every opening, marked `_standin` (and `_fits` when it suits a fresher):
    Workday often refuses cloud servers, and these then stand in for the company's own list."""
    try:
        import duckdb
    except ModuleNotFoundError:
        return [], [_open_jobs_row("open_jobs", "not read", note="needs the duckdb package: py -m pip install duckdb")]
    except (ImportError, OSError) as e:  # Windows can block a package it doesn't know yet
        return [], [_open_jobs_row("open_jobs", "not read", note=f"the duckdb package couldn't start: {str(e)[:120]}")]
    opts, cities_kw = cfg.get("open_jobs") or {}, cfg["cities"]
    try:
        manifest = get(OPEN_JOBS_URL).json()
        files, stale = manifest["by_ats"], manifest.get("stale_sources") or {}
        db = duckdb.connect()
    except Exception as e:  # the list is an extra: a problem with it must not stop the run
        return [], [_open_jobs_row("open_jobs", "error", note=f"{type(e).__name__}: {str(e)[:120]}")]
    excludes = [x.lower() for x in cfg["exclude_title_words"]]
    known = {_plain(n): n for n in company_parks(cfg)} | {_plain(n): n for n in cfg["companies"]}
    words = "|".join(re.escape(k) for kws in cfg["roles"].values() for k in kws)
    where = ["(country_iso IS NULL OR country_iso = 'IN')", "regexp_matches(location, ?)", "regexp_matches(title, ?)", "NOT regexp_matches(title, ?)",
             "(posted_at IS NULL OR try_cast(posted_at AS TIMESTAMP) >= ?)", "(regexp_matches(title, ?) OR regexp_matches(coalesce(description, ''), ?))"]
    oldest = today() - dt.timedelta(days=opts.get("max_age_days", 60))
    args = [r"(?i)\b(" + "|".join(re.escape(k) for kws in cities_kw.values() for k in kws) + r")\b", rf"(?i)(\b({words})\b|{EARLY_TITLE})", _SENIOR_SQL,
            oldest.isoformat(), "(?i)" + EARLY_TITLE, _ENTRY_TEXT.replace("BATCH_YEARS", f"({today().year}|{today().year + 1})")]
    jobs, rows, seen, asks = [], [], {}, functools.lru_cache(None)(brief)
    for kind in opts.get("kinds") or OPEN_JOBS_KINDS:
        meta = files.get(kind)
        if not meta:
            continue
        if kind in stale:  # its jobs may have closed since
            rows.append(_open_jobs_row(kind, "not read", note=f"Stapply's copy hasn't been refreshed since {_day(stale[kind])}"))
            continue
        cols = set(meta.get("columns") or [])
        ours, pick, values = our_workday_sites(cfg) if kind == "workday" else {}, " AND ".join(where), args
        oldest_ours = today() - dt.timedelta(days=cfg.get("max_posting_age_days", 120))
        if ours:
            pick = (f"{' AND '.join(where[:3])} AND (({' AND '.join(where[3:])}) OR (list_contains(?, split_part(url, '/', 3)) "
                    "AND (posted_at IS NULL OR try_cast(posted_at AS TIMESTAMP) >= ?)))")
            values = args + [list(ours), oldest_ours.isoformat()]
        want = ["title", "company", "location", "country_iso", "posted_at", "uuid", "url", "apply_url", "description", "experience", "application_deadline"]
        try:
            found = db.execute(f"SELECT {', '.join(f'CAST({c} AS VARCHAR)' if c in cols else 'NULL' for c in want)} FROM read_parquet('{meta['parquet']}') "
                               f"WHERE {pick}" + (" AND coalesce(is_stale, false) = false" if "is_stale" in cols else ""), values).fetchall()
        except Exception as e:  # one unreadable file must not stop the others
            rows.append(_open_jobs_row(kind, "error", note=f"{type(e).__name__}: {str(e)[:120]}"))
            continue
        n = 0
        for title, company, location, iso, posted, uid, url, apply_url, text, exp, closes in found:
            closes = (closes or "")[:10] if kind == "workday" else ""  # elsewhere it's the list's own guess of 30 days
            title, link = html.unescape(title or "").strip(), apply_url or url or ""
            owner, own_sites = ours.get(urlparse(link).netloc) or (None, {})
            if owner:
                url = link = own_workday_url(link, own_sites)
            if not link.startswith("https://") or not text or (_AGENCY.search(company or "") and not owner) or (
                    not iso and not re.search(r"india|\bIND?\b|bengaluru|bangalore|chennai|mumbai|pune|gurgaon|gurugram|noida|coimbatore|telangana|new delhi", location or "")):
                continue
            hit, label = where_label(location, cities_kw, cfg)
            role = (match_role(title, cfg["roles"], excludes) or fresher_role(title, excludes)) if label else None
            text = strip_html(text) if re.search(r"<\w+[^>]*>", text) else text
            vague = role == "?" or (not says_software(title) and (not owner or re.search(r"\bassociate engineer\b", title, re.I)))
            if not role or (vague and not about_software(text)):
                continue
            text = (f"Experience: {_years(exp)}\n" if exp else "") + text
            # one job on two career sites, or listed per city. Many companies open every posting with the same long
            # introduction, so what it asks for has to match too
            alike = seen.setdefault((_plain(title), _plain(text)[:600]), {})
            twin = next((x for x in alike if x == text or asks(x) == asks(text)), None)
            if twin:
                job = alike[twin]
                if job:
                    job["cities"] = job["cities"] + [c for c in hit if c not in job["cities"]]
                    job["where"] = ", ".join(job["cities"]) or job["where"]
                continue
            given = parse_date(posted)  # some systems (SuccessFactors) give no date: use the day the list first had the job
            day = given or (dt.datetime.fromtimestamp(int(uid.replace("-", "")[:12], 16) / 1000, dt.timezone.utc).date() if uid and uid[14:15] == "7" else None)
            if (day and day < (oldest_ours if owner else oldest)) or has_ended(dict(closes=closes)) or scam_flags((title + " " + text).lower()):
                continue
            alike[text] = None
            fits = not (day and day < oldest) and fits_a_fresher(title, text)
            if not fits and not owner:
                continue
            n += fits
            alike[text] = dict(title=title, company=owner or tidy_company(company, known), location=location, cities=hit, where=label, role_family=OTHER_TECH if role == "?" else role,
                             url=url or link, apply_url=link, posted=given, closes=closes, description=text[:12000], source=f"{OPEN_JOBS_KINDS.get(kind, kind)}, via Stapply", via=f"stapply:{kind}", _fits=fits, _standin=bool(owner))
            if day and not given:
                alike[text]["first_seen"] = day.isoformat()
            jobs.append(alike[text])
        rows.append(_open_jobs_row(kind, "ok", len(found), n))
        log(f"  {'Open jobs list':<28} {kind:<15} {len(found):>4} jobs, {n} match")
    return jobs, rows


def read_shared_list(url):
    """The same roles from the small file that the website's daily run shares: (jobs, run log rows, job systems it covers)."""
    row = lambda *a, **k: dict(_open_jobs_row("shared list", *a, **k), source="Shared list")  # noqa: E731
    try:
        shared = get(url).json()
        jobs = [dict(j, posted=parse_date(j.get("posted")), _fits=fits, _standin=not fits or bool(j.get("standin")))
                for part, fits in (("jobs", True), ("others", False)) for j in shared.get(part) or []]
        made = dt.date.fromisoformat(shared["date"])
    except Exception as e:
        return [], [row("error", note=f"{type(e).__name__}: {str(e)[:120]}")], []
    if (today() - made).days > 2:  # the website's run has stopped, so these may have closed
        return [], [row("not read", len(jobs), note=f"the website's list hasn't been refreshed since {_day(shared['date'])}")], []
    return jobs, [row("ok", len(jobs), note=f"made by the website's run on {_day(shared['date'])}")], shared.get("read") or []


def share_open_jobs(jobs, rows, path):
    """Write what read_shared_list() reads: each role with only the part of its posting that decides who can apply. The
    fresher-level ones are `jobs`; `others` are the rest at the config's Workday companies, except senior titles."""
    keep = ("title", "company", "location", "cities", "where", "role_family", "url", "apply_url", "first_seen", "closes", "source", "via")
    def tidy(j):
        return dict({k: j[k] for k in keep if k in j}, posted=j["posted"].isoformat() if j["posted"] else None, description=brief(j["description"]), **({"standin": True} if j.get("_standin") else {}))
    out = dict(about="Fresher-level openings in Indian cities from Stapply's public-domain job dataset (github.com/kalil0321/ats-scrapers), picked by Job Finder",
               date=today().isoformat(), read=[r["feed"] for r in rows if r["status"] == "ok"], jobs=[tidy(j) for j in jobs if j.get("_fits", True)],
               others=[tidy(j) for j in jobs if not j.get("_fits", True) and not _SENIOR_T.search(j["title"])])
    with open(path, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))


def read_open_jobs(cfg, cities, role_of, profile, data_dir, log=print, refused=()):
    """This run's fresher roles from the open jobs list: (jobs, run log rows, job systems read today). Each is judged by
    its own text for this profile, and only Apply and Stretch are kept. Of the companies in `refused`, whose own list
    couldn't be read today, every opening is kept: the best ones first, and only those are checked one by one."""
    opts = cfg["open_jobs"]
    if opts.get("read_dataset"):
        jobs, rows = read_dataset(cfg, log)
        covered = [r["feed"] for r in rows if r["status"] == "ok"]
        if covered:  # nothing could be read: the last list is better than an empty one
            share_open_jobs(jobs, rows, os.path.join(data_dir, OPEN_JOBS_FILE))
    elif opts.get("url"):
        jobs, rows, covered = read_shared_list(opts["url"])
    else:
        return [], [], []
    mine = []
    for j in jobs:
        j["cities"] = [c for c in j["cities"] if c in cities]
        if not role_of(j["title"]) or has_ended(j) or not (j["cities"] or j["where"] in ("Remote (India)", "India (city not stated)")):
            continue
        if workday_api(j["url"]):
            j["wd_detail"] = workday_api(j["url"])  # one gentle check with the company itself
        j["where"] = ", ".join(j["cities"]) or j["where"]
        verdict = assess(j["title"], j["description"], profile)
        good = verdict["fit"] in ("Apply", "Stretch") and not bank_associate(dict(verdict, company=j["company"], title=j["title"]))
        j["_standin"] = bool(j.get("_standin")) and j["company"] in refused
        if j["_standin"] or (good and j.get("_fits", True)):
            j["_no_check"], j["_order"] = not good, FITS.index(verdict["fit"])
            mine.append(j)
    mine.sort(key=lambda j: (j["_no_check"], j["_order"]))
    if not opts.get("read_dataset"):
        rows[0]["matched"] = len(mine)
        log(f"  {'Open jobs list':<28} {'shared list':<15} {len(jobs):>4} jobs, {len(mine)} match")
    return mine, rows, covered


def last_day(job):
    """The last day to apply, or "" when the company gives none. Workday takes a job down as its end date (`closes`)
    begins, not when that day is over: seven Indian jobs ending 23 Dec 2026 were gone at one minute past midnight."""
    return (dt.date.fromisoformat(job["closes"]) - dt.timedelta(days=1)).isoformat() if job.get("closes") else ""


def looks_early(title):
    """A title that may suit a fresher: intern, trainee, graduate, junior, associate, level I..."""
    return bool(_EARLY_T.search(title) or _INTAKE_T.search(title) or _ASSOC_T.search(title) or _LEVEL1_T.search(title))


def has_ended(job):
    """True once the last day to apply is over."""
    return bool(job.get("closes")) and last_day(job) < today().isoformat()


def without_twins(own, listed):
    """The roles from the open jobs list that aren't already there under the same or a similar company name ("Tieto" and
    "Tietoevry"): those from the company's own feed (`own`), or an earlier one in the same cities."""
    known, new = {}, []
    for j in own:
        known.setdefault(_plain(j["title"]), []).append(j)
    for j in listed:
        name, title = _plain(j["company"]), _plain(j["title"])
        alike = [x for x in known.get(title, []) for n in (_plain(x["company"]),) if n[:12] == name[:12] or (min(len(n), len(name)) >= 3 and (n.startswith(name) or name.startswith(n)))]
        if any((not x.get("via") and not j.get("_standin")) or set(x["cities"]) >= set(j["cities"]) for x in alike):  # a stand-in may be the same title elsewhere
            continue
        known.setdefault(title, []).append(j)
        new.append(j)
    return new


def has_closed(job, runlog):
    """True when the company's full job list was read today and this job, known from an earlier run, is no longer on it.
    The link alone can't tell: many company pages open normally for a job that is gone."""
    source = (job.get("source") or "").split(" (")[0]
    return any(r["status"] == "ok" and r["company"] == job.get("company") and FULL_FEEDS.get(r["source"]) == source for r in runlog)


# ----------------------------------------------------------------- the search
def company_parks(cfg):
    """company -> {city: [park, ...]} from tech_parks and other_offices."""
    out = {}
    for city, parks in cfg.get("tech_parks", {}).items():
        for p in parks:
            for c in p["companies"]:
                out.setdefault(c, {}).setdefault(city, []).append(p["park"])
    for city, comps in cfg.get("other_offices", {}).items():
        for c in comps:
            out.setdefault(c, {}).setdefault(city, [])
    return out


def linkedin_search(company, city):
    """LinkedIn job search for one company in one city, internship and entry level (a link only: LinkedIn forbids bots)."""
    name = re.sub(r"\s*\(.*?\)", "", company).strip() or company
    return (f"https://www.linkedin.com/jobs/search/?keywords={quote(name)}"
            f"&location={quote(city + ', India')}&f_E=1%2C2")


# Internshala category pages per role family; a role not listed here gets LinkedIn internship links only
INTERNSHALA_CATS = {
    "AI Engineer": [("artificial-intelligence-ai", "Artificial Intelligence (AI)"), ("machine-learning", "Machine Learning")],
    "Data Scientist": [("data-science", "Data Science")],
    "Data / Product Analyst": [("data-analytics", "Data Analytics")],
    "Data Engineer": [("big-data", "Big Data")],
    "Software Engineer": [("software-development", "Software Development"),
                          ("full-stack-development", "Full Stack Development"), ("web-development", "Web Development")],
}
INTERNSHALA_JOB_CATS = {"data-science", "machine-learning", "software-development"}  # categories that also list fresher jobs
LINKEDIN_INTERN_TOPIC = {"AI Engineer": "Artificial Intelligence", "Data Scientist": "Data Science",
                         "Data / Product Analyst": "Data Analyst"}  # other roles are searched under their own name


def referral_search(company, college=None):
    """LinkedIn people search for someone who could refer you: people from your college who mention that company
    (with no college set: people there among your 1st and 2nd connections). A link only."""
    name = re.sub(r"\s*\(.*?\)", "", company or "").strip() or company or ""
    if college:
        return "https://www.linkedin.com/search/results/people/?keywords=" + quote(f'"{college}" "{name}"')
    return ("https://www.linkedin.com/search/results/people/?keywords=" + quote(f'"{name}"')
            + "&network=" + quote('["F","S"]'))


# How job sites spell a city where that differs from its own name; a list = one search per place
CITY_SITE_NAMES = {
    "Bengaluru": {"internshala": ["bangalore"]},
    "Delhi NCR": {"internshala": ["delhi", "gurgaon", "noida"], "unstop": ["delhi", "gurgaon", "noida"],
                  "naukri": ["delhi-ncr"], "wellfound": ["gurgaon"], "place": ["Delhi", "Gurugram", "Noida"],
                  "amazon": ["Gurugram", "Gurgaon", "Noida", "Delhi"]},
}


def site_names(city, site):
    """The names a job site uses for one of our cities (most cities: just their own name)."""
    names = CITY_SITE_NAMES.get(city, {}).get(site)
    if names:
        return names
    return [city] if site in ("place", "amazon") else [city.lower().replace(" ", "-")]


def board_links(cities, batch=None, roles=None):
    """Ready-made job-board searches (links only: these sites forbid bots). Returns (role searches, fresher searches).
    Each fresher search has kind ("Internship" or "Job") and role ("" when it covers every role)."""
    boards, fresher = [], []
    roles = list(roles) if roles else list(INTERNSHALA_CATS)

    def tag(names, n):  # "(Gurgaon)" when a city is searched as several places
        return f" ({n.replace('-', ' ').title()})" if len(names) > 1 else ""

    for city in cities:
        ish, uns, places = site_names(city, "internshala"), site_names(city, "unstop"), site_names(city, "place")
        for role in roles:
            for cat, label in INTERNSHALA_CATS.get(role, []):
                for n in ish:
                    fresher.append(dict(city=city, kind="Internship", role=role, what=f"Internships: {label}{tag(ish, n)}",
                                        site="Internshala", url=f"https://internshala.com/internships/{cat}-internship-in-{n}/"))
                    if cat in INTERNSHALA_JOB_CATS:
                        fresher.append(dict(city=city, kind="Job", role=role, what=f"Fresher jobs: {label}{tag(ish, n)}",
                                            site="Internshala", url=f"https://internshala.com/jobs/{cat}-jobs-in-{n}/"))
            topic = LINKEDIN_INTERN_TOPIC.get(role, role)
            for pl in places:
                fresher.append(dict(city=city, kind="Internship", role=role, site="LinkedIn",
                                    what=f"Internships: {topic}, last 30 days{tag(places, pl)}",
                                    url=f"https://www.linkedin.com/jobs/search/?keywords={quote(topic)}"
                                        f"&location={quote(pl + ', India')}&f_E=1&f_TPR=r2592000"))
        for n in uns:
            fresher += [
                dict(city=city, kind="Internship", role="", what=f"All internships in the city{tag(uns, n)}", site="Unstop",
                     url=f"https://unstop.com/internship/internship-in-{n}"),
                dict(city=city, kind="Job", role="", what=f"All jobs in the city (filter by batch on the site){tag(uns, n)}",
                     site="Unstop", url=f"https://unstop.com/job/jobs-in-{n}"),
            ]
        for pl in places:
            fresher.append(dict(city=city, kind="Job", role="", site="LinkedIn",
                                what=f"Posts that mention the {batch} batch, last 30 days{tag(places, pl)}",
                                url=f"https://www.linkedin.com/jobs/search/?keywords={quote(f'{batch} batch')}"
                                    f"&location={quote(pl + ', India')}&f_TPR=r2592000"))
        for nk in site_names(city, "naukri"):
            fresher += [
                dict(city=city, kind="Job", role="Data / Product Analyst", what="Data Analyst, 0 yrs experience", site="Naukri",
                     url=f"https://www.naukri.com/data-analyst-jobs-in-{nk}?experience=0"),
                dict(city=city, kind="Job", role="Software Engineer", what="Software Engineer, 0 yrs experience", site="Naukri",
                     url=f"https://www.naukri.com/software-engineer-jobs-in-{nk}?experience=0"),
            ]
    fresher = [f for f in fresher if not f["role"] or f["role"] in roles]
    for city in cities:
        nk, pl, wf = site_names(city, "naukri")[0], site_names(city, "place")[0], site_names(city, "wellfound")[0]
        for q in ["AI Engineer", "Machine Learning Engineer", "Data Scientist", "Data Analyst", "Product Analyst",
                  "Data Engineer", "Software Engineer"]:
            slug, enc = q.lower().replace(" ", "-"), quote(q)
            boards += [
                dict(city=city, search=q, board="Naukri", url=f"https://www.naukri.com/{slug}-jobs-in-{nk}?experience=0"),
                dict(city=city, search=q, board="LinkedIn", url=f"https://www.linkedin.com/jobs/search/?keywords={enc}&location={quote(pl + ', India')}&f_TPR=r604800&f_E=1%2C2"),
                dict(city=city, search=q, board="Foundit", url=f"https://www.foundit.in/srp/results?query={enc}&locations={quote(pl)}&experienceRanges=0~2"),
                dict(city=city, search=q, board="Indeed", url=f"https://in.indeed.com/jobs?q={quote(q)}&l={quote(pl)}&fromage=7"),
                dict(city=city, search=q, board="Wellfound", url=f"https://wellfound.com/role/l/{slug}/{wf}"),
            ]
    return boards, fresher


# ----------------------------------------------------------------- fresher programme watch
_BATCH_CTX = re.compile(r"batch|passing|pass(?:ed|ing)?[ -]?out|graduat|year of passing|\byop\b|eligib|class of|"
                        r"\bstudents?\b|\bfreshers?\b", re.I)
_YEAR_SPAN = re.compile(r"\b(20[2-4]\d)(?:\s*(?:-|–|to)\s*(20[2-4]\d))?\b")
_OPEN_WORDS = re.compile(r"apply now|register now|registrations? (?:are |is )?(?:now )?open|applications? (?:are |is )?(?:now )?open|"
                         r"apply (?:before|by)\b|last date|apply for drive", re.I)
_SHUT_WORDS = re.compile(r"(?:registrations?|applications?)(?: status)?\s*:?\s*(?:are |is |has been |have been )?closed|"
                         r"opening soon|coming soon", re.I)


def batch_years(text):
    """Graduation years a page ties to a batch, passing out, eligibility and the like: {year: the line that says so}."""
    found = {}
    for line in text.splitlines():
        if not _BATCH_CTX.search(line):
            continue
        for m in _YEAR_SPAN.finditer(line):
            a = int(m.group(1))
            b = int(m.group(2) or a)
            if not a <= b <= a + 10:
                b = a
            if not _BATCH_CTX.search(line[max(0, m.start() - 90):m.end() + 90]):
                continue  # a year far from any batch wording: an event date, a copyright line
            for y in range(a, b + 1):
                found.setdefault(y, _clip(line[max(0, m.start() - 120):m.end() + 120], 220))
    return found


def check_programme(p, batch):
    """Reads one programme page. Returns (status, batch years it names, the line about your batch, a signature of
    its batch wording so a later run can tell when that changes)."""
    if p.get("check") is False:
        return "Open the link to check (the page needs a sign-in or a browser)", "", "", ""
    try:
        r = get(p["url"], allow_redirects=True)
    except requests.exceptions.ProxyError:
        return "Not checked: the network this ran on blocked the site. Open the link", "", "", ""
    except requests.RequestException as e:
        return f"Couldn't open the page ({type(e).__name__})", "", "", ""
    if r.status_code in (401, 403):
        return "The site turns away automated checks: open the link", "", "", ""
    if r.status_code >= 400:
        return f"Couldn't open the page (HTTP {r.status_code})", "", "", ""
    text = strip_html(re.sub(r"(?is)<(script|style|noscript|template)\b.*?</\1\s*>", " ", r.text[:800000]))
    years = batch_years(text)
    opened, shut = bool(_OPEN_WORDS.search(text)), bool(_SHUT_WORDS.search(text))
    sig = hashlib.sha1("\n".join(sorted(set(years.values())) + [str(opened), str(shut)]).encode()).hexdigest()[:12]
    named = ", ".join(str(y) for y in sorted(years))
    if batch in years:
        status = ("Names your batch, but says closed or opening soon" if shut else
                  "Names your batch and has an apply button: check now" if opened else "Names your batch: read the page")
        return status, named, years[batch], sig
    if years:
        return f"Other batches only ({named})", named, years[max(years)], sig
    if len(text) < 500:
        return "The page shows its text only in a browser: open the link", "", "", sig
    return "No batch year on the page yet", "", "", sig


def check_programmes(cfg, batch, data_dir=DATA_DIR, progress=None):
    """Fresher programme watch: reads each big company's graduate-programme page (config `fresher_programmes`) and
    notes when what it says about batches changes. `progress(done, total)` is called from this thread."""
    skip = (cfg.get("profile") or {}).get("skip_companies") or []
    progs = [p for p in cfg.get("fresher_programmes") or [] if not skip_match(p.get("company"), skip)]
    try:
        batch = int(str(batch)[:4])
    except (TypeError, ValueError):
        batch = None
    path = os.path.join(data_dir, "programme_watch.json")
    seen = _read_json(path, {})
    now, rows = today().isoformat(), []
    with ThreadPoolExecutor(max_workers=6) as ex:
        futs = {ex.submit(check_programme, p, batch): p for p in progs}
        for i, fut in enumerate(as_completed(futs), 1):
            p = futs[fut]
            status, named, line, sig = fut.result()
            old = seen.get(p["url"]) or {}
            changed = bool(sig and old.get("sig") and old["sig"] != sig)
            if sig and (changed or not old.get("sig")):
                seen[p["url"]] = dict(sig=sig, since=now)
            rows.append(dict(company=p["company"], programme=p["programme"], status=status, years=named, evidence=line,
                             changed=changed, since=(seen.get(p["url"]) or {}).get("since", ""), notes=p.get("notes", ""),
                             url=p["url"]))
            if progress:
                progress(i, len(progs))
    if progs:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(seen, f, indent=1)
    order = {p["url"]: i for i, p in enumerate(progs)}
    return sorted(rows, key=lambda r: (not r["changed"], not r["status"].startswith("Names your batch"), order[r["url"]]))


PROBE_RECHECK_DAYS = 14  # a probed name that had no job board is skipped for this long


def _read_json(path, default):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return default


def run_search(cfg, cities=None, roles=None, probe=True, data_dir=DATA_DIR, progress=None, log=print):
    """Runs the whole search. `progress(stage, done, total)` is only ever called from the calling thread."""
    os.makedirs(data_dir, exist_ok=True)
    started = dt.datetime.now()
    cities = [c for c in (cities or list(cfg["cities"])) if c in cfg["cities"]]
    cities_kw = {c: cfg["cities"][c] for c in cities}
    role_cfg = {r: kws for r, kws in cfg["roles"].items() if not roles or r in roles}
    excludes = [x.lower() for x in cfg["exclude_title_words"]]
    parks_of = company_parks(cfg)
    profile = cfg.get("profile") or {}
    skip = profile.get("skip_companies") or []
    prog = progress or (lambda *a: None)

    def role_of(title):
        role = match_role(title, role_cfg, excludes) or fresher_role(title, excludes)
        return role if role in role_cfg or (role in (OTHER_TECH, "?") and "Software Engineer" in role_cfg) else None

    # ---- fetch tasks
    tasks = []
    for name, c in cfg["companies"].items():
        for spec in c.get("ats", []):
            kind, _, arg = spec.partition(":")
            tasks.append((name, kind, arg))
    known = {t[2].lower() for t in tasks}
    known_specs = {(t[1], t[2].lower()) for t in tasks}
    probe_path = os.path.join(data_dir, "probe_cache.json")
    probe_cache = _read_json(probe_path, {})
    probes_skipped = 0
    cand_key = {}  # task -> probe-cache key, for job boards listed under board_candidates
    if probe:
        for slug in cfg.get("probe", []):
            if slug.lower() in known:
                continue
            known.add(slug.lower())
            pc = probe_cache.get(slug.lower())
            recent = pc and (today() - dt.date.fromisoformat(pc["checked"])).days <= PROBE_RECHECK_DAYS
            kinds = pc["found"] if recent else list(PROBE_KINDS)  # only re-try where it was found last time
            probes_skipped += not kinds
            for kind in kinds:
                tasks.append((slug, kind, slug))
        for kind, slugs in (cfg.get("board_candidates") or {}).items():
            if kind not in FETCHERS:
                continue
            for slug in slugs:
                if (kind, slug.lower()) in known_specs:
                    continue
                known_specs.add((kind, slug.lower()))
                key = f"{kind}:{slug.lower()}"
                pc = probe_cache.get(key)
                if pc and not pc["found"] and (today() - dt.date.fromisoformat(pc["checked"])).days <= PROBE_RECHECK_DAYS:
                    probes_skipped += 1
                    continue
                tasks.append((slug, kind, slug))
                cand_key[(slug, kind, slug)] = key
    timings, t_stage = {}, time.monotonic()
    turns = WorkdayTurns()

    def run(task):
        name, kind, arg = task
        try:
            if kind == "workday":
                jobs = fetch_workday(arg, cities_kw, turns)
            elif kind == "amazon":
                jobs = fetch_amazon([n for c in cities for n in site_names(c, "amazon")])
            else:
                jobs = FETCHERS[kind](arg)
            return task, jobs, None
        except Exception as e:  # one broken feed must not stop the run
            return task, None, f"{type(e).__name__}: {str(e)[:120]}"

    runlog, raw = [], []
    done = 0
    log(f"Fetching from {len(tasks)} company job feeds for {', '.join(cities)}...")
    prog("Reading company job feeds", 0, len(tasks))
    gentle = {"workday": 3, "workable": 2}  # these rate-limit bursts: their own small pools, run alongside the rest

    def results():
        pools = {}
        for t in tasks:
            pools.setdefault(t[1] if t[1] in gentle else "", []).append(t)
        nth = {}

        def place(t):  # Workday's server groups take turns, so one that is resting doesn't hold up the others
            g = WorkdayTurns.group(t[2])
            nth[g] = nth.get(g, 0) + 1
            return nth[g]
        pools["workday"] = sorted(pools.get("workday", []), key=place)
        exs = {k: ThreadPoolExecutor(max_workers=gentle.get(k, 16)) for k in pools}
        try:
            futs = [exs[k].submit(run, t) for k, ts in pools.items() for t in ts]
            for fut in as_completed(futs):
                yield fut.result()
        finally:
            for ex in exs.values():
                ex.shutdown(wait=False, cancel_futures=True)

    probe_seen = {}
    for (name, kind, arg), jobs, err in results():
        done += 1
        prog("Reading company job feeds", done, len(tasks))
        probed = name not in cfg["companies"]
        ckey = cand_key.get((name, kind, arg))
        if ckey:  # a candidate board is kept while it has jobs in one of the cities (or no stated place)
            ps = probe_seen.setdefault(ckey, {"errors": 0, "found": []})
            if err:
                ps["errors"] += 1
            elif jobs and any(j.get("_loc_pending") or where_label(j["location"], cfg["cities"], cfg)[1] for j in jobs):
                ps["found"].append(kind)
        elif probed:
            ps = probe_seen.setdefault(arg.lower(), {"errors": 0, "found": []})
            if err:
                ps["errors"] += 1
            elif jobs:
                ps["found"].append(kind)
        if probed and not jobs:
            continue
        if jobs is None:
            runlog.append(dict(company=name, source=kind, feed=arg, status="error" if err else "not found",
                               jobs_total=0, matched=0, note=err or "no board at this id"))
            continue
        display = name
        if probed:
            display = next((j["_company"] for j in jobs if j.get("_company")), None) or name.replace("-", " ").title()
        n_match = 0
        for j in jobs:
            role = role_of(j["title"])
            if not role:
                continue
            hit, label = where_label(j["location"], cities_kw, cfg)
            if label is None and j.get("_india_only") and re.match(r"^\d+ locations?$", j["location"].strip(), re.I):
                label = "pending"  # Workday "2 Locations": resolved from the job's own details below
            if label is None and j.get("_loc_pending"):
                label = "pending"  # place only on the job's own page
            if label is None:
                continue
            j.update(company=display, role_family=role, cities=hit, where=label)
            raw.append(j)
            n_match += 1
        part = isinstance(jobs, PartOfAList)
        runlog.append(dict(company=display, source=kind, feed=arg, status="partial" if part else "ok", jobs_total=len(jobs),
                           matched=n_match, note="stopped part-way: HTTP 429" if part else "auto-detected" if probed else ""))
        log(f"  {display:<28} {kind:<15} {len(jobs):>4} jobs, {n_match} match")

    for slug, ps in probe_seen.items():  # remember where each probed name has a job board (errors: try again next run)
        if not ps["errors"]:
            probe_cache[slug] = {"checked": today().isoformat(), "found": ps["found"]}
    try:
        with open(probe_path, "w", encoding="utf-8") as f:
            json.dump(probe_cache, f, indent=1)
    except OSError:
        pass
    if turns.groups:
        log(f"  Workday's answers: {turns.report()}")
    timings["Reading company job feeds"] = round(time.monotonic() - t_stage)
    t_stage = time.monotonic()

    # ---- fresher roles at companies these feeds don't cover
    listed, instead = set(), {}  # job systems the open jobs list was read for today, and companies it stands in for
    if cfg.get("open_jobs"):
        prog("Reading the open jobs list", 0, 1)
        refused = {r["company"] for r in runlog if r["source"] == "workday" and r["status"] != "ok"}
        extra, rows, covered = read_open_jobs(cfg, cities, role_of, profile, data_dir, log=log, refused=refused)
        for j in extra:
            if j["_standin"]:
                instead[j["company"]] = instead.get(j["company"], 0) + 1
        for r in runlog:  # the open list has the company's openings, so its list counts as read
            if r["source"] == "workday" and r["status"] != "ok" and instead.get(r["company"]):
                n = instead[r["company"]]
                r.update(status="ok", jobs_total=max(n, r["jobs_total"]), matched=n, note="Workday asked for fewer requests, so these come from the open jobs list")
        if instead:
            log(f"  Openings of {len(instead)} companies whose own Workday list couldn't be read: {sum(instead.values())}, from the open jobs list")
        raw += without_twins(raw, extra)
        runlog += rows
        listed = {f"stapply:{kind}" for kind in covered}
        prog("Reading the open jobs list", 1, 1)
        timings["Reading the open jobs list"] = round(time.monotonic() - t_stage)
        t_stage = time.monotonic()

    # ---- dedupe + age filter
    max_age = cfg.get("max_posting_age_days", 120)
    seen, jobs = set(), []
    for j in raw:
        key = j["apply_url"] or j["url"]
        if key in seen:
            continue
        seen.add(key)
        if j["posted"] and (today() - j["posted"]).days > max_age:
            continue
        jobs.append(j)

    # ---- merge earlier runs (a feed can fail or rate-limit on any given day)
    cache_path = os.path.join(data_dir, "jobfinder_cache.json")
    cache = {}
    if os.path.exists(cache_path):
        try:
            with open(cache_path, encoding="utf-8") as f:
                cache = json.load(f)
        except (ValueError, OSError):
            cache = {}

    def off_the_list(cj):
        """The open list stands in for this job's company today and doesn't have it. (It runs a day or two behind.)"""
        return cj.get("company") in instead and (cj.get("source") or "").startswith("Workday") and not cj.get("via") \
            and (cj.get("posted") or cj.get("first_seen") or "") < (today() - dt.timedelta(days=2)).isoformat()

    for key, cj in cache.items():
        if key in seen or has_closed(cj, runlog) or has_ended(cj) or off_the_list(cj):
            continue
        in_scope = bool(set(cj.get("cities") or []) & set(cities)) or \
            (not cj.get("cities") and cj.get("where") in ("Remote (India)", "India (city not stated)"))
        if not in_scope or cj.get("via") in listed:  # no longer on today's open jobs list: it has closed
            continue
        if not role_of(cj.get("title") or ""):  # config changed since that run, or a role you didn't pick
            continue
        cj = dict(cj)
        cj["posted"] = dt.date.fromisoformat(cj["posted"]) if cj.get("posted") else None
        if cj["posted"] and (today() - cj["posted"]).days > max_age:
            continue
        cj["source"] = cj["source"].replace(" (earlier run)", "") + " (earlier run)"
        if cj["source"].startswith("Workday") and not cj.get("wd_detail"):
            if workday_api(cj.get("url")):
                cj["wd_detail"] = workday_api(cj["url"])
        seen.add(key)
        jobs.append(cj)
    for j in jobs:
        key = j["apply_url"] or j["url"]
        j["first_seen"] = (cache.get(key) or {}).get("first_seen") or j.get("first_seen") or today().isoformat()

    if skip:  # companies you chose to skip
        jobs = [j for j in jobs if not skip_match(j["company"], skip)]

    # ---- details (description, real location) where the feed lists jobs without them
    log(f"{len(jobs)} matching openings. Reading details and checking links...")
    need = [j for j in jobs if j.get("wd_detail") or j.get("_sr_ref") or j.get("_detail")]
    prog("Reading job details", 0, max(len(need), 1))

    def detail(j):
        if j.get("wd_detail"):
            workday_detail(j)
        elif j.get("_sr_ref"):
            try:
                r = get(j["_sr_ref"])
                if r.ok:
                    secs = (r.json().get("jobAd") or {}).get("sections", {})
                    j["description"] = "\n".join(((v or {}).get("title") or "") + "\n" + strip_html((v or {}).get("text", ""))
                                                  for k, v in secs.items() if k != "companyDescription")
            except requests.RequestException:
                pass
        elif j.get("_detail"):
            kind, url = j["_detail"]
            try:
                DETAILERS[kind](j, url)
            except (requests.RequestException, ValueError, AttributeError, TypeError, KeyError):
                pass
        return j

    turns, busy, pools = WorkdayTurns(), set(), {}

    def read_workday(js):
        """One Workday site's postings, one at a time. When it refuses one twice in a row, the rest wait for the next
        run (their link check then trusts the feed)."""
        for j in js:
            site = urlparse(j["wd_detail"]).netloc
            if site in busy:
                j["_wd_resp"] = (429, {})
                continue
            workday_detail(j, turns)
            if j["_wd_resp"][0] == 429:
                busy.add(site)
        return js

    def submit(js):  # three sites at a time in each group of Workday's servers
        group = WorkdayTurns.group(urlparse(js[0]["wd_detail"]).netloc)
        if group not in pools:
            pools[group] = ThreadPoolExecutor(max_workers=3)
        return pools[group].submit(read_workday, js)

    def known(j):
        """The last two weeks' read of a posting that is on the company's own list today. None when it was posted again
        since, or its last day is over (still listed: the company has moved the date)."""
        r = read_before.get(j["wd_detail"])
        if r and not j.get("via") and "earlier run" not in j["source"] and not has_ended(r) and not (j.get("posted") and j["posted"].isoformat() > r["read_on"]):
            return r

    # Workday may cut a run short. So a posting that is known isn't asked for again, and those that look right for a
    # fresher come first, then those never read.
    read_path = os.path.join(data_dir, "workday_read.json")
    since = (today() - dt.timedelta(days=WORKDAY_REREAD_DAYS)).isoformat()
    read_before = {u: r for u, r in _read_json(read_path, {}).items() if r["read_on"] > since}
    first, rest, done = {}, {}, 0
    for j in need:
        if not j.get("wd_detail"):
            continue
        if j.get("_no_check"):  # its text came with the open list, and it isn't one to apply to
            j["_wd_resp"] = ("open list", {})
            done += 1
            continue
        r = known(j)
        if r:
            j.update(r, posted=dt.date.fromisoformat(r["posted"]) if r["posted"] else j.get("posted"), _wd_resp=("listed", {}))
            done += 1
        else:
            (first if j.get("via") or looks_early(j["title"]) else rest).setdefault(urlparse(j["wd_detail"]).netloc, []).append(j)
    for js in rest.values():
        js.sort(key=lambda j: bool((cache.get(j["apply_url"] or j["url"]) or {}).get("description")))
    log(f"  Workday postings read in the last two weeks: {done}; to read now: "
        f"{sum(map(len, first.values()))} for freshers, {sum(map(len, rest.values()))} others")
    with ThreadPoolExecutor(max_workers=8) as ex:
        others = [ex.submit(detail, j) for j in need if not j.get("wd_detail")]
        for sites, futs in ((first, []), (rest, others)):
            for fut in as_completed(futs + [submit(js) for js in sites.values()]):
                r = fut.result()
                done += len(r) if isinstance(r, list) else 1
                prog("Reading job details", done, len(need))
    for pool in pools.values():
        pool.shutdown()
    for name, sites in (("for freshers", first), ("others", rest)):
        got = [j["_wd_resp"][0] in (200, 404, 410) for js in sites.values() for j in js]
        if got:
            log(f"  Workday postings read ({name}): {sum(got)} of {len(got)}")
    if turns.groups:
        log(f"  Workday's answers: {turns.report()}")
    for j in need:
        status, info = j.get("_wd_resp") or (None, None)
        if status == 200 and info and info.get("canApply") is not False:
            read_before[j["wd_detail"]] = dict(read_on=today().isoformat(), description=j["description"][:12000], location=j["location"],
                                               closes=j["closes"], posted=j["posted"].isoformat() if j.get("posted") else None)
    with open(read_path, "w", encoding="utf-8") as f:
        json.dump(read_before, f, indent=0)

    timings["Reading job details"] = round(time.monotonic() - t_stage)
    t_stage = time.monotonic()
    kept = []
    for j in jobs:
        if j.get("where") == "pending":
            hit, label = where_label(j["location"], cities_kw, cfg)
            if label is None:
                continue
            j["cities"], j["where"] = hit, label
        text = j.get("description")
        if j.get("role_family") == "?" or (text and not j.get("via") and not says_software(j["title"]) and re.search(r"\bassociate engineer\b", j["title"], re.I)):
            if not about_software(text):  # the title doesn't say what the job is ("Graduate Engineer Trainee"): its text does
                continue
            j["role_family"] = OTHER_TECH if j["role_family"] == "?" else j["role_family"]
        kept.append(j)
    jobs = kept

    # ---- verify
    def verify(j):
        j.pop("level", None)  # older runs' field
        before = cache.get(j["apply_url"] or j["url"]) or {}
        lately = (j.get("_wd_resp") or [""])[0] == "listed"  # on the company's list today, and read in the last two weeks
        if j.get("description"):  # read today, or kept with an earlier run's posting text
            if "earlier run" not in j["source"] and not lately:
                j["read_on"] = today().isoformat()
        elif before.get("description"):  # today's read failed (Workday rate-limits, say): use the last read
            j["description"] = before["description"]
            j["read_on"] = before.get("read_on") or before.get("date_checked") or before.get("first_seen")
        if j.get("description"):
            j.update(assess(j["title"], j["description"], profile, j.get("campus"), j.get("manager")))
            j["last_read"] = dict({k: j[k] for k in READ_FIELDS}, on=j.get("read_on") or j.get("date_checked") or j["first_seen"])
        else:  # no posting text: the title rules (senior, PhD...) still count, then the last verdict read from the posting
            last = read_fields(j) or read_fields(before)
            t_only = assess(j["title"], "", profile, j.get("campus"), j.get("manager"))
            if last and t_only["fit"] != "Not eligible":
                j.update({k: last[k] for k in READ_FIELDS}, last_read=last)
            else:
                j.update(t_only)
        if bank_associate(j):
            j.update(fit="Stretch", why="at banks, Associate usually means about 3 years of experience")
        on = (j.get("last_read") or {}).get("on")
        if on and on != today().isoformat() and not lately:
            j["why"] += f" (posting as read on {_day(on)})"
        if j.get("wd_detail"):
            j["link_status"], j["http"], j["link_note"] = check_workday(j)
            if j.get("via") and j["link_status"] not in ("LIVE", "CLOSED"):  # Workday limits automated checks: trust the list
                j["link_status"], j["http"], j["link_note"] = "LIVE (in feed)", "", "on today's list of open jobs; the site limits automated checks"
        else:
            j["link_status"], j["http"], j["link_note"] = check_link(j["apply_url"] or j["url"])
        if "earlier run" not in j["source"] and j["link_status"] in ("NOT CHECKED", "UNREACHABLE"):
            j["link_status"] = "LIVE (in feed)"
            j["link_note"] = "in the company's live job feed today; " + (
                "the site turns away automated checks: open the link" if j["http"] else "this network couldn't open the page")
        if "earlier run" in j["source"] and j["link_status"] in ("LIVE (in feed)", "NOT CHECKED"):
            j["link_status"] = "LIKELY LIVE"
            j["link_note"] = f"couldn't re-check today; was in the company's live feed on {j.get('date_checked') or j['first_seen']}"
        if j["link_status"].startswith("LIVE"):
            j["date_checked"] = today().isoformat()
        j["legit"], j["legit_note"] = legit(j, cfg["companies"].get(j["company"]))
        parks = []
        for c in (j.get("cities") or []):
            parks += [f"{p} ({c})" for p in parks_of.get(j["company"], {}).get(c, [])]
        j["parks"] = ", ".join(parks)
        return j

    prog("Checking apply links", 0, max(len(jobs), 1))
    checked = []
    with ThreadPoolExecutor(max_workers=12) as ex:
        for i, fut in enumerate(as_completed([ex.submit(verify, j) for j in jobs]), 1):
            checked.append(fut.result())
            prog("Checking apply links", i, len(jobs))

    timings["Checking apply links"] = round(time.monotonic() - t_stage)
    t_stage = time.monotonic()

    def still_ok(j):
        if "earlier run" not in j["source"]:
            return True
        if j["link_status"].startswith("LIVE"):
            return True
        if j["link_status"] == "LIKELY LIVE":  # unconfirmed today: keep up to 7 days after last confirmation
            last = dt.date.fromisoformat(j.get("date_checked") or j["first_seen"])
            return (today() - last).days <= 7
        return False

    jobs = [j for j in checked if still_ok(j) and not (j["role_family"] == OTHER_TECH and j["fit"] == "Not eligible")]  # those are only for freshers
    groups = {}
    for j in jobs:
        groups.setdefault(role_key(j), []).append(j)
    roles_path = os.path.join(data_dir, "first_seen.json")
    roles_seen = _read_json(roles_path, {})  # role -> [first seen, last seen]: a repeat posting of a role isn't new
    jobs = []
    for k, grp in groups.items():
        # of the live postings the one that suits best stands for the role, then the newest; ties go to the one listed
        # first, so its link stays put
        grp.sort(key=lambda x: (not x["link_status"].startswith("LIVE"), FITS.index(x["fit"]), -(x["posted"].toordinal() if x.get("posted") else 0),
                                x["first_seen"], x["apply_url"] or x["url"]))
        if len(grp) > 1:
            grp[0]["link_note"] = "; ".join(x for x in [grp[0].get("link_note"), f"{len(grp) - 1} more posting(s) of this role in the same city"] if x)
        grp[0]["first_seen"] = min([x["first_seen"] for x in grp] + [(roles_seen.get(k) or [today().isoformat()])[0]])
        roles_seen[k] = [grp[0]["first_seen"], today().isoformat()]
        jobs.append(grp[0])
    forget = (today() - dt.timedelta(days=60)).isoformat()  # a role back after two months away counts as new again
    with open(roles_path, "w", encoding="utf-8") as f:
        json.dump({k: v for k, v in roles_seen.items() if v[1] >= forget}, f, indent=0)

    # ---- save cache (keeps other cities' openings too)
    new_cache = {k: v for k, v in cache.items() if k not in seen}
    for j in jobs:
        if j["link_status"].startswith("LIVE") or j["link_status"] == "LIKELY LIVE":
            d = {k: v for k, v in j.items() if not k.startswith("_") and k != "description"}
            d["posted"] = j["posted"].isoformat() if j.get("posted") else None
            if j.get("description"):  # so a later run can re-check "Can you apply?" if the feed fails that day
                d["description"] = j["description"][:12000]
            new_cache[j["apply_url"] or j["url"]] = d
    with open(cache_path, "w", encoding="utf-8") as f:
        json.dump(new_cache, f, indent=1)

    # ---- careers pages for companies without a public feed
    careers_rows = []
    for name, c in cfg["companies"].items():
        if c.get("ats") or not c.get("careers") or skip_match(name, skip):
            continue
        present = [ct for ct in cities if ct in parks_of.get(name, {})]
        if not present:
            continue
        if "{city}" in c["careers"]:
            for ct in present:
                careers_rows.append(dict(company=name, city=ct, url=c["careers"].replace("{city}", quote(ct)),
                                         parks=", ".join(parks_of.get(name, {}).get(ct, []))))
        else:
            careers_rows.append(dict(company=name, city=", ".join(present), url=c["careers"],
                                     parks="; ".join(f"{p} ({ct})" for ct in present for p in parks_of.get(name, {}).get(ct, []))))
    prog("Checking careers pages", 0, max(len(careers_rows), 1))
    with ThreadPoolExecutor(max_workers=8) as ex:
        futs = {ex.submit(check_link, row["url"]): row for row in careers_rows}
        for i, fut in enumerate(as_completed(futs), 1):
            row = futs[fut]
            row["status"], _, row["note"] = fut.result()
            if row["status"] == "LIVE":
                row["note"] = row["note"] or "page is up: search it for your role"
            prog("Checking careers pages", i, len(careers_rows))
    careers_rows.sort(key=lambda r: (r["city"], r["company"]))
    timings["Checking careers pages"] = round(time.monotonic() - t_stage)

    # ---- fresher programme watch: big companies' graduate drives
    t_stage = time.monotonic()
    n_prog = sum(1 for p in cfg.get("fresher_programmes") or [] if not skip_match(p.get("company"), skip))
    prog("Checking fresher programmes", 0, max(n_prog, 1))
    programmes = check_programmes(cfg, dict(DEFAULT_PROFILE, **profile).get("graduation_year"), data_dir,
                                  lambda i, n: prog("Checking fresher programmes", i, n))
    if n_prog:
        timings["Checking fresher programmes"] = round(time.monotonic() - t_stage)

    # ---- tech parks table
    live_count = {}
    for j in jobs:
        if j["link_status"].startswith("LIVE") or j["link_status"] == "LIKELY LIVE":
            for c in j.get("cities") or []:
                live_count[(j["company"], c)] = live_count.get((j["company"], c), 0) + 1
    park_rows, park_lists = [], []
    for city in cities:
        for p in cfg.get("tech_parks", {}).get(city, []):
            for s in p.get("sources") or [{"name": "", "url": ""}]:
                park_lists.append(dict(city=city, park=p["park"], area=p["area"], top20=bool(p.get("top20")),
                                       companies=len(p["companies"]), list=p.get("list", ""),
                                       source=s.get("name", ""), url=s.get("url", "")))
            for comp in p["companies"] or ["(no tenant list found)"]:
                cc = cfg["companies"].get(comp, {})
                link = (cc.get("careers") or "").replace("{city}", quote(city))
                if comp.startswith("("):
                    how = ""
                elif cc.get("ats"):
                    how = "Live job feed (auto)"
                elif link:
                    how = "Careers page (open the link)"
                else:
                    how = "LinkedIn search (open the link)"
                park_rows.append(dict(city=city, park=p["park"], area=p["area"], company=comp, how=how,
                                      careers=link or ("" if comp.startswith("(") else linkedin_search(comp, city)),
                                      openings=live_count.get((comp, city), 0), list=p.get("list", ""),
                                      top20=bool(p.get("top20"))))

    # ---- every company known in these cities: parks, other offices, job boards found, GCC lists
    company_rows = []
    for name, by_city in sorted(parks_of.items(), key=lambda x: x[0].lower()):
        cc = cfg["companies"].get(name, {})
        for city in cities:
            if city not in by_city:
                continue
            link = (cc.get("careers") or "").replace("{city}", quote(city))
            how = ("Live job feed (auto)" if cc.get("ats") else
                   "Careers page (open the link)" if link else "LinkedIn search (open the link)")
            via = (["Tech park list"] if by_city[city] else []) + list(cc.get("found_via") or [])
            company_rows.append(dict(company=name, city=city, parks=", ".join(by_city[city]), how=how,
                                     link=link or linkedin_search(name, city), openings=live_count.get((name, city), 0),
                                     found_via="; ".join(via) or "Office list"))
    # companies with live openings in a city where no list names them
    listed = {(r["company"], r["city"]) for r in company_rows}
    for (name, city), n in sorted(live_count.items(), key=lambda x: (x[0][0].lower(), x[0][1])):
        if (name, city) in listed or city not in cities:
            continue
        cc = cfg["companies"].get(name, {})
        link = (cc.get("careers") or "").replace("{city}", quote(city))
        company_rows.append(dict(company=name, city=city, parks="", how="Live job feed (auto)",
                                 link=link or linkedin_search(name, city), openings=n,
                                 found_via="; ".join(["Has openings here (job feed)"] + list(cc.get("found_via") or []))))

    # ---- job board searches (links only: these sites forbid bots)
    boards, fresher = board_links(cities, dict(DEFAULT_PROFILE, **profile).get("graduation_year"), list(role_cfg))

    # ---- serialisable result
    out_jobs = []
    for j in jobs:
        d = {k: v for k, v in j.items() if not k.startswith("_") and k not in ("description", "last_read", "read_on")}
        d["posted"] = j["posted"].isoformat() if j.get("posted") else ""
        d["closes"] = j.get("closes") or ""
        d["city"] = ", ".join(j.get("cities") or []) or j.get("where", "")
        out_jobs.append(d)
    rank = {v: i for i, v in enumerate(VERDICTS)}
    out_jobs.sort(key=lambda d: (0 if d["link_status"].startswith("LIVE") else 1 if d["link_status"] == "LIKELY LIVE" else 2,
                                 rank.get(d["fit"], 2), d["city"], d["role_family"], d["posted"] or ""))
    shown_roles = list(role_cfg) + ([OTHER_TECH] if any(j["role_family"] == OTHER_TECH for j in out_jobs) else [])
    result = dict(ran_at=started.isoformat(timespec="minutes"), date=today().isoformat(), cities=cities,
                  roles=shown_roles, jobs=out_jobs, runlog=runlog, careers=careers_rows, parks=park_rows, park_lists=park_lists,
                  companies=company_rows, programmes=programmes,
                  boards=boards, fresher_boards=fresher, seconds=int((dt.datetime.now() - started).total_seconds()), timings=timings,
                  probes_skipped=probes_skipped, profile={k: v for k, v in profile.items() if not k.startswith("_")})
    result = apply_skip(result, skip)  # marks them in the park and company lists
    with open(os.path.join(data_dir, "latest_results.json"), "w", encoding="utf-8") as f:
        json.dump(result, f, indent=1)
    live = sum(1 for j in out_jobs if j["link_status"].startswith("LIVE"))
    can = sum(1 for j in out_jobs if j["fit"] == "Apply" and j["link_status"].startswith(("LIVE", "LIKELY")))
    log(f"Done: {len(out_jobs)} openings ({live} live links, {can} you can apply to) in {result['seconds']}s")
    log("Time per stage: " + ", ".join(f"{k} {v}s" for k, v in timings.items()))
    return result


def load_latest(data_dir=DATA_DIR):
    p = os.path.join(data_dir, "latest_results.json")
    if not os.path.exists(p):
        return None
    with open(p, encoding="utf-8") as f:
        return json.load(f)


def load_applied(data_dir=DATA_DIR):
    p = os.path.join(data_dir, "applied.json")
    if os.path.exists(p):
        try:
            with open(p, encoding="utf-8") as f:
                return json.load(f)
        except ValueError:
            return {}
    return {}


def save_applied(applied, data_dir=DATA_DIR):
    os.makedirs(data_dir, exist_ok=True)
    with open(os.path.join(data_dir, "applied.json"), "w", encoding="utf-8") as f:
        json.dump(applied, f, indent=1)


# ----------------------------------------------------------------- excel
HDR_FILL = PatternFill("solid", fgColor="1F3864")
FILLS = {"LIVE": "E2EFDA", "LIKELY LIVE": "EAF3E2", "CLOSED": "FCE4D6", "BROKEN": "F8CBAD",
         "UNREACHABLE": "FFF2CC", "NOT CHECKED": "EDEDED"}
LINK_FONT = Font(color="0563C1", underline="single")
FIT_FILLS = {"Apply": "C6EFCE", "Stretch": "FFEB9C", "Maybe": "EDEDED", "Not eligible": "FFC7CE"}


def profile_text(profile):
    p = dict(DEFAULT_PROFILE, **(profile or {}))
    deg = p.get("degree") or p.get("degree_level", "").title()
    month = dt.date(2000, int(p["graduation_month"]), 1).strftime("%b ") if p.get("graduation_month") else ""
    return f"{deg}, graduating {month}{p['graduation_year']}, about {p['experience_years']:g} yr of work experience"


def _sheet(wb, title, headers, rows, widths, link_cols=()):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for r in rows:
        ws.append(r)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = HDR_FILL
        c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.freeze_panes = "A2"
    if rows:
        t = Table(displayName=re.sub(r"\W", "", title), ref=f"A1:{get_column_letter(len(headers))}{len(rows) + 1}")
        t.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
        ws.add_table(t)
        for col in link_cols:
            for r in range(2, len(rows) + 2):
                cell = ws.cell(r, col)
                if cell.value:
                    cell.hyperlink = cell.value
                    cell.font = LINK_FONT
    return ws


def write_xlsx(path, result, applied=None, college=None):
    applied = applied or {}
    college = college if college is not None else (result.get("profile") or {}).get("college")
    wb = Workbook()
    wb.remove(wb.active)
    ws = wb.create_sheet("How to use")
    jobs = result["jobs"]
    live = [j for j in jobs if j["link_status"].startswith(("LIVE", "LIKELY"))]
    n = {v: sum(1 for j in live if j.get("fit") == v) for v in VERDICTS}
    notes = [
        f"Job openings for {', '.join(result['roles'])} in {', '.join(result['cities'])} (plus remote / India-wide). Run {result['ran_at'].replace('T', ' ')}.",
        f"Checked against your profile: {profile_text(result.get('profile'))}.",
        f"Of {len(live)} live openings: {n['Apply']} you can apply to, {n['Stretch']} worth a try, {n['Maybe']} to read yourself, "
        f"{n['Not eligible']} not for you yet (senior titles, 2+ yrs asked, Master's/PhD needed, or other batches).",
        "Can you apply? Apply = fits your profile above (asks 0 yrs / fresher / intern / your batch, or no more experience than you have). "
        "Stretch = slightly above you (asks 1 yr, Master's/PhD preferred, level II, published research, top colleges like IIT or NIT): apply if the rest fits. "
        "Maybe = the posting states no years or degree, or couldn't be read today: read it. Not eligible = senior, asks 2+ yrs, needs a Master's or PhD, or only other batches.",
        "Why / From the posting: the reason and the exact line from the posting's required qualifications ('preferred' and 'nice to have' lines are ignored).",
        "Referral search: a LinkedIn search for people from your college (set under Your profile in the app) who mention that "
        "company, to ask for a referral; with no college set, people there among your 1st and 2nd connections.",
        "Openings: pulled from each company's own job system, so every row is a posting the company is publishing.",
        "Link status: LIVE = the apply page (or the company's own job system) confirms the job is open. LIVE (in feed) = the site rate-limited the check, but the job is in the company's live feed now. LIKELY LIVE = found on a run in the last 7 days and today's re-check was blocked. CLOSED / BROKEN = skip.",
        "Legit check: Verified = official company job system, no scam phrases (fees, deposits, WhatsApp-only, personal emails).",
        "Tech Parks: the IT parks in each city (the 20 main parks first), every company found in each, and how each is checked: "
        "live job feed (its openings are in Openings), careers page, or a LinkedIn search for that company in that city "
        "(internship and entry level). Tech Park Sources says where each park's list comes from: an official SEZ unit list "
        "names every company registered in the park's SEZ part (Pune, Mumbai); government approval papers name the companies "
        "whose SEZ approvals came up in 2024-2026 (Chennai, a few in Hyderabad); public pages name only some tenants.",
        "All Companies: every company the app knows in each city (tech park lists, other offices, companies whose public job "
        "boards list openings in your cities, and global capability centre (GCC) lists), with how each is checked and its live openings.",
        "Careers Pages: big employers with no public job feed (TCS, Infosys, Cognizant, Google, Microsoft...). Open the filtered link.",
        "Fresher Drives: big companies' graduate programmes (TCS NQT, Infosys, Wipro Elite, Cognizant GenC...), what each official page says about batches today, and when that last changed. Confirm dates on the official page.",
        "Fresher Boards: internship and fresher-job searches for each of your roles on Internshala, LinkedIn, Unstop and Naukri; filter the Type column for internships (links only; those sites forbid bots).",
        "Job Board Searches: ready-made Naukri / LinkedIn / Foundit / Indeed / Wellfound searches for each role.",
        "Refresh: open the Job Finder app (python start_app.py) and press Find jobs, or run python jobfinder.py.",
    ]
    for line in notes:
        ws.append([line])
    ws.column_dimensions["A"].width = 160
    ws["A1"].font = Font(bold=True, size=13)
    for r in range(1, len(notes) + 1):
        ws.cell(r, 1).alignment = Alignment(wrap_text=True, vertical="top")

    headers = ["#", "Applied?", "Company", "Role", "City", "Role family", "Can you apply?", "Why", "Experience asked",
               "Degree asked", "Batch", "From the posting", "Apply link", "Link status", "Legit check", "Location",
               "Tech park", "Notes on link / legit", "Posted", "Date checked", "First seen", "Source", "Your notes",
               "Referral search"]
    rows = []
    for i, j in enumerate(jobs, 1):
        key = j.get("apply_url") or j.get("url")
        a = applied.get(key, {})
        rows.append([i, "Yes" if a.get("applied") else "", j["company"], j["title"], j["city"], j["role_family"],
                     j.get("fit", ""), j.get("why", ""), j.get("exp_text", ""), j.get("degree", ""), j.get("batch", ""),
                     j.get("evidence", ""), key, j["link_status"], j["legit"], j["location"], j.get("parks", ""),
                     "; ".join(x for x in [j.get("legit_note"), j.get("link_note")] if x), j["posted"],
                     j.get("date_checked") or result["date"], j.get("first_seen", ""), j["source"], a.get("notes", ""),
                     referral_search(j["company"], college)])
    ws = _sheet(wb, "Openings", headers, rows,
                [4, 9, 20, 44, 16, 18, 13, 44, 13, 18, 10, 60, 50, 14, 12, 30, 30, 40, 11, 12, 11, 18, 24, 40],
                link_cols=(13, 24))
    for r in range(2, len(rows) + 2):
        st = ws.cell(r, 14).value or ""
        for k in sorted(FILLS, key=len, reverse=True):
            if st.startswith(k):
                ws.cell(r, 14).fill = PatternFill("solid", fgColor=FILLS[k])
                break
        fit = ws.cell(r, 7).value
        if fit in FIT_FILLS:
            ws.cell(r, 7).fill = PatternFill("solid", fgColor=FIT_FILLS[fit])

    _sheet(wb, "Tech Parks", ["City", "Tech park", "Area", "Top 20 park?", "Company", "How it's checked", "Link",
                              "Live matching openings", "How complete the park's list is"],
           [[p["city"], p["park"], p["area"], "Yes" if p.get("top20") else "", p["company"], p["how"], p["careers"],
             p["openings"], p.get("list", "")] for p in result["parks"]],
           [12, 42, 26, 10, 28, 30, 60, 12, 28], link_cols=(7,))
    if result.get("companies"):
        _sheet(wb, "All Companies", ["City", "Company", "Tech park(s)", "How it's checked", "Link", "Live matching openings",
                                     "Where the name comes from"],
               [[c["city"], c["company"], c["parks"], c["how"], c["link"], c["openings"], c["found_via"]]
                for c in sorted(result["companies"], key=lambda c: (c["city"], -c["openings"], c["company"].lower()))],
               [12, 30, 40, 30, 60, 12, 60], link_cols=(5,))
    if result.get("park_lists"):
        _sheet(wb, "Tech Park Sources", ["City", "Tech park", "Area", "Top 20 park?", "Companies listed",
                                         "How complete the list is", "Where the list comes from", "Source link"],
               [[s["city"], s["park"], s["area"], "Yes" if s["top20"] else "", s["companies"], s["list"], s["source"], s["url"]]
                for s in result["park_lists"]],
               [12, 42, 26, 10, 12, 26, 70, 60], link_cols=(8,))
    _sheet(wb, "Careers Pages", ["Company", "City", "Tech park(s)", "Careers search page", "Page status", "Note"],
           [[c["company"], c["city"], c["parks"], c["url"], c.get("status", ""), c.get("note", "")] for c in result["careers"]],
           [22, 14, 40, 70, 14, 30], link_cols=(4,))
    if result.get("programmes"):
        _sheet(wb, "Fresher Drives", ["Company", "Programme", "What the page says", "Batch years on the page",
                                      "Line about the batch", "Notes (date checked)", "Last change seen", "Official page"],
               [[x["company"], x["programme"], x["status"], x["years"], x["evidence"], x["notes"], x["since"], x["url"]]
                for x in result["programmes"]], [16, 34, 40, 18, 60, 70, 14, 60], link_cols=(8,))
    _sheet(wb, "Fresher Boards", ["City", "Type", "Role", "What", "Site", "Link"],
           [[b["city"], b.get("kind", ""), b.get("role", "") or "All roles", b["what"], b["site"], b["url"]]
            for b in result.get("fresher_boards", [])], [12, 11, 22, 44, 12, 100], link_cols=(6,))
    _sheet(wb, "Job Board Searches", ["City", "Search", "Board", "Link"],
           [[b["city"], b["search"], b["board"], b["url"]] for b in result["boards"]], [12, 26, 12, 110], link_cols=(4,))
    _sheet(wb, "Run Log", ["Company", "Job system", "Feed id", "Status", "Jobs in feed", "Matched you", "Note"],
           [[x["company"], x["source"], x["feed"], x["status"], x["jobs_total"], x["matched"], x["note"]]
            for x in sorted(result["runlog"], key=lambda x: (x["status"] != "ok", -x["matched"], x["company"]))],
           [26, 16, 56, 10, 12, 12, 50])
    wb.active = 1
    wb.save(path)
    return path


def main():
    ap = argparse.ArgumentParser(description="Find live openings for your target roles.")
    ap.add_argument("--config", default=os.path.join(HERE, "config.json"))
    ap.add_argument("--cities", nargs="*", help="Cities to search (default: all in config.json)")
    ap.add_argument("--out", default=None, help="Excel path (default: ../Job_Openings_<date>.xlsx)")
    ap.add_argument("--data-dir", default=DATA_DIR)
    ap.add_argument("--no-probe", action="store_true", help="skip auto-detecting extra companies")
    ap.add_argument("--read-dataset", action="store_true", help="read Stapply's whole job dataset (about 2 GB, needs duckdb) instead of the "
                                                                "small daily list on the website, and write that list; the website's run uses this")
    args = ap.parse_args()
    cfg = load_config(args.config)
    if args.read_dataset:
        cfg["open_jobs"] = dict(cfg.get("open_jobs") or {}, read_dataset=True)
    result = run_search(cfg, cities=args.cities, probe=not args.no_probe, data_dir=args.data_dir,
                        log=lambda *a: print(*a, flush=True))
    out = args.out or os.path.join(HERE, "..", f"Job_Openings_{result['date']}.xlsx")
    write_xlsx(out, result, load_applied(args.data_dir))
    print("Excel:", os.path.abspath(out))


if __name__ == "__main__":
    sys.exit(main())
