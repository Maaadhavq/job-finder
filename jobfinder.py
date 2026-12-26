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
import base64
import datetime as dt
import difflib
import functools
import hashlib
import html
import json
import os
import re
import socket
import sys
import threading
import time
import unicodedata
import zlib
from concurrent.futures import ThreadPoolExecutor, as_completed
from urllib.parse import quote, unquote, urljoin, urlparse
from urllib.robotparser import RobotFileParser

import requests
import urllib3
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

HERE = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(HERE, "data")
# How the engine introduces itself to job sites. The website's daily run sets its own plain name.
UA = os.environ.get("JOBFINDER_USER_AGENT") or ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                                                "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")
TIMEOUT, TOP_SECONDS = 25, 30  # seconds without a byte, and until an answer's first lines are there
ANSWER_SECONDS, ANSWER_BYTES = 120, 80_000_000  # one whole answer may take this long and be this big
PAGE_BYTES = 5_000_000  # what is read of a web page at most
OWN_NAME = {"User-Agent": "Mozilla/5.0 (compatible; JobFinder/1.0; reads public job feeds)"}  # said to companies' own careers sites
SILENT_SECONDS, SILENT_TRIES = 60, 6  # a site that hasn't answered for this long, in this many tries, is left alone


class _Watched:
    """A connection that is cut when an answer's first lines don't arrive in time. requests' own time limit starts again
    with every byte, so a site that sends one now and then could hold a run for ever."""

    def getresponse(self, *a, **k):
        sock = self.sock

        def cut():
            try:
                socket.socket.shutdown(sock, socket.SHUT_RDWR)
            except (OSError, TypeError):  # it's closed already
                pass
        timer = threading.Timer(TOP_SECONDS, cut)
        timer.daemon = True
        timer.start()
        try:
            return super().getresponse(*a, **k)
        finally:
            timer.cancel()


class _Adapter(requests.adapters.HTTPAdapter):
    """Reads the list of trusted certificates once. requests reads it again for every connection, and that takes more computing
    than all the rest of a run. Every site's certificate is still checked. A network with a list of its own keeps using that."""

    def init_poolmanager(self, *a, **k):
        if not (os.environ.get("REQUESTS_CA_BUNDLE") or os.environ.get("CURL_CA_BUNDLE")):
            k["ssl_context"] = urllib3.util.ssl_.create_urllib3_context()
            k["ssl_context"].load_verify_locations(requests.certs.where())
        super().init_poolmanager(*a, **k)
        self.poolmanager.pool_classes_by_scheme = {
            scheme: type(pool.__name__, (pool,), {"ConnectionCls": type("Watched", (_Watched, pool.ConnectionCls), {})})
            for scheme, pool in (("http", urllib3.HTTPConnectionPool), ("https", urllib3.HTTPSConnectionPool))}

    def cert_verify(self, conn, url, verify, cert):
        if verify is True and conn.conn_kw.get("ssl_context"):
            conn.cert_reqs = "CERT_REQUIRED"
        else:
            super().cert_verify(conn, url, verify, cert)


session = requests.Session()
session.mount("https://", _Adapter(pool_connections=50))  # sites whose connection stays open for the next request
session.mount("http://", _Adapter())
session.headers.update({"User-Agent": UA, "Accept-Language": "en-US,en;q=0.9"})

OFFICIAL_ATS_HOSTS = ("greenhouse.io", "lever.co", "ashbyhq.com", "smartrecruiters.com",
                      "workable.com", "myworkdayjobs.com", "amazon.jobs", "oraclecloud.com",
                      "successfactors.com", "icims.com", "taleo.net", "keka.com", "freshteam.com",
                      "zohorecruit.com", "zohorecruit.in", "darwinbox.in", "darwinbox.com", "mynexthire.com", "recruitee.com", "gem.com", "eightfold.ai", "jobs2web.com")
SCAM_PATTERNS = [r"registration fee", r"security deposit", r"pay (?:a|the) fee", r"processing fee",
                 r"whatsapp\s*(?:only|us|me)", r"telegram", r"refundable", r"\bpay\b.{0,20}\bto (?:apply|join)",
                 r"@gmail\.com", r"@yahoo\.com", r"wire transfer", r"guaranteed (?:job|placement)"]
CLOSED_MARKERS = [r"no longer (?:accepting|available|open)", r"position has been filled", r"job (?:is )?(?:not found|closed|expired)",
                  r"this job (?:has )?expired", r"posting (?:has been )?closed", r"page (?:you are looking for )?(?:could not be|cannot be|not) found",
                  r"the job you are looking for", r"this position is closed", r"job has been removed",
                  r"posting for this position has (?:already )?expired", r"can.t view this job because it.s not available"]
WORKDAY_PAGES = 25  # a company's list on Workday is read whole up to this many pages of 20 jobs
COMING_BATCH_DAYS = 300  # a posting for a batch that hasn't graduated yet is kept this long: "2027 Campus Hire" opens the autumn before
WORKDAY_REREAD_DAYS = 14  # a posting on the company's list today isn't asked for again this soon after it was read
ROLE_SEARCH_TERMS = ["data", "machine learning", "AI", "analyst", "software", "developer", "intern", "graduate", "trainee", "new associate", "developer new associate", "data new associate"]  # where a list is too long to read whole


def today():
    return dt.date.today()


# ----------------------------------------------------------------- saved files
class Problem(Exception):
    """Something the user has to sort out. Its text tells them what to do."""


class BadFile(Problem):
    """A settings file that can't be used."""


class NoInternet(Problem):
    """None of the job sites could be reached."""


def _patiently(do):
    """do(), tried again for a few seconds while Windows says that another program has the file open."""
    for wait in (0.05, 0.1, 0.2, 0.4, 0.8, 1.6):
        try:
            return do()
        except PermissionError:
            time.sleep(wait)
    return do()


def _load_json(path):
    def read():
        with open(path, "rb") as f:
            return f.read()
    raw = _patiently(read)
    try:
        return json.loads(raw)
    except UnicodeDecodeError:  # saved by an old Notepad
        return json.loads(raw.decode("cp1252", "replace"))


def _read_json(path, default):
    """A saved file's content, or `default` when there is none or it is damaged."""
    try:
        data = _load_json(path)
    except (OSError, ValueError, RecursionError):
        return default
    return data if isinstance(data, type(default)) else default


def _entries(path, clean):
    """A saved file's entries, each as `clean` returns it. One that `clean` can't use (None, or an error) is left out."""
    good = {}
    for k, v in _read_json(path, {}).items():
        try:
            v = clean(v)
        except Exception:
            continue
        if v:
            good[k] = v
    return good


def _save_json(path, data, **how):
    """Writes the new file next to the old one, then puts it in its place. So a save that is cut short (the app was closed,
    the disk is full) never leaves half a file, and another window never reads one."""
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    part = f"{path}.{os.getpid()}-{threading.get_ident()}.tmp"
    try:
        with open(part, "w", encoding="utf-8") as f:
            json.dump(data, f, **how)
            f.flush()
            os.fsync(f.fileno())
        _patiently(lambda: os.replace(part, path))
    finally:
        if os.path.exists(part):
            os.remove(part)


PROFILE_PATH = os.path.join(HERE, "profile.json")  # your own profile; git-ignored, overrides config.json's


def _settings(path):
    """A file that people change by hand, so a mistake in it is explained."""
    name = os.path.basename(path)
    try:
        data = _load_json(path)
    except FileNotFoundError:
        raise BadFile(f"{name} is missing. Bring it back, or download Job Finder again.") from None
    except OSError as e:
        raise BadFile(f"{name} can't be opened ({e.strerror}). Close any program that has it open, then try again.") from None
    except json.JSONDecodeError as e:
        raise BadFile(f"{name} has a mistake near line {e.lineno}, often a missing comma, quote or bracket. Correct it, then try again.") from None
    except (ValueError, RecursionError):
        data = None
    if not isinstance(data, dict):
        raise BadFile(f"{name} isn't in the form it came in. Bring back an earlier copy, or download Job Finder again.")
    return data


# What config.json and a run's results must look like. "*": every name; "?": it may be left out; object: anything.
_CONFIG = {"cities": {"*": [str]}, "roles": {"*": [str]}, "exclude_title_words": [str], "companies": {"*": {"ats?": [str], "careers?": str, "found_via?": [str], "also?": [str]}},
           "tech_parks?": {"*": [{"park": str, "area": object, "companies": [str], "sources?": [dict]}]}, "other_offices?": {"*": [str]},
           "fresher_programmes?": [{"company": str, "programme": object, "url": str}], "probe?": [str], "board_candidates?": dict, "open_jobs?": dict,
           "max_posting_age_days?": int}
_RESULTS = {"ran_at": str, "date": str, "seconds": int, "cities": [str], "roles": [str], "profile?": dict, "timings?": dict,
            **{k: [dict] for k in ("jobs", "runlog", "careers", "parks", "boards", "companies?", "park_lists?", "programmes?", "fresher_boards?", "checked?")}, "also?": {"*": [str]}}


def _misfit(v, form, at=""):
    """Where `v` isn't in the form it should be, in words; "" when it is."""
    kind = type(form) if isinstance(form, (dict, list)) else form
    if not isinstance(v, kind):
        return f"{at or 'it'} should be " + {dict: "names and values inside { }", list: "a list inside [ ]", str: 'a text inside " "', int: "a number"}[kind]
    parts = []
    if isinstance(form, list):
        parts = [(x, form[0], f"{at}, number {n},") for n, x in enumerate(v, 1)]
    elif isinstance(form, dict):
        for name, inside in form.items():
            key = name.rstrip("?")
            if name == "*":
                parts += [(x, inside, f"{at} > {k}") for k, x in v.items() if not k.startswith("_")]
            elif v.get(key) is not None:
                parts.append((v[key], inside, f"{at} > {key}" if at else key))
            elif key == name:
                return f'{at or "it"} has no "{key}"'
    return next((m for m in (_misfit(*x) for x in parts) if m), "")


def load_config(path=None):
    """config.json with your own profile.json on top. When profile.json can't be used, `_profile_problem` says why, and
    config.json's example profile stands in."""
    cfg = _settings(path or os.path.join(HERE, "config.json"))
    wrong = _misfit(cfg, _CONFIG)
    if wrong:
        raise BadFile(f"config.json has a mistake: {wrong}. Correct it, then try again.")
    mine = {}
    if os.path.exists(PROFILE_PATH):
        try:
            mine = _settings(PROFILE_PATH)
        except BadFile as e:
            cfg["_profile_problem"] = str(e)
    example = cfg.get("profile")
    cfg["profile"] = sound_profile(dict(example if isinstance(example, dict) else {}, **mine))
    return cfg


def save_profile(profile):
    _save_json(PROFILE_PATH, {k: v for k, v in profile.items() if not k.startswith("_")}, indent=1, ensure_ascii=False)


def sound_profile(p):
    """A profile whose values are all of the right kind: people also write profile.json by hand. One that makes no sense
    takes the usual value."""
    p = dict(p)
    if isinstance(p.get("graduation_year"), str):  # "May 2027"
        p["graduation_year"] = (re.findall(r"(?:19|20)\d\d", p["graduation_year"]) or [""])[-1]
    for k, usual, low, high in (("graduation_year", DEFAULT_PROFILE["graduation_year"], *GRADUATION_YEARS), ("graduation_month", 0, 1, 12),
                                ("experience_years", 0, 0, 50), ("weekly_target", 10, 1, 100)):
        if k in p:
            try:
                v = float(p[k])
            except (TypeError, ValueError, OverflowError):
                v = usual
            v = v if low <= v <= high else usual
            p[k] = v if k == "experience_years" and v % 1 else int(v)
    if "degree_level" in p:
        level = as_text(p["degree_level"]).lower()
        p["degree_level"] = "phd" if re.search(r"ph\.?\s*d|doctor", level) else "master" if re.search(r"master|\bm\.?\s*(?:tech|sc|s|e|ca|ba)\b", level) else "bachelor"
    if "skip_companies" in p:  # a list, or names with commas between them
        names = re.split(r"[,\n]", p["skip_companies"]) if isinstance(p["skip_companies"], str) else p["skip_companies"] if isinstance(p["skip_companies"], list) else []
        p["skip_companies"] = [n for n in (one_line(x, 120) for x in names) if n]
    return dict(p, **{k: one_line(p[k], 120) for k in ("degree", "college") if k in p})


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
    for key in ("jobs", "careers", "programmes", "checked"):
        out[key] = [r for r in result.get(key) or [] if not skip_match(r.get("company"), skip)]
    for key in ("companies", "parks"):
        out[key] = [dict(r, how=SKIPPED, openings=0) if skip_match(r.get("company"), skip) else r
                    for r in result.get(key) or []]
    return out


# ----------------------------------------------------------------- http helpers
class TooMuch(requests.RequestException):
    """The site kept sending for too long, or sent far more than a job list ever is."""


def _whole(r, first=None):
    """The answer `r` with its text read (or only its `first` bytes), within limits: a site that sends a byte now and then
    could hold a run for ever, and one that never stops could fill the memory."""
    stop, parts, size = time.monotonic() + ANSWER_SECONDS, [], 0
    read = getattr(r.raw, "read1", None) or r.raw.read  # read1 returns what has arrived, without waiting for more
    try:
        while True:
            part = read(65536, decode_content=True)
            if not part:
                r.raw.read(decode_content=True)  # tells the pool that the connection is free
                break
            parts.append(part)
            size += len(part)
            if first and size >= first:
                break
            if size > ANSWER_BYTES:
                raise TooMuch(f"stopped after {size // 1_000_000} MB")
            if time.monotonic() > stop:
                raise TooMuch(f"timed out: still sending after {ANSWER_SECONDS} seconds")
    except urllib3.exceptions.HTTPError as e:
        raise requests.exceptions.ChunkedEncodingError(e) from e
    finally:
        r.close()
    r._content, r._content_consumed = b"".join(parts), True
    return r


_silent = {}  # site -> [when its first unanswered request was sent, how many since, when the last was sent]; an answer clears it


def _site(url):
    """What goes quiet together: a job system's own domain ("acme.keka.com" is on keka.com), else the host."""
    host = url.split("/")[2].lower() if url.count("/") > 1 else url
    return next((h for h in OFFICIAL_ATS_HOSTS if host.endswith(h)), host)


def _send(how, url, first=None, **kw):
    """One request. A site that stopped answering is only tried once a minute: hundreds of links there would each wait for
    nothing."""
    site, sent = _site(url), time.monotonic()
    quiet = _silent.get(site)
    if quiet and quiet[1] >= SILENT_TRIES and sent - quiet[0] > SILENT_SECONDS:
        if sent - quiet[2] < SILENT_SECONDS:
            raise requests.ConnectionError(f"{site} stopped answering")
        quiet[2] = sent
    try:
        r = _whole(how(url, timeout=TIMEOUT, stream=True, **kw), first)
    except (requests.ConnectionError, requests.Timeout) as e:
        if not isinstance(e, requests.exceptions.ProxyError):
            quiet = _silent.setdefault(site, [sent, 0, sent])
            quiet[1:] = quiet[1] + 1, max(quiet[2], sent)
        raise
    except requests.RequestException:
        raise
    except ValueError as e:  # an address that can't exist, such as "https://..example.com"
        raise requests.exceptions.InvalidURL(str(e)) from e
    _silent.pop(site, None)
    return r


def get(url, retry=(429, 500, 502, 503, 504), first=None, **kw):
    """GET with retries on 429/5xx and lost connections. A host blocked by the network fails at once. `first`: only that
    many bytes of the page are needed."""
    r = None
    for attempt in range(3):
        try:
            r = _send(session.get, url, first, **kw)
        except requests.exceptions.ProxyError:
            raise
        except (requests.ConnectionError, requests.Timeout, requests.exceptions.ChunkedEncodingError) as e:
            if attempt == 2 or "stopped answering" in str(e):
                raise
            time.sleep(2 * (attempt + 1))
            continue
        if r.status_code in retry and attempt < 2:
            time.sleep(3 * (attempt + 1))
            continue
        return r
    return r


def post(url, payload):
    """A job search (Workday, MyNextHire). A refused one (429) comes back at once: WorkdayTurns says when to ask Workday again."""
    r = None
    for attempt in range(3):
        r = _send(session.post, url, json=payload, headers={"Accept": "application/json", "Content-Type": "application/json"})
        if r.status_code in (422, 500, 502, 503, 504) and attempt < 2:
            time.sleep(5 * (attempt + 1))
            continue
        return r
    return r


# A feed is other people's data: a title can be missing or a number, a date impossible, a link "javascript:...", a text
# can hold half an emoji. None of that may stop a run or spoil a file, so every posting goes through sound().
# what Excel and web files can't hold, and marks that turn the text around them back to front
_UNSAFE = re.compile("[\x00-\x08\x0b-\x1f\x7f\u202a-\u202e\u2066-\u2069\ud800-\udfff\ufffe\uffff]")


def as_text(v):
    """A value from a feed as text that every file can hold; "" for a list or nothing at all."""
    return _UNSAFE.sub(" ", str(v)) if isinstance(v, (str, int, float)) and not isinstance(v, bool) else ""


def one_line(v, limit):
    return " ".join(as_text(v)[:limit * 4].split())[:limit].strip()


def as_link(v):
    """A web address that a browser can open, or ""."""
    v = as_text(v).strip()
    if len(v) > 2000 or not re.match(r"https?://[^\s/?#@\[\]\\<>\"']+\.[^\s/?#@\[\]\\<>\"']+(?:[/?#]|$)", v, re.I):
        return ""
    return re.sub(r"[\s\"<>\\^`{|}]", lambda m: quote(m[0]), v)


def sound(job):
    """A posting whose fields are all of the kind they should be, or None when it has no title or no link to open."""
    if not isinstance(job, dict):
        return None
    title, link = one_line(job.get("title"), 300), as_link(job.get("apply_url")) or as_link(job.get("url"))
    if not _UNSEEN.sub("", title) or not link:
        return None
    posted = job.get("posted")
    return dict(job, title=title, location=one_line(job.get("location"), 600), url=as_link(job.get("url")) or link, apply_url=link,
                posted=min(posted, today()) if isinstance(posted, dt.date) else None, description=as_text(job.get("description")),
                **{k: clean(job[k]) for k, clean in (("wd_detail", as_link), ("_company", lambda v: one_line(v, 120) or None)) if job.get(k)})


def saved_job(j):
    """A posting as an earlier run or the website's run saved it (with its dates as texts), or None when it can't be used."""
    good = sound(j)
    if not good:
        return None
    for k in ("posted", "first_seen", "date_checked", "closes", "read_on"):
        if j.get(k):
            day = parse_date(j[k])
            good[k] = day.isoformat() if day else None
    good.update({k: one_line(j[k], 120) for k in ("company", "source", "where", "role_family", "via", "board") if k in j})
    if "cities" in j:
        good["cities"] = [c for c in j["cities"] or [] if isinstance(c, str)]
    last = j.get("last_read")
    if last and not (isinstance(last, dict) and last.get("fit") in FITS and all(isinstance(last.get(k), str) for k in (*READ_FIELDS, "on"))):
        good.pop("last_read")
    return good


def _each(items, make):
    """make(item) for each posting on a list. One that isn't as expected becomes None (run_search counts those) instead of
    costing the company's others. make() returns None for a posting to leave out."""
    if not isinstance(items, list):  # not the same as an empty list, which says that every job has closed
        raise RuntimeError("no job list in the answer")
    out = []
    for item in items:
        try:
            job = make(item)
        except Exception:
            out.append(None)
            continue
        if job:
            out.append(job)
    return out


_PAGE_CODE = re.compile(r"(?is)<(script|style)\b[^<>]*>.*?</\1\s*>")


def strip_html(s):
    """HTML to plain text with one line per paragraph or bullet, so separate requirements stay separate."""
    s = _PAGE_CODE.sub(" ", html.unescape(as_text(s)))
    s = re.sub(r"(?i)<\s*(?:br|/p|/li|li|/div|/h[1-6]|/tr|/ul|/ol)\b[^<>]*>", "\n", s)
    s = html.unescape(re.sub(r"<[^<>]+>", " ", s))
    s = re.sub(r"[ \t\r\f\v\xa0\u200b]+", " ", s)
    return re.sub(r" *\n[\s]*", "\n", s).strip()


def parse_date(s):
    """The date in a feed's value (a text, or milliseconds since 1970), or None when there is none that makes sense."""
    try:
        day = _date_in(s)
    except (ValueError, OverflowError, OSError):  # "2026-13-45", or a number far out of range
        return None
    return day if day and day.year >= 2000 else None


def _date_in(s):
    if not s or isinstance(s, bool):
        return None
    if isinstance(s, (int, float)):  # epoch ms
        return dt.datetime.fromtimestamp(s / 1000, dt.timezone.utc).date()
    s = str(s)[:200]
    m = re.match(r"(\d{4}-\d{2}-\d{2})", s)
    if m:
        return dt.date.fromisoformat(m.group(1))
    for fmt in ("%B %d, %Y", "%b %d, %Y", "%d %B %Y", "%d %b %Y", "%d-%b-%Y"):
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

def _no_board(r):
    """None for a board that doesn't exist. A site that refuses, or is too busy or broken today, is an error instead."""
    if r.status_code in (401, 403, 429) or r.status_code >= 500 or re.search(r"<title>[^<]*\b(?:outage|maintenance|temporarily unavailable)\b", r.text[:5000], re.I):
        raise RuntimeError(f"HTTP {r.status_code}" if r.status_code >= 400 else "the job site is down today")
    return None


class PartOfAList(list):
    """The jobs read before the site stopped answering: some of the company's list, so the others may still be open."""

    def __init__(self, jobs=(), why="HTTP 429"):
        super().__init__(jobs)
        self.why = why


class SearchResults(list):
    """What a search found on a list that is too long to read whole. A job that isn't among them may still be open."""


def _cut_short(r):
    return f"HTTP {r.status_code}" if r.status_code != 200 else "an answer couldn't be read"


def fetch_greenhouse(slug):
    """The job list only (light); the text of the jobs that match is read in the details step."""
    r = get(f"https://boards-api.greenhouse.io/v1/boards/{slug}/jobs")
    if r.status_code != 200:
        return _no_board(r)

    def job(j):
        return dict(title=j.get("title", ""), location=(j.get("location") or {}).get("name", ""),
                    url=j.get("absolute_url"), apply_url=j.get("absolute_url"),
                    posted=parse_date(j.get("first_published") or j.get("updated_at")),
                    description="", source="Greenhouse", _company=j.get("company_name"),
                    _detail=("greenhouse", f"https://boards-api.greenhouse.io/v1/boards/{slug}/jobs/{j.get('id')}"))
    return _each(r.json().get("jobs"), job)


def fetch_lever(slug):
    r = get(f"https://api.lever.co/v0/postings/{slug}?mode=json")
    if r.status_code != 200:
        return _no_board(r)
    data = r.json()
    if not isinstance(data, list):
        return None

    def job(j):
        cats = j.get("categories") or {}
        locs = cats.get("allLocations") or [cats.get("location", "")]
        wt = as_text(j.get("workplaceType"))
        return dict(title=j.get("text", ""), location="; ".join(l for l in locs if l) + (f" ({wt})" if wt else ""),
                    url=j.get("hostedUrl"), apply_url=j.get("applyUrl") or j.get("hostedUrl"),
                    posted=parse_date(j.get("createdAt")),
                    description="\n".join([as_text(j.get("descriptionPlain"))] + [
                        as_text(x.get("text")) + "\n" + strip_html(x.get("content", "")) for x in j.get("lists") or [] if isinstance(x, dict)]
                        + [as_text(j.get("additionalPlain"))]),
                    source="Lever")
    return _each(data, job)


def fetch_ashby(slug):
    r = get(f"https://api.ashbyhq.com/posting-api/job-board/{slug}")
    if r.status_code != 200:
        return _no_board(r)

    def job(j):
        locs = [as_text(j.get("location"))] + [as_text(a.get("location")) for a in j.get("secondaryLocations") or []]
        pa = (j.get("address") or {}).get("postalAddress") or {}  # "HQ" as the location, the city in the address
        place = _join_place(pa.get("addressLocality"), pa.get("addressRegion"), pa.get("addressCountry"))
        if place and as_text(pa.get("addressLocality")).lower() not in " ".join(locs).lower():
            locs.append(place)
        if j.get("isRemote"):
            locs.append("Remote")
        return dict(title=j.get("title", ""), location="; ".join(l for l in locs if l),
                    url=j.get("jobUrl"), apply_url=j.get("applyUrl") or j.get("jobUrl"),
                    posted=parse_date(j.get("publishedAt")),
                    description=as_text(j.get("descriptionPlain")) or strip_html(j.get("descriptionHtml", "")),
                    source="Ashby")
    return _each(r.json().get("jobs"), job)


def fetch_smartrecruiters(slug):
    out, offset = [], 0

    def job(j):
        loc = j.get("location") or {}
        return dict(title=j.get("name", ""),
                    location=", ".join(x for x in [as_text(loc.get(k)) for k in ("city", "region", "country")] if x) + (" (Remote)" if loc.get("remote") else ""),
                    url=f"https://jobs.smartrecruiters.com/{slug}/{j.get('id')}",
                    apply_url=f"https://jobs.smartrecruiters.com/{slug}/{j.get('id')}",
                    posted=parse_date(j.get("releasedDate")), description="",
                    source="SmartRecruiters", _sr_ref=as_link(j.get("ref")), _india_only=True)
    while True:
        try:
            r = get(f"https://api.smartrecruiters.com/v1/companies/{slug}/postings?limit=100&offset={offset}&country=in")
            if r.status_code != 200:
                raise RuntimeError(f"HTTP {r.status_code}")
            data = r.json()
            if offset == 0 and data["totalFound"] == 0:  # none in India, or a company it doesn't know: it answers both the same way
                return None
            out += _each(data.get("content"), job)
        except Exception as e:
            if offset == 0:
                raise
            return PartOfAList(out, str(e) if str(e).startswith("HTTP") else type(e).__name__)
        offset += 100
        if offset >= data["totalFound"]:
            return out
        if offset > 1000:
            return PartOfAList(out, "only the first 1,100 jobs were read")


def fetch_workable(slug):
    """Workable's public job widget; details=true brings each posting's full text in the same request."""
    r = get(f"https://apply.workable.com/api/v1/widget/accounts/{slug}", params={"details": "true"})
    if r.status_code != 200:
        return _no_board(r)

    def job(j):
        loc = ", ".join(x for x in [as_text(j.get(k)) for k in ("city", "state", "country")] if x)
        if j.get("telecommuting"):
            loc += " (Remote)"
        return dict(title=j.get("title", ""), location=loc, url=j.get("url") or j.get("shortlink"),
                    apply_url=j.get("application_url") or j.get("url"),
                    posted=parse_date(j.get("published_on") or j.get("created_at")),
                    description="".join(f"{k}: {v}\n" for k, v in (("Experience", as_text(j.get("experience"))),
                                                                   ("Education", as_text(j.get("education")))) if v)
                    + strip_html(j.get("description")), source="Workable")
    return _each(r.json().get("jobs"), job)


# Job systems that many Indian companies use. Each company has its own address on the vendor's site,
# e.g. acme.keka.com; the slug in config.json is that first part ("keka:acme").
def _join_place(*parts):
    seen = []
    for p in parts:
        p = as_text(p).strip().strip(",")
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


_OWN_YEARS = re.compile(r"\bexperience(?: (?:required|needed|level|range))?\s*[:–-]\s*\d+\s*(?:\+|-|–|—|to)?\s*\d*\s*\+?\s*(?:years?|yrs?)\b"
                        r"|\b0\s*(?:-|–|—|to)\s*[1-3]\s*\+?\s*(?:years?|yrs?)\b", re.I)


def with_years(exp, text):
    """A posting's text, headed by the years its form asks for. The form is left out when the text states them itself:
    some forms say "2-3 years" above a text that says "0-2 years"."""
    return text if not exp or _OWN_YEARS.search(text) else f"Experience: {exp}\n{text}"


def fetch_keka(slug):
    base = f"https://{slug}.keka.com/careers"
    r = get(f"{base}/api/jobs/default/active", allow_redirects=False)  # an unknown company is redirected away
    if r.status_code != 200:
        return _no_board(r)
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

    def job(j):
        if not j.get("id"):
            return None
        locs = [_join_place(l.get("city") or l.get("name"), l.get("state"), l.get("countryName"))
                for l in j.get("jobLocations") or [] if isinstance(l, dict)]
        exp = _years(j.get("experience"))
        url = f"{base}/jobdetails/{j['id']}"
        return dict(title=j.get("title") or "", location="; ".join(l for l in locs if l), url=url, apply_url=url,
                    posted=parse_date(j.get("publishedOn")),
                    description=with_years(exp, strip_html(j.get("description"))),
                    source="Keka", _company=company)
    return _each(data, job)


def _json_ld_job(page):
    """The schema.org JobPosting a job page embeds for search engines, or {}."""
    for blk in re.findall(r'<script[^<>]*application/ld\+json[^<>]*>(.*?)</script>', page, re.S | re.I):
        try:
            d = json.loads(blk, strict=False)  # (some hold bare line breaks)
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
    r = get(f"{base}/jobs", first=PAGE_BYTES)
    if r.status_code != 200 or not urlparse(r.url).netloc.endswith("freshteam.com"):
        return _no_board(r)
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
    if not out and "freshteam.com/" not in r.text:  # a real job page has Freshteam's own parts even when it's empty
        raise RuntimeError("no job list in the answer")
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
    answers, problem = [], None
    # a company's site is on one of Zoho's two data centres, unless its whole address is given ("careers.zohocorp.com")
    for base in [f"https://{slug}"] if "." in slug else [f"https://{slug}.zohorecruit.{tld}" for tld in ("in", "com")]:
        try:
            r = get(f"{base}/jobs/Careers", first=PAGE_BYTES)
        except requests.exceptions.ProxyError:
            raise
        except requests.RequestException as e:
            problem = e
            continue
        answers.append(r)
        if r.status_code != 200 or urlparse(r.url).netloc != urlparse(base).netloc:
            continue
        listed = _hidden_json(r.text, "jobs")
        if not isinstance(listed, list):
            continue
        meta = _hidden_json(r.text, "meta")
        org = meta.get("org_info") if isinstance(meta, dict) else None
        company = org.get("company_name") if isinstance(org, dict) else None

        def job(j):
            if not j.get("id") or j.get("Publish") is False:
                return None
            loc = _join_place(j.get("City"), j.get("State"), j.get("Country"))
            if j.get("Remote_Job") is True:
                loc = (loc + " (Remote)").strip()
            url = f"{base}/jobs/Careers/{j['id']}"
            desc, day = strip_html(j.get("Job_Description")), parse_date(j.get("Date_Opened"))
            whole = desc and not (len(desc) < 300 and desc.endswith(("...", "…")))  # some lists hold only the first 150 letters
            return dict(title=j.get("Posting_Title") or j.get("Job_Opening_Name") or "", location=loc, url=url, apply_url=url, posted=day,
                        description=with_years(_years(j.get("Work_Experience")), desc), source="Zoho Recruit", _company=company, _loc_pending=not loc,
                        **({} if whole and day and loc else {"_detail": ("zohorecruit", url)}))  # many lists leave some out: the job's own page has them
        return _each(listed, job)
    if problem and not answers:
        raise problem
    for r in answers:
        _no_board(r)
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
    items, page, link, why = [], 1, f"{base}/ms/candidate/careers/" + "{id}", ""
    while page <= 40:  # older portals: GET with page and limit
        r = get(api, params={"page": page, "limit": 50}, headers={"Accept": "application/json"})
        try:
            msg = (r.json() or {}).get("message") if r.status_code == 200 else None
        except ValueError:
            msg = None
        got = (msg or {}).get("jobs") if isinstance(msg, dict) else None
        if not isinstance(got, list) or not got:
            why = _cut_short(r) if items and not isinstance(got, list) else ""
            break
        items += got
        page += 1
        if len(items) >= int((msg or {}).get("jobscount") or 0):
            break
    else:
        why = "only the first 2,000 jobs were read"
    none_there = got == []
    if not items:  # newer portals: POST, ten jobs a page
        link = f"{base}/ms/candidatev2/main/careers/jobDetails/" + "{id}"
        for page in range(1, 61):
            try:
                r = _send(session.post, f"{api}/alljobs", params={"companyId": "main"},
                          json={"companyId": "main", "page": page, "sort_option": "new", "limit": 10},
                          headers={"Accept": "application/json", "Origin": base,
                                   "Referer": f"{base}/ms/candidatev2/main/careers/allJobs"})
                d = r.json() if r.status_code == 200 else {}
            except ValueError:
                d = {}
            got = d.get("data") if isinstance(d, dict) and d.get("status") == "success" else None
            if not isinstance(got, list) or not got:
                why = _cut_short(r) if items and not isinstance(got, list) else ""
                break
            items += got
            if len(items) >= int(d.get("job_counts") or 0) or len(got) < 10:
                break
        else:
            why = "only the first 600 jobs were read"
        if not items and page == 1:
            missing = _no_board(r)
            if none_there and r.status_code == 200 and got is None:  # a newer portal, but not its list
                raise RuntimeError("no job list in the answer")
            return [] if none_there or got == [] else missing

    def job(j):
        if not j.get("id"):
            return None
        locs = next((v for v in (j.get("tool_tip_locations"), j.get("officelocation_show_arr_list")) if isinstance(v, list) and v), None)
        loc = "; ".join(dict.fromkeys(x for x in (as_text(x).strip().rstrip(",") for x in locs) if x)) if locs else \
            as_text(j.get("locations") or j.get("officelocation_show_arr"))
        url = link.replace("{id}", str(j["id"]))
        exp = j.get("experience_from") if j.get("experience_from") not in (None, "", 0, "0") else None  # 0 is what nobody filled in
        desc = strip_html(j.get("jd"))
        return dict(title=j.get("designation_display_name") or j.get("title") or j.get("designation_name") or "",
                    location=loc, url=url, apply_url=url,
                    posted=_epoch(j.get("posted_on")) or parse_date(j.get("created_on")),
                    description=(f"Experience: {exp}+ years\n" if exp is not None else "") + desc, source="Darwinbox",
                    **({} if desc else {"_detail": ("darwinbox", f"{api}/{j['id']}")}))
    jobs = _each(items, job)
    return PartOfAList(jobs, why) if why else jobs


def fetch_mynexthire(slug):
    """MyNextHire, used by many Indian product companies (Angel One, ShareChat, Licious): one request brings the whole list."""
    base = f"https://{slug}.mynexthire.com/employer"
    r = post(f"{base}/careers/reqlist/get", {"source": "careers", "code": "", "filterByBuId": -1})
    if r.status_code != 200:
        return _no_board(r)

    def job(j):
        if not j.get("reqId"):
            return None
        page = {"pageType": "jd", "cvSource": "careers", "reqId": str(j["reqId"]), "requester": {"id": "", "code": "", "name": ""},
                "page": "careers", "bufilter": -1, "customFields": []}  # how its own careers page links to a job
        url = f"{base}/jobs?src=careers&p=" + base64.b64encode(json.dumps(page, separators=(",", ":")).encode()).decode()
        lo, hi = j.get("expMin") or 0, j.get("expMax") or 0
        exp = _years(f"{lo:g} - {hi:g}" if hi else f"{lo:g}+" if lo else "")  # "0 to 0" is what nobody filled in
        places = [as_text(x.get("office")) for x in j.get("locationList") or [] if isinstance(x, dict)]
        return dict(title=j.get("reqTitle") or "", location="; ".join(dict.fromkeys(p for p in places if p)) or as_text(j.get("location")),
                    url=url, apply_url=url, posted=parse_date(j.get("approvedOn")),
                    description=with_years(exp, strip_html(j.get("jdDisplay"))), source="MyNextHire")
    return _each(r.json().get("reqDetailsBOList"), job)


def fetch_zwayam(domain):
    """Zwayam, ten jobs a page. `domain` is the company's own careers site, such as "careers.practo.com"."""
    home = get(f"https://{domain}/", first=PAGE_BYTES)  # it sends you on to careers.practo.com/practo/, where the job pages are
    if home.status_code != 200:
        return _no_board(home)
    base, out, start = home.url.split("?")[0].rstrip("/"), [], 0

    def job(j):
        j = j["_source"]
        if not j.get("jobUrl"):
            return None
        url, exp = f"{base}/jobview/{j['jobUrl']}", _years(j.get("yrsOfExperience") or j.get("experienceUIField"))
        more = max(strip_html(j.get("mediumDescription")), strip_html(j.get("mediumDescriptionWithoutHtml")), key=len)  # the first is cut after 300 letters
        return dict(title=j.get("jobTitle") or "", location=as_text(j.get("location")), url=url, apply_url=url,
                    posted=parse_date(j.get("jobCreatedDate") or j.get("createdDate")),
                    description=with_years(exp, "\n".join(x for x in (strip_html(j.get("role")), more) if x)),
                    source="Zwayam")
    while True:
        want = {"paginationStartNo": start, "selectedCall": "sort", "sortCriteria": {"name": "modifiedDate", "isAscending": False}, "anyOfTheseWords": ""}
        try:
            r = _send(session.post, "https://public.zwayam.com/jobs/search", files={"filterCri": (None, json.dumps(want)), "domain": (None, domain)})
            if r.status_code != 200:
                raise RuntimeError(f"HTTP {r.status_code}")
            data = r.json().get("data") or {}
            total = int(data.get("totalCount") or 0)
            if start == 0 and not total:
                return None
            page = _each(data.get("data"), job)
        except Exception as e:
            if start == 0:
                raise
            return PartOfAList(out, str(e) if str(e).startswith("HTTP") else type(e).__name__)
        out += page
        start += 10
        if start >= total or not page:
            return out
        if start >= 600:
            return PartOfAList(out, "only the first 600 jobs were read")


def fetch_recruitee(slug):
    """Recruitee's public list of openings, with their texts. A company on its own address has that as the slug."""
    host = slug if "." in slug else f"{slug}.recruitee.com"
    r = get(f"https://{host}/api/offers/", allow_redirects=False)
    if r.status_code != 200:
        return _no_board(r)

    def job(j):
        places = [_join_place(x.get("city") or x.get("name"), x.get("state"), x.get("country")) for x in j.get("locations") or [] if isinstance(x, dict)]
        return dict(title=j.get("title") or "", location="; ".join(dict.fromkeys(p for p in places if p)) or as_text(j.get("location")) + (" (Remote)" if j.get("remote") else ""),
                    url=j.get("careers_url"), apply_url=j.get("careers_url"), posted=parse_date(j.get("published_at") or j.get("created_at")),
                    description=strip_html(j.get("description")) + "\n" + strip_html(j.get("requirements")), source="Recruitee", _company=j.get("company_name"))
    return _each(r.json().get("offers"), job)


def fetch_gem(slug):
    r = get(f"https://api.gem.com/job_board/v0/{slug}/job_posts/")
    if r.status_code != 200:
        return _no_board(r)

    def job(j):
        places = [as_text((x.get("location") or {}).get("name")) for x in [j, *(j.get("offices") or [])]]
        return dict(title=j.get("title") or "", location="; ".join(dict.fromkeys(p for p in places if p)) + (" (Remote)" if j.get("location_type") == "remote" else ""),
                    url=j.get("absolute_url"), apply_url=j.get("absolute_url"), posted=parse_date(j.get("first_published_at") or j.get("created_at")),
                    description=strip_html(j.get("content")) or as_text(j.get("content_plain")), source="Gem")
    return _each(r.json(), job)


def fetch_deshaw(_=None):
    """D. E. Shaw India: its careers page holds the whole list, with the texts."""
    r = get("https://www.deshawindia.com/careers/work-with-us", first=PAGE_BYTES)
    if r.status_code != 200:
        return _no_board(r)

    def job(j):
        about, url = j["data"], f"https://www.deshawindia.com/careers/{j['data']['jobUrl'].lower()}"
        texts = about.get("jobDescription") or {}
        return dict(title=j.get("displayName") or "", location="; ".join(f"{x['name']}, India" for x in j.get("office") or []), url=url, apply_url=url, posted=None,
                    description="\n".join(strip_html(texts.get(k)) for k in ("websiteDescription", "description") if texts.get(k)), source="D. E. Shaw careers")
    listed = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', r.text, re.S)
    return _each(json.loads(listed[1])["props"]["pageProps"]["regularJobs"], job)


# Four job systems of big global companies. Each reader asks the company's own careers site for its jobs in India.
ORACLE_JOB = "https://{}/hcmRestApi/resources/latest/recruitingCEJobRequisitionDetails?expand=all&onlyData=true&finder=ById;Id=%22{}%22,siteNumber={}"


def fetch_oracle(slug):
    """Oracle: "host|site number"."""
    host, _, site = slug.partition("|")
    base, out, start = f"https://{host}/hcmRestApi/resources/latest", [], 0

    def job(j):
        places = [j.get("PrimaryLocation")] + [x.get("Name") for x in j.get("secondaryLocations") or [] if isinstance(x, dict)]
        url = f"https://{host}/hcmUI/CandidateExperience/en/sites/{site}/job/{j['Id']}"
        return dict(title=j.get("Title") or "", location="; ".join(dict.fromkeys(as_text(x) for x in places if x)), url=url, apply_url=url, posted=parse_date(j.get("PostedDate")),
                    description="", source="Oracle", _detail=("oracle", ORACLE_JOB.format(host, j["Id"], site)))
    while True:
        r = get(f"{base}/recruitingCEJobRequisitions?onlyData=true&expand=requisitionList.secondaryLocations&finder=findReqs;siteNumber={site},location=India,limit=200,offset={start},sortBy=POSTING_DATES_DESC")
        if r.status_code != 200:
            return PartOfAList(out, f"HTTP {r.status_code}") if start else _no_board(r)
        page = (r.json().get("items") or [{}])[0]
        found = page.get("requisitionList")
        if not isinstance(found, list):
            return PartOfAList(out, "an answer without a list") if start else None
        out += _each(found, job)
        start += 200
        if not found or start >= int(page.get("TotalJobsCount") or 0):
            return out
        if start >= 2000:  # a bank with 13,000 openings
            return PartOfAList(out, "only the newest 2,000 jobs were read")


def _detail_oracle(j, url):
    r = get(url)
    if r.ok:
        about = (r.json().get("items") or [{}])[0]
        j["description"] = "\n".join(strip_html(about[k]) for k in ("ExternalDescriptionStr", "ExternalResponsibilitiesStr", "ExternalQualificationsStr") if about.get(k))
        j["closes"] = _oracle_end(about)


def _oracle_end(about):
    """The day a posting is taken down, in India's time ("2026-12-23T18:30:00+00:00" is when 24 Dec begins), or ""."""
    end = parse_date(as_text(about.get("ExternalPostedEndDate"))[:10])
    if not end or end > today() + dt.timedelta(days=400):  # some give the year 4712
        return ""
    late = as_text(about["ExternalPostedEndDate"])[11:16] >= "18:30"
    return (end + dt.timedelta(days=late)).isoformat()


def fetch_eightfold(host):
    """Eightfold: the careers site's address. Ten jobs a page."""
    home = get(f"https://{host}/careers", first=PAGE_BYTES)
    if home.status_code != 200:
        return _no_board(home)
    named = re.search(r'"domain"\s*:\s*"([\w.-]+)"', html.unescape(home.text))
    domain, out, start, newer = named[1] if named else host.split(".")[0] + ".com", [], 0, True

    def ask():
        return get(f"https://{host}/api/" + (f"pcsx/search?domain={domain}&query=" if newer else f"apply/v2/jobs?domain={domain}&num=10") + f"&location=India&start={start}&sort_by=timestamp")

    def job(j):
        places = j.get("locations") if isinstance(j.get("locations"), list) else [j.get("location")]
        url = f"https://{host}/careers/job/{j['id']}"
        text = f"https://{host}/api/" + (f"pcsx/position_details?position_id={j['id']}&domain={domain}&hl=en" if newer else f"apply/v2/jobs/{j['id']}?domain={domain}")
        return dict(title=j.get("name") or "", location="; ".join(as_text(x) for x in places if x), url=url, apply_url=url,
                    posted=_epoch(j.get("postedTs") or j.get("t_create")), description="", source="Eightfold", _detail=("eightfold", text))
    while True:
        r = ask()
        if r.status_code != 200 and newer and not start:  # sites that haven't moved to its newer version
            newer = False
            r = ask()
        if r.status_code != 200:
            return PartOfAList(out, f"HTTP {r.status_code}") if start else _no_board(r)
        page = r.json()
        page = page.get("data") or page
        found = page.get("positions")
        if not isinstance(found, list):
            return PartOfAList(out, "an answer without a list") if start else None
        out += _each(found, job)
        start += 10
        if not found or start >= int(page.get("count") or 0):
            return out
        if start >= 1000:
            return PartOfAList(out, "only the newest 1,000 jobs were read")


def _detail_eightfold(j, url):
    r = get(url)
    if r.ok:
        about = r.json()
        about = about.get("data") or about
        j["description"] = strip_html(about.get("jobDescription") or about.get("job_description"))


def fetch_successfactors(host):
    """SuccessFactors: the careers site's address. Its site map, made for search engines, has every open job: as a link
    with the place and title in it (/job/Pune-Data-Engineer-MH-411001/1443452500/), or with its text. Newest first."""
    r = get(f"https://{host}/sitemap.xml")
    if r.status_code != 200:
        return _no_board(r)

    def job(entry):
        link = re.search(r"<(loc|link)>([^<]*/job/([^/<]+)/(\d{5,})/?)</\1>", entry)
        if not link:
            return None
        url, words = html.unescape(link[2]), re.sub(r"[-_\s]+", " ", unquote(html.unescape(link[3]))).strip()
        title, place, text = (re.search(rf"<{k}>(.*?)</{k}>", entry, re.S) for k in ("title", "g:location", "description"))
        place = strip_html(place[1]) if place else words
        title = strip_html(title[1]).removesuffix(f"({place})").strip() if title else words
        text = strip_html(html.unescape(re.sub(r"<!\[CDATA\[|\]\]>", "", text[1]))) if text else ""
        return dict(title=title, location=place, url=url, apply_url=url, posted=None, description=text, source="SuccessFactors", _detail=("successfactors", url), _id=int(link[4]))
    if not re.search(r"<(?:urlset|rss)\b", r.text):
        return None
    jobs = _each(re.findall(r"<(?:url|item)>.*?</(?:url|item)>", r.text, re.S), job)
    return sorted(filter(None, jobs), key=lambda j: -j.pop("_id"))


def _detail_successfactors(j, url):
    """The job's own page has the day it was posted, its title and places in full, and the text."""
    r = get(url, first=PAGE_BYTES)
    if not r.ok:
        return
    page = _PAGE_CODE.sub(" ", r.text)

    def held(k):
        return [html.unescape(x).strip() for x in re.findall(rf'itemprop="{k}"[^>]*content="([^"]*)"', page)]
    title, text = (strip_html(_element(page, mark)) for mark in (r'itemprop="title"', r'(?:itemprop="description"|class="jobdescription")'))
    if len(text) < 700:  # the newer pages keep it in many blocks
        text = max(text, strip_html(_element(page, r'class="(?:[^"]* )?jobDisplay(?: [^"]*)?"')), key=len)
        said = re.split(r"(?im)^\s*(?:job )?description\s*:\s*$", re.sub(r"(?im)^\s*apply now\W*$", "", text))[-1]
        if no_text(title, said):  # a form that nobody filled in (Birlasoft): "Country/Region: IN ... Description: Area(s) of responsibility"
            text = said
    j["description"] = text or j["description"]
    day = re.sub(r"^\w{3} (\w{3} \d+) [\d:]+ \w+ (\d{4})$", r"\1, \2", (held("datePosted") or [""])[0])  # "Wed Dec 23 08:00:00 UTC 2026"
    m = re.search(r'Posting (?:Start )?Date:?\s*</span>\s*<span[^>]*\blang="([^"]*)"[^>]*>\s*(\d+)/(\d+)/(\d+)\s*<', page)
    if not day and m:
        month, date = (m[2], m[3]) if m[1] == "en-US" else (m[3], m[2])
        day = f"{2000 + int(m[4]) % 100}-{int(month):02}-{int(date):02}"
    j["posted"] = j.get("posted") or parse_date(day)
    places = [x for x in (html.unescape(x).strip() for x in re.findall(r'class="jobGeoLocation"[^>]*>([^<$]+)<', page)) if x] or held("streetAddress")
    if not places and held("addressLocality"):
        places = [_join_place(*(x for k in ("addressLocality", "addressRegion", "addressCountry") for x in held(k)[:1]))]
    start = j["location"].lower().find(" ".join(re.findall(r"[^\W_]+", title)[:2]).lower()) if title else 0
    if start > 0 and not places:  # "Pune Associate Engineer 411014": what comes before the title
        places = [j["location"][:start].strip()]
    j["location"] = "; ".join(dict.fromkeys(x for x in places if x)) or j["location"]
    j["title"] = title or j["title"]


def _element(page, mark):
    """The HTML inside the first element whose opening tag has `mark` (a regular expression) in it."""
    m = re.search(rf"<(\w+)\b[^>]*{mark}[^>]*>", page)
    depth = 1
    for t in re.finditer(rf"<(/?){m[1]}\b[^>]*>", page[m.end():]) if m else ():
        depth += -1 if t[1] else 1
        if not depth:
            return page[m.end():m.end() + t.start()]
    return ""


def fetch_phenom(site):
    """Phenom: the careers site's address with its country and language, such as "careers.acme.com/global/en"."""
    host, country, lang = site.split("/")
    out, start = [], 0

    def job(j):
        url = f"https://{site}/job/{j['jobId']}"
        places = j.get("multi_location") if isinstance(j.get("multi_location"), list) else []
        return dict(title=j.get("title") or "", location="; ".join(as_text(x) for x in places if x) or as_text(j.get("cityStateCountry") or j.get("location")), url=url, apply_url=url,
                    posted=parse_date(j.get("postedDate") or j.get("dateCreated")), description="", source="Phenom", _detail=("phenom", url))
    while True:
        r = post(f"https://{host}/widgets", {"lang": f"{lang}_{country}", "deviceType": "desktop", "country": country, "pageName": "search-results", "ddoKey": "refineSearch", "siteType": "external",
                                             "from": start, "size": 100, "jobs": True, "counts": True, "all_fields": ["country"], "selected_fields": {"country": ["India", "INDIA", "IND", "IN"]}})
        if r.status_code != 200:
            return PartOfAList(out, f"HTTP {r.status_code}") if start else _no_board(r)
        page = r.json().get("refineSearch") or {}
        found = (page.get("data") or {}).get("jobs")
        if not isinstance(found, list):
            return PartOfAList(out, "an answer without a list") if start else None
        out += _each(found, job)
        start += 100
        if not found or start >= int(page.get("totalHits") or 0):
            return out if out or country == "global" else fetch_phenom(f"{host}/global/en") or []  # the site for the US, say, leaves out India
        if start >= 3000:
            return PartOfAList(out, "only the first 3,000 jobs were read")


# Some big companies (Optum, Synopsys, ServiceNow...) use a job system without an open feed. Their own careers site still lists
# every job for search engines and visitors, so it is read like a visitor would: its rules (robots.txt) first, and without hurry.
CAREERS_GAP, CAREERS_PAGES = 0.4, 80  # seconds between two pages of a job list, and pages at most
TEASER = 400  # letters: a shorter job text is only the first lines, which don't say who can apply
_CAREERS_JOB = re.compile(r"<loc>\s*(https://[^<\s]+?/job/([^/<]+)/([^/<]+)/\d+/\d{5,}/?)\s*</loc>", re.I)  # /job/hyderabad/ai-or-ml-engineer/34088/104451018768
_CAREERS_JOB_2 = re.compile(r"<loc>\s*(https://[^<\s?]+?/job-details/[\d-]+-([^/<?]+)-([^-/<?]+))(?:\?[^<]*)?\s*</loc>", re.I)  # /job-details/2026-166072-data-analyst-pune
_CAPITALS = re.compile(r"\b(?:ai|ml|genai|llm|qa|it|sql|etl|bi|sap|aws|api|ui|ux|ii|iii|iv|vlsi|asic|soc|rtl|hr|sde|sre|r&d)\b", re.I)


def fetch_careers(slug):
    """A company's own careers site. "careers:<host>" reads the site map it makes for search engines, where a job's address
    holds its place and title ("careers:<host>|/jobs.xml" when that has another name); "careers:<host>|<path>" reads the
    numbered pages of its job list (/jobs?page=2), or an Avature search with its filters ("careers:<host>|/en_US/careers/SearchJobs/India/")."""
    host, _, path = slug.partition("|")
    rules, r = RobotFileParser(), get(f"https://{host}/robots.txt", headers=OWN_NAME)
    if r.status_code in (401, 403, 429) or r.status_code >= 500:
        return _no_board(r)
    rules.parse(r.text.splitlines() if r.ok else [])
    if not rules.can_fetch("*", f"https://{host}{path or '/job/'}"):
        raise RuntimeError("its rules ask programs not to read it")
    if path and not path.endswith(".xml"):
        return (_careers_avature if re.search("SearchJobs|listFilterMode", path) else _careers_list)(host, path)
    r = get(f"https://{host}{path or '/sitemap.xml'}", headers=OWN_NAME)
    if r.status_code != 200:
        return _no_board(r)
    if "<loc>" not in r.text:
        return None

    def job(found):
        url, place, title = (html.unescape(x) for x in found)
        place, title = (re.sub(r"[-_\s]+", " ", unquote(x)).strip().title() for x in (place, title))
        return dict(title=_CAPITALS.sub(lambda m: m[0].upper(), title), location=place, url=url, apply_url=url, posted=None, description="", source="Company careers site", _detail=("careers", url))
    found = _CAREERS_JOB.findall(r.text) + [(url, place, title) for url, title, place in _CAREERS_JOB_2.findall(r.text)]
    return _each(list(dict.fromkeys(found)), job)


def _careers_list(host, path):
    out, seen = [], set()

    def job(card):
        link = re.search(r'<a\b[^>]*\bjs-view-job\b[^>]*>', card)
        href = re.search(r'href="([^"]+)"', link[0]) if link else None
        if not href:
            return None
        url = urljoin(f"https://{host}{path}", html.unescape(href[1]))
        title = strip_html(card[link.end():].partition("</a>")[0])
        places = re.findall(r'class="[^"]*\bjob-(?:location-item|meta-location)\b[^"]*"[^>]*>([^<]+)<', card) or re.findall(r'<li class="list-inline-item">([^<]+)</li>', card)[:1]
        day = re.search(r'<time datetime="([^"]+)"', card)
        return dict(title=title, location="; ".join(re.sub(r"\+ \d+ other locations?", "", " ".join(html.unescape(x).split())).strip() for x in places), url=url, apply_url=url,
                    posted=parse_date(day[1]) if day else None, description="", source="Company careers site", _detail=("careers", url))
    for page in range(1, CAREERS_PAGES + 1):
        r = get(f"https://{host}{path}", params={"page": page}, headers=OWN_NAME, first=PAGE_BYTES)
        if r.status_code != 200:
            return PartOfAList(out, f"HTTP {r.status_code}") if out else _no_board(r)
        new = [j for j in _each(re.split(r'<div class="card card-job\b', r.text)[1:], job) if j and j["url"] not in seen]
        if not new:
            return out if out or "job" in r.text else None
        seen.update(j["url"] for j in new)
        out += new
        last = re.search(r'aria-label="Last page (\d+)"', r.text)
        if last and page >= int(last[1]):
            return out
        time.sleep(CAREERS_GAP)
    return PartOfAList(out, f"only the first {CAREERS_PAGES} pages were read")


def _careers_avature(host, path):
    """A search on an Avature site (Siemens, Siemens Energy, Macquarie), whose pages hold a few jobs each and link to the next ones."""
    out, seen, url, at = [], set(), f"https://{host}{path}", 0

    def job(card):
        link = re.search(r'<a\b[^>]*href="([^"]+/(?:Job|Folder)Detail[^"]*)"[^>]*>(.*?)</a>', card, re.S)
        if not link:
            return None
        address = html.unescape(link[1])
        place = strip_html(_element(card, r'class="[^"]*(?:-|__)location\b[^"]*"')) or strip_html("".join(re.findall(r'alt="[^"]*Location[^"]*"[^>]*>\s*<p>(.*?)</p>', card, re.S)[:1]))
        day = re.search(r'alt="[^"]*Date[^"]*"[^>]*>\s*<p>(.*?)</p>', card, re.S)
        place = "" if re.match(r"multiple locations", place, re.I) else re.sub(r"\s*,\s*", ", ", " ".join(place.split()))
        return dict(title=strip_html(link[2]), location=place, url=address, apply_url=address, posted=parse_date(strip_html(day[1])) if day else None, description="",
                    source="Company careers site", _detail=("careers", address), _loc_pending=not place)
    for _ in range(CAREERS_PAGES):
        r = get(url, headers=OWN_NAME, first=PAGE_BYTES)
        if r.status_code != 200:
            return PartOfAList(out, f"HTTP {r.status_code}") if out else _no_board(r)
        new = [j for j in _each(re.findall(r'<article\b[^>]*\barticle--result\b.*?</article>', r.text, re.S), job) if j and j["url"] not in seen]
        seen.update(j["url"] for j in new)
        out += new
        pages = {int(n): html.unescape(u) for u, n in re.findall(r'href="([^"]*[?&](?:amp;)?(?:folder|job)Offset=(\d+)[^"]*)"', r.text)}
        at = min((n for n in pages if n > at), default=None)
        if not new or at is None:
            return out if out or "article" in r.text else None
        url = pages[at]
        time.sleep(CAREERS_GAP)
    return PartOfAList(out, f"only the first {CAREERS_PAGES} pages were read")


def _avature_job(page):
    """What an Avature job page says: its labelled facts ({"Job ID": "533186", "Posted since": "23-Dec-2026"}) and its text."""
    facts, text = {}, []
    for part in re.split(r'<div class="article__content__view__field\b(?!_)[^"]*"\s*>', page)[1:]:
        label, value = (strip_html(_element(part, rf'class="[^"]*__view__field__{k}\b[^"]*"')) for k in ("label", "value"))
        if label and len(value) < TEASER:
            facts.setdefault(label.rstrip(": "), value)
        elif value:
            text.append(f"{label}\n{value}" if label else value)
    return facts, "\n".join(text)


def _detail_careers(j, url):
    """The job's own page: the job data it holds for search engines, or else its main text. (Not for a senior role: its title says enough.)"""
    if _SENIOR_T.search(j["title"]):
        j["_link"] = ("LIVE (in feed)", "", "on the company's own job list today")
        return
    r = get(url, first=PAGE_BYTES, headers=OWN_NAME)
    if not r.ok:
        return
    jp, parts = _json_ld_job(r.text), re.search(r"data-react-props='([^']*jobDescriptionSection[^']*)'", r.text)
    if jp:
        place = _json_ld_place(jp)
        j["title"], j["description"] = strip_html(as_text(jp.get("title"))) or j["title"], strip_html(as_text(jp.get("description")))
        j["posted"] = j.get("posted") or parse_date(jp.get("datePosted"))
        if place:  # some name only the state there, and the city in the address
            j["location"] = place if j["location"].lower() in place.lower() else f"{j['location']}, {place}"
    if parts:  # Publicis Sapient: the whole text is with the page's settings
        about = json.loads(html.unescape(parts[1]))
        j["description"] = "\n".join(strip_html(about[k].get("body")) for k in ("jobDescriptionSection", "qualificationDescriptionSection") if isinstance(about.get(k), dict))
    elif not j["description"] and "article__content__view__field" in r.text:  # Avature
        facts, text = _avature_job(_PAGE_CODE.sub(" ", r.text))
        level = [f"{k}: {v}" for k, v in facts.items() if re.search(r"experience|career level", k, re.I)]  # "Experience level: Recent College Graduate"
        j["description"] = "\n".join(level + [text])
        j["posted"] = j.get("posted") or next((parse_date(v) for k, v in facts.items() if re.search(r"\b(?:date|posted)\b", k, re.I)), None)
        if j.get("_loc_pending") or not j["location"]:
            j["location"] = "; ".join(x for k, v in facts.items() if re.search(r"\blocations?\b", k, re.I) for x in v.splitlines())
    elif not j["description"]:
        j["description"] = strip_html(_element(_PAGE_CODE.sub(" ", r.text), r'class="[^"]*\bcms-content\b[^"]*"'))
    if len(j["description"]) < TEASER:
        j["description"] = ""
    elif not any(re.search(pat, _shown(r.text)) for pat in CLOSED_MARKERS):
        j["_link"] = ("LIVE", r.status_code, "")  # it was open a moment ago: no need to ask again


def _phenom_job(page):
    """The job that a Phenom page is about, or {} when it has closed."""
    held = re.search(r"phApp\.ddo\s*=\s*(\{.*?\});\s*phApp\.", page, re.S)
    return ((json.loads(held[1]).get("jobDetail") or {}).get("data") or {}).get("job") or {} if held else {}


def _detail_phenom(j, url):
    about = _phenom_job(get(url, first=PAGE_BYTES).text)
    if about:
        j["description"] = "\n".join(strip_html(about[k]) for k in ("description", "jobRequirements", "experience") if isinstance(about.get(k), str))


def _detail_greenhouse(j, url):
    r = get(url)
    if r.ok:
        j["description"] = strip_html(r.json().get("content", ""))


def _detail_freshteam(j, url):
    r = get(url, first=PAGE_BYTES)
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
    r = get(url, first=PAGE_BYTES)
    rec = _zoho_record(r.text) if r.ok else {}
    if rec:
        j["description"] = with_years(_years(rec.get("Work_Experience")), strip_html(rec.get("Job_Description")))
        j["posted"] = j.get("posted") or parse_date(rec.get("Date_Opened"))
        j["location"] = j["location"] or _join_place(*(rec.get(k) or rec.get(k + "1") for k in ("City", "State", "Country")))


def _detail_darwinbox(j, url):
    r = get(url, headers={"Accept": "application/json"})
    msg = (r.json() or {}).get("message") if r.ok else None
    rows = msg.get("job") if isinstance(msg, dict) else None
    o = rows[0] if isinstance(rows, list) and rows and isinstance(rows[0], dict) else {}
    text = strip_html(o.get("jd") or o.get("job_description") or "")
    if text:
        exp = _years(o.get("experience"))
        j["description"] = with_years(exp, text)


DETAILERS = {"greenhouse": _detail_greenhouse, "freshteam": _detail_freshteam,
             "zohorecruit": _detail_zohorecruit, "darwinbox": _detail_darwinbox,
             "oracle": _detail_oracle, "eightfold": _detail_eightfold, "successfactors": _detail_successfactors, "phenom": _detail_phenom, "careers": _detail_careers}


def _walk_facets(facets, parent=None):
    """Yield (facetParameter, descriptor, id) for every value in Workday's nested facet tree."""
    for f in facets or []:
        param = f.get("facetParameter") or parent
        for v in f.get("values") or []:
            if isinstance(v, dict) and "values" in v:
                yield from _walk_facets([v], v.get("facetParameter") or param)
            elif isinstance(v, dict):
                yield param, as_text(v.get("descriptor")), v.get("id")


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


def fetch_workday(spec, cities_kw, turns=None):
    """Workday: narrow to India with the site's own location facet, then read the whole list. A company with more than
    500 jobs there is searched by role term instead, which takes fewer requests."""
    host, tenant, site = spec.split("|")
    base = f"https://{host}/wday/cxs/{tenant}/{site}"
    turns = turns or WorkdayTurns()

    def ask(facets, term="", page=0, limit=20):
        r = turns.ask(host, lambda: post(f"{base}/jobs", {"appliedFacets": facets, "limit": limit, "offset": page * 20, "searchText": term}))
        if r is None or r.status_code != 200:
            return (429 if r is None else r.status_code), {}
        data = r.json()
        if not isinstance(data.get("jobPostings"), list):
            raise RuntimeError("no job list in the answer")
        return 200, data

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
            if param and fid and "loc" in param.lower() and (any(k in d for k in all_kw) or re.search(r"\bindia\b", d)):  # not "Indiana"
                by_param.setdefault(param, []).append(fid)
        if by_param:
            p = max(by_param, key=lambda k: len(by_param[k]))
            applied = {p: by_param[p]}
    seen, out = set(), []

    def read(term="", page=0):
        """Keeps the new jobs on one page of the list. Returns the site's answer, and whether a next page may follow."""
        status, data = ask(applied, term, page)
        posts = data.get("jobPostings") or []

        def job(j):
            path = j.get("externalPath", "")
            if not path or path in seen:
                return None
            seen.add(path)
            return dict(title=j.get("title", ""), location=j.get("locationsText", ""),
                        url=f"https://{host}/en-US/{site}{path}", apply_url=f"https://{host}/en-US/{site}{path}",
                        posted=parse_date(j.get("postedOn")), description="", source="Workday",
                        wd_detail=f"{base}{path}", _india_only=bool(applied), _loc_pending=bool(applied) and not j.get("locationsText"))  # Accenture's list has no places
        out.extend(_each(posts, job))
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
            try:
                status, _, more = read(term, page)
            except Exception as e:
                return PartOfAList(out, type(e).__name__)
            if status != 200:
                return PartOfAList(out, f"HTTP {status}")
            if not more:
                break
    return out if searches[0][0] == "" else SearchResults(out)


def read_text(j, turns=None):
    """Opens a posting's own page, for a list that came without the texts (or the places)."""
    if j.get("wd_detail"):
        workday_detail(j, turns)
    elif j.get("_sr_ref"):
        r = get(j["_sr_ref"])
        if r.ok:
            secs = (r.json().get("jobAd") or {}).get("sections") or {}
            j["description"] = "\n".join(as_text(v.get("title")) + "\n" + strip_html(v.get("text"))
                                          for k, v in secs.items() if k != "companyDescription" and isinstance(v, dict))
    elif j.get("_detail"):
        kind, url = j["_detail"]
        DETAILERS[kind](j, url)


def fetch_amazon(cities):
    """amazon.jobs ignores its location filters, so search each city name and page through."""
    out, seen, refused = [], set(), None

    def job(j):
        if j.get("id_icims") in seen:
            return None
        seen.add(j.get("id_icims"))
        url = "https://www.amazon.jobs" + j["job_path"]
        return dict(title=j.get("title", ""), location=j.get("normalized_location") or j.get("location", ""),
                    url=url, apply_url=url, posted=parse_date(j.get("posted_date")),
                    description=strip_html(j.get("description")) + "\nBasic qualifications\n"
                    + strip_html(j.get("basic_qualifications")) + "\nPreferred qualifications\n"
                    + strip_html(j.get("preferred_qualifications")),
                    source="Amazon Jobs", campus=bool(j.get("university_job") or j.get("is_intern")),
                    manager=bool(j.get("is_manager")))
    for city in cities:
        offset = 0
        while True:
            r = get("https://www.amazon.jobs/en/search.json",
                    params={"base_query": city, "result_limit": 100, "offset": offset, "sort": "recent"})
            if r.status_code != 200:
                refused = f"HTTP {r.status_code}"
                break
            data = r.json()
            out += _each(data.get("jobs"), job)
            offset += 100
            if offset >= data.get("hits", 0) or offset >= 1000:
                break
    if refused and not out:
        raise RuntimeError(refused)
    return PartOfAList(out, refused) if refused else out


# These feeds list every open job, so a job that was there before and isn't now has closed. (Workday and Amazon are searched
# by keyword instead: a job missing from their results may still be open.)
FULL_FEEDS = {"greenhouse": "Greenhouse", "lever": "Lever", "ashby": "Ashby", "smartrecruiters": "SmartRecruiters", "workable": "Workable",
              "keka": "Keka", "freshteam": "Freshteam", "zohorecruit": "Zoho Recruit", "darwinbox": "Darwinbox", "mynexthire": "MyNextHire",
              "zwayam": "Zwayam", "recruitee": "Recruitee", "gem": "Gem", "oracle": "Oracle", "eightfold": "Eightfold", "successfactors": "SuccessFactors", "phenom": "Phenom",
              "deshaw": "D. E. Shaw careers", "careers": "Company careers site"}
FETCHERS = {"greenhouse": fetch_greenhouse, "lever": fetch_lever, "ashby": fetch_ashby,
            "smartrecruiters": fetch_smartrecruiters, "workable": fetch_workable, "keka": fetch_keka,
            "freshteam": fetch_freshteam, "zohorecruit": fetch_zohorecruit, "darwinbox": fetch_darwinbox,
            "mynexthire": fetch_mynexthire, "zwayam": fetch_zwayam, "recruitee": fetch_recruitee, "gem": fetch_gem,
            "oracle": fetch_oracle, "eightfold": fetch_eightfold, "successfactors": fetch_successfactors, "phenom": fetch_phenom, "deshaw": fetch_deshaw, "careers": fetch_careers}
PROBE_KINDS = ("greenhouse", "lever", "ashby", "smartrecruiters", "workable")  # where a bare name is looked up


# ----------------------------------------------------------------- matching
def own_part(title):
    """The job itself, without the team or place after it: "SDE I Intern, Amazon University Talent Acquisition"."""
    return re.split(r"\s*[,|:(]\s*|\s+[-–—]+\s*|\s*[-–—]+\s+|(?<=[a-z])-(?=[A-Z][a-z])", (title or "").replace("_", " ").strip(), maxsplit=1)[0]


def _other_work(title, is_other):
    """True when a title names other work, unless that is only the team ("Software Engineer Intern, Sales Platform") or
    what the software is for ("Engineering Intern - Gen AI for FP&A Platform")."""
    if not is_other(title):
        return False
    return not any(says_software(job) and not is_other(job) for job in (own_part(title), re.split(r"\s+for\s+", title, maxsplit=1)[0]))


def _as_titled(words):
    """A pattern for role words the way titles have them: "data analyst" is in "Data Analysts" and "Data-Analyst" too."""
    return "(?:" + "|".join(re.escape(w).replace(r"\ ", r"(?:\s+|-)") for w in words) + ")s?"


def match_role(title, roles, excludes):
    t = title.lower().replace("_", " ")
    if _other_work(title, lambda x: any(w in f" {x.lower()} " for w in excludes)):
        return None
    return next((role for role, kws in roles.items() if kws and re.search(r"(?<![a-z])" + _as_titled(kws) + r"(?![a-z])", t)), None)


# "Campus Hiring", but not a building: "Mumbai (I-Think Techno Campus)"
_CAMPUS = "".join(f"(?<!{w} )" for w in ("tech", "techno", "technology", "business", "office", "corporate", "park", "city")) + "campus"
OTHER_TECH = "Other tech roles"  # QA, cloud, security, graduate trainee... only looked for at fresher level
EARLY_TITLE = (r"\b(?:interns?|internships?|trainees?|apprentice\w*|freshers?|graduate|new (?:college )?grads?|campus|entry[- ]level|early[- ](?:careers?|talent)|"
               r"grads|batch (?:of )?20(?:2[4-9]|30)|20(?:2[4-9]|30) batch|university|students?|junior|jr|tech(?:nical)? associate|associate (?:ai|ml|genai|gen ai|sap|it|is|bi)|"
               r"associate (?:software|engineer|developer|data|analyst|technolog|system|product analyst|qa|test|cloud|security|application|machine learning|"
               r"devops|full[- ]?stack|back[- ]?end|front[- ]?end|web|java|python|salesforce|network|database|platform|programmer|embedded|firmware|mobile|infrastructure|"
               r"cyber|information security|technical consultant|solutions? engineer|quality assurance|quality engineer|automation|member of tech|member tech)\w*)\b")
_EARLY_TITLE = re.compile(EARLY_TITLE.replace("|campus|", f"|{_CAMPUS}|") + r"|(?-i:\bGET\b)", re.I)
_NOT_TECH_T = re.compile(
    r"\b(?:sales|marketing|hr|human resources?|(?<!early[ -])talent(?! pool)|recruit\w*|financ\w+|account(?:s|ing|ant|ancy)?|tax\w*|audit|legal|law|procurement|sourcing|purchase|buyer|supply|suppliers?|logistics|shipping|warehouse|stores?|"
    r"mechanical|civil|electrical|chemical|structur\w+|production|manufactur\w*|maintenance|machin\w+|mould\w*|weld\w*|paint\w*|masking|crane|propulsion|hvac|mep|bim|cad|site|field|installation|service engineer|"
    r"quality control|ipqa|nurse|clinical|pharma\w*|medical|bio\w*|lab|hotel|guest|food|kitchen|culinary|housekeeping|front office|customer (?:service|care)|voice process|tele\w*|collections|"
    r"business development|growth|social media|content|graphic|video|animation|3d|2d|artist|cgi|admin\w*|secretar\w*|communications?|public relations?|driver|retail|teach\w*|faculty|professor|curriculum|trainer|"
    r"insurance|underwrit\w*|actuar\w*|compliance|kyc|aml|payroll|event|fashion|merchandis\w*|market research|architecture|urban planner|planning|ca fresher|diploma|iti|homologation|acoustic|solar|oil|gas|people|"
    r"data (?:operator|entry|collect\w+)|computer operator|ad operations|product (?:support|research)|representative|raters?|evaluators?|annotat\w*|transportation specialist|project coordinator|coaching|webinar|sme|subject matter expert|seo|hardware|hw|training(?! engineer)|course|bootcamp|unpaid|volunteers?|fp&a|shareholder|consumer|designer|game design|bms|project management)\b", re.I)
_FAMILY_T = (
    ("AI Engineer", re.compile(r"\b(?:ai|ml|aiml|gen ?ai|agentic|machine learning|deep learning|nlp|llms?|computer vision|image processing|artificial intelligence|generative|fde|forward[- ]deployed)\b", re.I)),
    ("Data Scientist", re.compile(r"\bdata scien", re.I)),
    ("Data Engineer", re.compile(r"\bdata eng\w+|\b(?:etl|database|data platform|big data|data warehouse|data steward)\b", re.I)),
    ("Data / Product Analyst", re.compile(r"\b(?:data(?! cent(?:er|re))|analytics|business analy\w+|bi|power bi|reporting|insights|product (?:management|operations|analy\w+|intern|trainee|specialist))\b", re.I)),
    ("Software Engineer", re.compile(r"\b(?:software|developer|programm(?:er|ing)|sde|swe|full[- ]?stack|back[- ]?end|front[- ]?end|web|android|ios|mobile app\w*|python|java|javascript|dot ?net|react|node|angular|php|shopify|flutter|golang|salesforce|power platform|abap|(?:pl/?)?sql|"
                                     r"computer scientist|systems? development engineer|member (?:of )?technical staff|applications? develop\w+)\b|\.net\b", re.I)),
    (OTHER_TECH, re.compile(r"\b(?:qa|sdet\d?|quality (?:assurance|analyst)|software test\w*|test(?:ing)? (?:engineer|analyst|automation|associate)|automation (?:engineer|test\w*)|dev[- ]?ops|sre|site reliability|cloud|cyber\w*|"
                            r"security (?:engineer|analyst|research\w*|consultant|platform)|soc analyst|noc engineer|embedded|firmware|vlsi|network engineer|it (?:intern|apprentice|development|trainee)|tech(?:nology)? consulting|technology (?:intern|apprentice|analyst|trainee)|"
                            r"(?:intern|apprentice|trainee)\W+(?:it|technology)|robotics|research engineer\w*)\b", re.I)))
_OPEN_T = re.compile(r"\b(?:engineer\w*|technolog\w+|technical|it|r&d|research|consultant|analyst|programmes?|programs?|interns?|internships?|trainees?|campus|freshers?|graduate|systems?|solutions?|platform|applications?)\b|(?-i:\bGET\b)", re.I)
_SOFTWARE = re.compile(r"\b(?:computer science|software|programming|coding|python|java(?:script)?|sql|html|react|node|cloud|aws|azure|apis?|databases?|data structures|algorithms|machine learning|web|linux|git|scripting|information technology)\b|c\+\+|\.net\b", re.I)
_SOFTWARE_TOO = re.compile(r"\b(?:typescript|mysql|postgres\w*|mongodb|nosql|angular|data science|data engineering|application develop\w+|rpa|devops|micro-?services|full[- ]?stack|front[- ]?end|back[- ]?end|"
                           r"docker|kubernetes|sdlc|debugging|operating systems?)\b", re.I)
_ELECTRONICS = re.compile(r"\b(?:rf|microwave|antennas?|pcbs?|circuits?|analog|schematics?|oscilloscopes?|verilog|vlsi)\b", re.I)
_HARDWARE = re.compile(r"\b(?:mechanical|civil|electrical|chemical|autocad|solidworks|hvac|plc|welding|machining|assembly line|shop ?floor|production line|tooling|casting|gd&t|hydraulics?|pneumatics?)\b", re.I)


# "Gen AI Designer", "Creative Developer Trainee", "Intern - Strategy & Insights" (a marketing job)
_CREATIVE = re.compile(r"\b(?:photoshop|illustrator|indesign|figma|canva|midjourney|graphic design\w*|visual design\w*|typography|interaction design\w*|motion graphics|animation|video editing|art direction|"
                       r"social media|influencers?|branding|brand (?:campaigns?|guidelines|voice|marketing)|campaigns?|copywriting|content (?:creation|calendar)|seo|public relations|retouch\w*|image editing|fashion)\b", re.I)
_DATA_WORK = re.compile(r"\b(?:excel|power ?bi|tableau|dashboards?|analytics|data analysis|statistic\w*|metrics|kpis?|user stories|roadmaps?|product manage\w+|wireframes?|jira|use cases|agile|scrum|"
                        r"test (?:cases?|plans?)|selenium|automat(?:ion|ed)|bugs?|defects?|sdlc|stlc|quality assurance|prototypes?|llms?|ai tools?)\b", re.I)
_MACHINES_T = re.compile(r"\b(?:automation|robotics|test(?:ing)? (?:engineer|analyst|associate|trainee)|quality (?:engineer|analyst|assurance))\b", re.I)  # with software, or in a factory
_FACTORY = re.compile(r"\b(?:manufacturing|plant|factory|equipment|machinery|hardware|sensors?|sub-?systems|instrumentation|drones?|uavs?|suppliers?|materials?|batch(?:es)? of|iso 9001|as9100)\b", re.I)
_TESTING = re.compile(r"\b(?:test(?:ing|ers?|ed|s)?|bugs?|defects?|selenium|sdlc|stlc)\b", re.I)
_PLAINLY_TECH_T = re.compile(r"\b(?:software|developer|programm(?:er|ing)|sde|swe|sdet|full[- ]?stack|back[- ]?end|front[- ]?end|ai|ml|aiml|gen ?ai|agentic|machine learning|deep learning|nlp|llms?|"
                             r"data (?:scien\w+|eng\w+|analy\w+|platform)|analytics|power bi|business (?:intelligence|analy\w+)|product analy\w+|cloud|devops|cyber\w*|security|embedded|firmware|network engineer|"
                             r"sql|java|python|web|android|ios|salesforce|sap|automation|software test\w*|etl|database)\b|\.net\b", re.I)


def _terms(rx, text):
    return {m.group(0).lower() for m in rx.finditer(text or "")}


def about_software(text, enough=3):
    """True when a posting's text is plainly about software or data, for titles that don't say ("Graduate Engineer Trainee")."""
    soft = {w.rstrip("s") for rx in (_SOFTWARE, _SOFTWARE_TOO) for w in _terms(rx, text)}  # "database" and "databases" are one word
    return len(soft) >= enough and len(soft) > 2 * len(_terms(_HARDWARE, text) | _terms(_ELECTRONICS, text))


def other_work(title, text):
    """True when a posting's whole text shows another kind of work than its title promises: design and marketing with "AI"
    or "Insights" in the title, a "Quality Analyst" and "Data Management" job that never mentions software or data, or
    "Automation" that is about machines."""
    title, soft, hard = (title or "").replace("_", " "), _terms(_SOFTWARE, text), _terms(_HARDWARE, text)
    if len(_terms(_CREATIVE, text)) >= len(soft) + 3:
        return True
    if _MACHINES_T.search(title) and tech_family(title) in (None, OTHER_TECH) and (  # an "Automation Engineer" who looks after assembly lines
            len(hard) >= 3 and len(hard) > len(soft) or len(soft) < 2 and len(hard | _terms(_FACTORY, text)) >= 2):
        return True
    if soft or len(text or "") < 600 or _PLAINLY_TECH_T.search(title):
        return False
    if re.search(r"\b(?:quality|qa)\b", title, re.I):  # checking calls and chats, or machine parts
        return len(_terms(_TESTING, text)) < 2
    return not _DATA_WORK.search(text)


def tech_family(title):
    """The role family that a title's own words name, or None."""
    return next((family for family, rx in _FAMILY_T if rx.search((title or "").replace("_", " "))), None)


def office_work(title, excludes=()):
    """True when a title names work outside software and data: sales, accounts, mechanical..."""
    return _other_work((title or "").replace("_", " "), lambda x: _NOT_TECH_T.search(x) or any(w in f" {x.lower()} " for w in excludes))


def coming_years(text):
    """The years in a text whose graduates are still studying: from July on, next year's."""
    now = today()
    first = now.year + (now.month > 6)
    return [int(y) for y in re.findall(r"(?<!\d)20[2-4]\d(?!\d)", text or "") if first <= int(y) <= first + 2]


def fresher_role(title, excludes=()):
    """The role family of a fresher role whose title the role words miss ("Software Engineering Intern"), "?" when only
    its text can tell ("Graduate Engineer Trainee"), or None."""
    t = (title or "").replace("_", " ")
    if office_work(t, excludes):
        return None
    family = tech_family(t)
    if _EARLY_TITLE.search(t) or _LEVEL1_T.search(t) or coming_years(t):  # ... "Cloud Engineer I", "Technology Consulting - Associate - 2027"; "Systems Engineer I" can be any work
        return family or ("?" if _OPEN_T.search(t) else None)
    return "?" if family and _ASSOC_T.search(t) else None  # "Associate, Data Operations" can be software or office work


_BANKS = re.compile(r"goldman sachs|morgan stanley|jp ?morgan|j\.p\. morgan|bank of america|\bciti\b|barclays|deutsche bank|\bubs\b|nomura|bnp paribas|blackrock|state street|wells fargo", re.I)


def says_software(title):
    """False for titles such as "Associate Engineer" or "Product Developer" that could be any kind of engineering."""
    return bool(tech_family(re.sub(r"\bproduct develop\w+", "", title or "", flags=re.I)) or re.search(r"\b(?:applied|decision) scien(?:ces?|tists?)\b", title or "", re.I))


def bank_associate(job):
    """At investment banks an Associate has about three years behind them; the entry level is Analyst."""
    if job.get("fit") != "Apply" or job.get("exp_text") != "not stated" or "new-grad" in job.get("why", ""):
        return False
    return bool(_BANKS.search(job.get("company") or "") and re.search(r"\bassociate\b", job["title"], re.I) and not _LEARNER_T.search(job["title"]))


# the same names abroad: Hyderabad in Pakistan, the Delhis of New York, Louisiana, California, Iowa and Ontario, BLR for Belarus,
# the NCR around Manila, Boston's Financial District, and small towns in America
_ABROAD = re.compile(r"\bminsk\b.*\bblr\b|\bhyderabad\W+(?:sindh|pakistan|pk)\b|\bdelhi,\s*(?:new york|ny|louisiana|la|california|ca|iowa|ia|ontario|on)\b|\bca-delhi\b|"
                     r"\bncr\W+(?:philippines|ph|manila|makati|taguig|quezon|pasig|wgc|wcc|qc)\b|\bphl?\W+ncr\b|\b(?:philippines|manila|makati|taguig|quezon|pasig|mandaluyong|muntinlupa)\b.*\bncr\b|"
                     r"\bfinancial district\b|\bmadras\W+(?:or|oregon)\b|\bwhitefield\W+(?:nh|new hampshire|me|maine)\b|\bmalad city\b|\bgolconda\W+(?:il|ill?inois|nv|nevada)\b")
# The states with their big cities. A state alone ("Karnataka, India") counts when one of your cities is in it, and a place
# that names another of these cities isn't one of yours.
_STATES = {"karnataka": "bengaluru bangalore mysuru mysore mangaluru mangalore hubballi hubli belagavi belgaum tumkur udupi", "telangana": "hyderabad warangal", "telengana": "hyderabad",
           "tamil nadu": "chennai coimbatore madurai trichy tiruchirappalli salem vellore hosur tiruppur erode", "tamilnadu": "chennai coimbatore madurai",
           "maharashtra": "mumbai pune nagpur nashik nasik kolhapur sambhajinagar aurangabad", "haryana": "gurugram gurgaon faridabad panipat sonipat rohtak jhajjar",
           "uttar pradesh": "noida ghaziabad lucknow kanpur agra varanasi meerut", "delhi": "delhi", "kerala": "kochi cochin trivandrum thiruvananthapuram kozhikode calicut thrissur kottayam",
           "west bengal": "kolkata howrah durgapur siliguri", "gujarat": "ahmedabad vadodara baroda surat rajkot gandhinagar sanand", "rajasthan": "jaipur jodhpur udaipur kota",
           "andhra pradesh": "visakhapatnam vizag vijayawada tirupati guntur nellore", "odisha": "bhubaneswar cuttack", "madhya pradesh": "indore bhopal gwalior jabalpur",
           "punjab": "mohali chandigarh ludhiana amritsar jalandhar", "assam": "guwahati", "bihar": "patna", "chhattisgarh": "raipur", "goa": "panaji", "himachal pradesh": "shimla",
           "jharkhand": "ranchi jamshedpur", "uttarakhand": "dehradun haridwar", "puducherry": "pondicherry", "dadra": "silvassa",
           **dict.fromkeys(("arunachal pradesh", "jammu", "manipur", "meghalaya", "mizoram", "nagaland", "sikkim", "tripura"), "")}
_STATE_CODES = {"ka": "karnataka", "tg": "telangana", "ts": "telangana", "tn": "tamil nadu", "mh": "maharashtra", "hr": "haryana", "up": "uttar pradesh", "dl": "delhi", "kl": "kerala", "wb": "west bengal",
                "gj": "gujarat", "rj": "rajasthan", "ap": "andhra pradesh", "or": "odisha", "od": "odisha", "mp": "madhya pradesh", "pb": "punjab", "ch": "punjab", "as": "assam", "br": "bihar",
                "ct": "chhattisgarh", "cg": "chhattisgarh", "ga": "goa", "hp": "himachal pradesh", "jk": "jammu", "jh": "jharkhand", "uk": "uttarakhand", "ut": "uttarakhand", "ul": "uttarakhand", "py": "puducherry"}
_IN_AMERICA = set("al ak az ar ca co de fl hi id il ia ks ky la me md ma mi mn ms mo mt ne nv nh nj nm ny nc nd oh ok pa ri sc sd tx vt va wa wv wi wy dc us usa".split())  # state codes that aren't India's too
# how a place in India can say its city without naming it: a PIN code ("Haryana, IN, 122002"), or a few letters ("IND CHNN 32", "BOM V")
_SHORT = {word: re.compile(rf"(?<![a-z\d])(?:{rx})(?![a-z\d])") for word, rx in {
    "bengaluru": r"56[02]\d{3}|blr|bngl|bng", "hyderabad": r"50[01]\d{3}|hyd", "chennai": r"60[0-3]\d{3}|maa|chnn?", "mumbai": r"400\d{3}|421\d{3}|bom|mum", "pune": r"41[12]\d{3}|4105\d\d|pnq|pun",
    "noida": r"2013\d\d|noid?", "ghaziabad": r"2010\d\d", "gurugram": r"122\d{3}|gur|ggn", "faridabad": r"121\d{3}", "new delhi": r"110\d{3}|del", "coimbatore": r"641[0-4]\d\d|cjb|cmb"}.items()}
_MISSPELLED = ("bengaluru", "bangalore", "hyderabad", "secunderabad", "chennai", "mumbai", "gurugram", "gurgaon", "ghaziabad", "faridabad", "coimbatore")  # often: "Hyedrabad", "Bangalor"
_A_PIN = re.compile(r"(?<!\d)[1-8]\d{5}(?!\d)")
_SAYS_INDIA = re.compile(r"(?<![a-z])(?:india|(?<!pol\. )(?<!pol\.)(?<!pol )ind(?!\.? ?(?:pk|park|estate|complex|layout|area|zone)\b))(?![a-z])")  # not "Pol. Ind." or "Ind Park": industrial
# words of a place that name no city, and what the name of an office looks like: "Support Office India", "IN - TDC 1 (IN110)"
_NAMES_NOTHING = re.compile(r"(?<![a-z])(?:india|ind|in|pan|all|across|over|anywhere|multiple|various|several|any|other|locations?|cities|city|offices?|wide|asia|apac|global|worldwide|international|and|or|na|n/a|"
                      r"hybrid|on-?site|remote|wfh|work|working|job|role|from|home|based|virtual|not|specific|stated|default|head|main|corporate|registered|support|headquarters?|hq|field|"
                      + "|".join(_STATES) + r")(?![a-z])|[\W_]+")
_AN_OFFICE = re.compile(r"\d|(?<![a-z])(?:offices?|tower|twr|park|campus|building|bldg|block|floor|hub|cent(?:er|re))(?![a-z])")
NO_CITY, REMOTE = "India (city not stated)", "Remote (India)"


@functools.lru_cache(200)
def _any_of(words):
    return re.compile(r"(?<![^\W\d_])(?:" + "|".join(map(re.escape, words)) + r")(?![^\W\d_])")  # no letter before or after: not the Thane in "Kağıthane"


def match_cities(loc, cities_kw):
    l = re.sub(r"\bnag[ae]r haveli\b", " ", (loc or "").lower())  # not Haveli in Pune
    if not re.search("india|telangana", l):
        l = _ABROAD.sub(" ", l)
    return [c for c, kws in cities_kw.items() if kws and _any_of(tuple(k.lower() for k in kws)).search(l)]


def where_label(loc, cities_kw, cfg, india=False):
    """Returns (cities matched, label) or ([], None) when the job is not in a wanted place. `india`: its list says that the job is in India."""
    hit = match_cities(loc, cities_kw)
    if hit:
        return hit, ", ".join(hit)
    plain = "".join(c for c in unicodedata.normalize("NFKD", loc or "") if not unicodedata.combining(c)).strip()  # "Telangāna"
    plain = re.sub(r"(?i)\bwest india (?:docks?|quay)\b", " ", plain)  # in London
    l = re.sub(r"\([^)]*\)", " ", plain.lower()).strip() or plain.lower()  # "Telangana (Sandoz)"
    if re.fullmatch(r"\d+ locations?", l):  # its own page says where
        return [], None
    parts = [re.sub(r"^ind?-(?=[a-z]{2}$)", "", p.strip()) for p in re.split(r"[,;|()]|\s-\s", l) if p.strip()]  # "IN-TS" is Telangana
    states = [s for s in _STATES if _any_of((s,)).search(l)] + [_STATE_CODES[p] for p in parts if p in _STATE_CODES]
    # "Remote, IN" may be Indiana, and "IN, KY, OH" is. A small "in" is the country code of SmartRecruiters
    says = bool(_SAYS_INDIA.search(plain.lower()) or l in _STATES or "in" in parts and not _IN_AMERICA & set(parts) and (
        states or any(map(_A_PIN.fullmatch, parts)) or re.search(r"(?:^|[,|;]\s*)in$", plain) or all(len(p) == 2 for p in parts)))
    if not (says or india):
        return [], None
    left = _NAMES_NOTHING.sub(" ", " , ".join(p for p in parts if p not in _STATE_CODES)).strip()
    if re.search(r"remote|anywhere|work (?:from|at) home|virtual|\bwfh\b|\bhome[- ]based\b", plain.lower()) and (says or not left):
        return ([], REMOTE) if cfg.get("accept_remote_india", True) else ([], None)
    mine = {k.lower() for kws in cities_kw.values() for k in kws}
    if (states and not any(c in mine for s in states for c in _STATES[s].split())) or _any_of(tuple(sorted({c for cs in _STATES.values() for c in cs.split()} - mine))).search(l):
        return [], None  # another part of India
    meant = [word for word, rx in _SHORT.items() if rx.search(l)] or [
        m for w in re.findall(r"[a-z]{6,}", l) for m in _MISSPELLED if m[0] == w[0] and difflib.SequenceMatcher(None, w, m).ratio() > 0.85]  # (not Faizabad)
    hit = list(dict.fromkeys(c for word in meant for c in match_cities(word, cities_kw)))
    if hit:
        return hit, ", ".join(hit)
    no_name = not left or all(len(p) == 2 for p in parts) or re.search(r"(?:^|[;|])\s*(?:pan |all |across )?india\s*(?:$|[;|])", l)  # "IN; GB; PL", "India; United Kingdom"
    if cfg.get("accept_india_unspecified", True) and (no_name or not states and (india or "india" in l) and _AN_OFFICE.search(_A_PIN.sub(" ", l))):  # ("IND 3" can be Indianapolis)
        return [], NO_CITY
    return [], None


def places(cities_kw, cfg):
    """where_label() that remembers the places it has seen: thousands of jobs share a few hundred."""
    known = functools.lru_cache(20_000)(lambda loc, india: where_label(loc, cities_kw, cfg, india))

    def look(loc, india=False):
        hit, label = known(loc or "", bool(india))
        return list(hit), label
    return look


_SITS_IN = re.compile(r"(?im)^\W*(?:\w+ )?locations?(?: ?\(s\))?[\s:*|–—-]+([^\n]{2,60})|\blocations?(?: is| of (?:the )?(?:job|role|work))?\s*[:–—-]+\s*([^\n]{2,60})|"
                      r"\b(?:based|located|team|group|engineers|offices?|site|cent(?:er|re)(?: of excellence)?) (?:out of|in|at) ([^\n.;]{2,40})|"
                      r"\b(?:our|the|in|at) ([^\n.;]{3,30}) (?:offices?|hub|campus|cent(?:er|re))\b")


def city_it_names(title, text, cities_kw):
    """The cities that a posting gives in its own words, for when its place names none: "QA Engineer - Chennai", "Location: Pune",
    "join our team in Mumbai"."""
    return match_cities(title, cities_kw) or match_cities(" ; ".join("".join(x) for x in _SITS_IN.findall(text or "")), cities_kw)


# ----------------------------------------------------------------- can you apply? (checked against your profile)
VERDICTS = ["Apply", "Stretch", "Maybe", "Not eligible"]
DEFAULT_PROFILE = {"degree_level": "bachelor", "graduation_year": 2026, "experience_years": 0}
GRADUATION_YEARS = (1980, 2040)  # the first and the last a profile can have
_NUMW = {"one": 1, "two": 2, "three": 3, "four": 4, "five": 5, "six": 6, "seven": 7, "eight": 8, "nine": 9, "ten": 10,
         "eleven": 11, "twelve": 12, "fifteen": 15}
_N = r"\b(\d{1,2}(?:\.\d)?|" + "|".join(_NUMW) + r")"
YEARS_RX = re.compile(
    _N + r"\s*(?:\(\s*\d{1,2}\s*\)\s*)?(\+|plus|or more|or above|and above)?\s*(?:(?:-|–|—|to)\s*" + _N +
    r"\s*\+?\s*)?(?:years?|yrs?)(?![a-z])", re.I)
MONTHS_RX = re.compile(_N + r"\s*\+?\s*(?:(?:-|–|—|to)\s*" + _N + r"\s*\+?\s*)?months?(?![a-z])", re.I)
# Postings come with tabs, web-style fixed spaces and long runs of spaces. The same words must give the same verdict, and
# a run of thousands of spaces would make the patterns below crawl.
_GAPS = re.compile(r"[^\S\n]{2,}|[^\S\n ]")
_UNSEEN = re.compile("[\u00ad\u200b-\u200f\u2060\ufeff]")
_FIG = r"(\d{1,2}(?:\.\d)?(?: ?\+| ?(?:-|–|—|to) ?\d{1,2}(?:\.\d)? ?\+?)?)(?![\d.%]| ?(?:\+|-|–|—|to\b|years?|yrs?|months?|/|x\b))"
# other ways to write years, and the wording that the patterns below know
_SAME = [(re.compile(rx, re.I), to) for rx, to in (
    (r"\byoe\b", "years of experience"),  # "3+ YOE"
    (r"\bmin(?:imum)?\b\.?[\s:–-]*(\d{1,2})\s*(?:years?|yrs?)?\s*(?:to|and|&|,|–|-)\s*max(?:imum)?\b\.?[\s:–-]*(\d{1,2})\s*(?:years?|yrs?)", r"\1-\2 years"),  # "Minimum 2 years to maximum 3 years"
    (r"(?<![\w-])(\d{1,2}|" + "|".join(_NUMW) + r")[- ]plus(?=[- ](?:years?|yrs?)\b)", r"\1+"),  # "three-plus years"
    (r"\b(?:an? )?couple (?:of )?(?:years|yrs)\b", "2 years"),
    (r"\ba year(?=(?:['’]s)? (?:of )?(?:[\w-]+ ){0,3}experience\b)", "1 year"),  # "a year of experience"
    (r"\b(?:(?:no\.?|number|total) of )?(?:years|yrs) of (?:[\w-]+ ){0,2}experience(?: (?:required|needed))? ?[:–-] ?" + _FIG, r"Experience: \1 years"),  # "Years of experience: 2+"
    (r"\b(?:experience|exp)\.?(?: (?:required|needed|range|level))? ?\(?(?:in )?(?:years|yrs)\)? ?[:–-] ?" + _FIG, r"Experience: \1 years"),  # "Experience (in years): 3"
    (r"(?m:^)([^\w\n]*(?:(?:total|work|relevant|minimum|required) )?(?:experience|exp)\.?(?: (?:required|needed|range|level))? ?[:–-] ?)" + _FIG + r"(?=[^\w\n]*(?m:$)| ?[|,;)])", r"\1\2 years"))]  # "Experience: 2-4"


def _same_words(text):
    """A posting's text with even spacing and one way of writing years, so that the patterns see what a reader sees."""
    text = _GAPS.sub(" ", _UNSEEN.sub("", (text or "")[:200000]).replace("**", ""))[:60000]  # a real posting has under 20,000 characters
    for rx, to in _SAME:
        text = rx.sub(to, text)
    return text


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
                     r"years of experience(?: required)?|qualifications?|education(?:al qualifications?)?|degree)\s*[:\-–]", re.I)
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


# headings in freer words, always with a colon. "Requirements to be successful in this role:" ends an "About us" part
_ROLE_HEAD = re.compile(r"^(?!.*\b(?:offer|expect from|benefits?|perks|for you|for the candidate|privacy|get|recruitment)\b).{0,60}\b(?:requir\w+|qualif\w+|skills?|experience|eligib\w+|role|responsib\w+|duties|must|need to see|looking for|"
                        r"you(?:(?:'|’)ll| will)? (?:do|be doing|need|bring|have|are))\b.{0,50}:$", re.I)
_PLUS_HEAD = re.compile(r"^[\W_]*(?:the preferred\b|preferred (?:qualifications?|skills?|experience)\b|desirable skill|it(?:'|’)?s a plus if|(?:some )?other highly valued skills).{0,50}:$", re.I)

# ends a "Preferred skill sets:" part. PwC: "Years of experience required:", with the years on the next line
_MUST_HEAD = re.compile(r"^(?!.*\b(?:not|prefer\w*|plus|nice|good to have|optional|desir\w+|advantage\w*|bonus)\b).{0,50}\b(?:required|requirements?|mandatory|must[- ]haves?|minimum|(?:years|yrs) of (?:\w+ )?experience|eligib\w+)\b.{0,40}:$", re.I)


def _turn(s, mode):
    """The part of a posting that a line begins ('req', 'pref' or 'other'), or None when it isn't a heading. `mode`: the part so far."""
    back = _ROLE_HEAD if mode == "other" else _MUST_HEAD if mode == "pref" else None
    return _heading(s) or ("pref" if _PLUS_HEAD.match(s) else "req" if back and back.match(s) else None)


_SENT_SPLIT = re.compile(r"(?<=[.!?;])\s+(?=[A-Z0-9(])|\s+(?=(?:(?:Years of experience|Experience) required|Education(?:al)? qualifications?)\s*:)|(?<=[a-z]{2}\.)(?=[A-Z0-9])|\s*[•·▪●◦➢➤►✓✔]\s*")
_ABBREV_END = re.compile(r"(?:\b(?:e\.g|i\.e|etc|vs|incl|approx|no|sr|jr|min|max|[A-Za-z])\.|\b[A-Z][a-z]?\.[A-Z]?[a-z]*\.?)$")


def _sentences(line):
    """Split a long line into sentences and inline bullets, without breaking 'e.g.', 'Ph.D.' or 'B.Tech.'"""
    out = []
    for piece in _SENT_SPLIT.split(line):
        piece = piece.strip()
        if not piece:
            continue
        if out and _ABBREV_END.search(out[-1][-60:]):
            out[-1] += " " + piece
        else:
            out.append(piece)
    return out


_PHD = re.compile(r"\b(?:ph\.?\s?d\.?|doctorate|doctoral)(?![a-z])", re.I)
_MASTER = re.compile(r"(?:(?<!scrum )\bmaster(?:'|’|´)s\b|(?<!scrum )\bmasters\b(?!\s+data)|\bmaster\s+(?:of|degree|in|program\w*)\b|\bm\.?\s?tech\b|\bm\.\s?sc\b|\bmsc\b|\bm\.?\s?stat\b|\bmca\b|\bmba\b|\bpgdm\b|"
                     r"\bpost[- ]?graduat\w*|\badvanced degree|(?<!under)(?<!under-)\bgraduate degree|\bgraduate studies)", re.I)
_AFTER_A = r"(?:(?<=\ba )|(?<=\ban )|(?<=ing )|(?<=\bor )|(?<=[,:(/] ))"  # "pursuing a B.S." at the end of a clause
_MASTER_CS = re.compile(r"\b(?<!D\.)(?:M\.S\.?|MS|M\.E\.?|ME)(?=\s*(?:/|\bin\b|\bdegree|\bor\s+Ph|,\s*(?:or\s+)?Ph|\())|(?<=/)\s?(?:MS|ME|M\.S\.?)\b|" +
                        r"(?=M)" + _AFTER_A + r"(?:M\.S\.?|MS|M\.E\.?|ME)\s*$")
_BACH = re.compile(r"(?:\bbachelor(?:'|’|´)?s?\b|\bundergrad\w*|\bb\.?\s?tech\b|\bb\.\s?sc\b|\bbsc\b|\bbca\b|\bb\.\s?com\b|\bbba\b|"
                   r"\bany graduate\b|\bengineering (?:degree|students?|graduates?)\b|\bdegree or (?:a )?post[- ]?graduat|(?<!post )(?<!post-)(?<!under )(?<!under-)\bgraduates?\s*(?:/|,|&|\bor\b|\band\b)\s*(?:a )?(?:post[- ]?graduat|master)|(?<!post )(?<!post-)\bgraduate (?:in|with|from)\b|"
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
# in India a "graduate degree" is a Bachelor's; in the US it's a Master's
_GRADUATE_DEGREE = re.compile(r"(?<!post )(?<!post-)\bgraduate degree\b", re.I)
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


_ENDS_IN_BACHELOR = re.compile(r"\b(?:bachelor(?:'|’|´)?s?|undergraduate|graduate|diploma|b\.?\s?tech|b\.?\s?sc|b\.?s|b\.?e|bca)\.?(?: degree)?\s*$", re.I)


def _clauses(line):
    """Split alternatives such as "Bachelor's with 5+ years, or Master's with 3+ years" into separate clauses,
    but keep short lists like "MS or PhD" and "Bachelor's or Master's degree" together."""
    out = []
    for part in _SPLIT_HARD.split(line):
        last = 0
        for m in _OR_DEGREE.finditer(part):
            before = part[last:m.start()]
            if len(before.split()) >= 3 and not (_ENDS_IN_BACHELOR.search(before) and not YEARS_RX.search(before)):
                out.append(part[last:m.start()])
                last = m.end()
        out.append(part[last:])
    return out
_SENIOR_T = re.compile(r"\b(?:senior|sr|lead|leader|(?<!technical )staff|smts|lmts|pmts|principal|manager|mgr|director|head|vp|avp|svp|evp|vice president|architect|"
                       r"chief|distinguished|fellow)\b|\b(?:III|IV|V)\b|(?<![\w-])(?:3|4|5)$|\bL[5-9]\b", re.I)
_LEVEL2_T = re.compile(r"\bII\b|(?<![\w-])2(?:$|\s*[,(-])")
_EARLY_T = re.compile(r"\b(?:intern|interns|internship|trainee|apprentice\w*|fresher|freshers|graduate|grads?|new grad|batch (?:of )?20(?:2[4-9]|30)|20(?:2[4-9]|30) batch|" + _CAMPUS + r"|"
                      r"entry[- ]level|junior|jr|early[- ]careers?|university|student|co-?op|summer analyst)\b", re.I)
# "Software Developer, 2027 Leadership Development Program": a yearly intake, usually for that year's graduates
_INTAKE_T = re.compile(r"(?=.*\b(20(?:2[4-9]|30))\b).*\b(?:development|leadership|rotation\w*|talent|career|technology|engineering|analyst) program(?:me)?\b"
                       r"(?! (?:manage\w+|lead|director|coordinator|analyst)\b)", re.I)
_LEVEL1_T = re.compile(r"(?<=[A-Za-z] )I\b(?=\s*(?:$|[,(\-–]))|(?<![\w.-])1(?=\s*(?:$|[,(\-–]))|\((?:I|1)\)|"
                       r"(?i:engineer|developer|scientist|programmer)\s?[-–]\s?(?:I|1)\b(?!\s?[-–/&]\s?(?:I|\d))")
_ASSOC_T = re.compile(r"\bassoc(?:iate)?\b(?!\.?\s+(?:director|manager|principal|vice|vp|partner|architect|lead|(?:dir|mgr|prin)\b))", re.I)
_EARLY_D = re.compile(r"\b(?:freshers?|(?:fresh|recent|new) (?:(?:college|university|engineering|b\.?tech|computer science|cs) )?grad(?:uate)?s?|not yet graduated|entry[- ]level(?! (?:proficien\w+|knowledge|understanding|skills?|familiarity|expertise|certificat\w+|experience (?:with|using))\b)|early[- ]career|"
                      r"no (?:(?:prior|previous|work|professional|industry|relevant) ){0,2}experience (?:is )?(?:required|needed|necessary|mandatory)|"
                      r"(?:(?<![\s\S])|(?<=\n)|(?<=[.;:!(•*–-] ))(?:(?:prior|previous|work|professional|any) ){0,2}experience (?:is )?not (?:required|needed|necessary|mandatory)|"
                      r"without (?:(?:any|prior|previous|work|professional) ){0,2}experience (?:can|may|are|is|will|should|welcome)|"
                      r"campus (?:hire|hiring|recruitment|drive)|final[- ]year (?:[\w./&-]+ ){0,4}students?|students? in (?:their |the )?final year|currently (?:pursuing|enrolled)|students? graduating|university graduates?)\b", re.I)
# blurbs that mention freshers without hiring them, and skill tables ("Power BI - Entry Level (1-3 Years)")
_BLURB = re.compile(r"\bfrom entry[- ]level\b|\bfrom (?:(?:new|recent|fresh) (?:college )?grad(?:uate)?s|freshers) to (?:[\w-]+ ){0,2}(?:experts?|veterans?|leaders?|professionals?|specialists?|PhDs?|executives?)\b|\bmillions of\b|\b(?:every|all|any) (?:career )?(?:levels?|stages?)\b|\bGPA\b|\bentry[- ]level\s*\(\s*\d|"
                    r"\b(?:intermediate|advanced|expert)\s*\(\s*\d|\bmentor(?:ing)?\b", re.I)


_SLOGAN = re.compile(r"\bwhether you[^.!?]*$", re.I)  # "Whether you're changing career, a student exploring your first opportunity, or a recent graduate, ..."
_INVITES = re.compile(r"\b(?:freshers?\b[^.\n]{0,90}?|(?:recent|fresh|new) (?:\w+ )?grad(?:uate)?s?\b[^.\n]{0,150}?)\b(?:encouraged|welcomed?|eligible|(?:can|may|could) (?:also )?apply|considered|invited|preferred)\b|"
                      r"\bopen (?:to|for) (?:all )?freshers?\b|\bfreshers? only\b|\bonly freshers?\b|\b(?:welcom|accept)\w* freshers?\b", re.I)


# "Guide entry-level developers", "lead a team of freshers": that takes someone experienced. ("We train freshers" is an offer.)
_TEACHES = re.compile(r"(?P<we>\bwe(?:'ll|'re)?\b(?: \w+){0,3} )?\b(?:(?:guid(?:e|es|ing)|coach(?:es|ing)?|train(?:s|ing)?|supervis(?:e|es|ing)|manag(?:e|es|ing)|onboard(?:s|ing)?|teach(?:es|ing)?|groom(?:s|ing)?|"
                      r"(?:guidance|direction|training|support) to) |lead(?:s|ing)? (?=(?:an? |the |our )?(?:\w+ )?(?:team|group|batch)))"
                      r"(?:(?:the|an?|our|your|new|other|and|or|/|&|small|young|juniors?|interns?|trainees?|students|less experienced|(?:teams?|groups?|batch(?:es)?) of),? ){0,5}$", re.I)


def _early_wording(desc, words=_EARLY_D):
    """The first place where a posting itself says it takes freshers, or None. `words=_INVITES`: only a plain invitation."""
    for m in words.finditer(desc):
        line = desc[desc.rfind("\n", 0, m.start()) + 1:].split("\n", 1)[0]
        at = m.start() - (desc.rfind("\n", 0, m.start()) + 1)
        teaches = _TEACHES.search(line[max(0, at - 110):at])
        if not _BLURB.search(line[max(0, at - 110):at + 80]) and not (teaches and not teaches["we"]) and not _SLOGAN.search(line[:at]) and "whether you" not in line[at:at + 80].lower():
            return m
    return None


_BATCH_KW = re.compile(r"batch|graduat\w*|pass(?:ing|ed)?[- ]?outs?|class of|year of passing|\byop\b|completion of", re.I)
_WILL_PREFER = re.compile(r"(?:(?!\b(?:with|having|who|and)\b)[^,;]){0,60}?\b(?:(?:will|would|shall|may) be|are|is|get|given|have)\s+(?:\w+\s+)?(?:prefer(?:red|ence)|an? (?:added )?advantage)\b", re.I)
_LATER = re.compile(r"\b20\d\d\W{0,3}(?:\w+\W+){0,3}?(?:or later|onwards?|and after|or after|and beyond|& after|or above)\b", re.I)  # after a year: not "2026 batch, CGPA of 7 or above"


def _num(s):
    s = (s or "").lower()
    return float(_NUMW[s]) if s in _NUMW else float(s)


_NOT_EXP_CLAUSE = re.compile(r"\b(?:bond|service agreement|agreement|contract|commitment|lock[- ]in|tenure|duration|notice period|"
                             r"probation|stipend|internship period|training period|age|aged|age limit|gap|warranty)\b", re.I)


_AT_MOST = re.compile(r"(?:\bup ?to|\b(?:no|not) more than|\bless than|\bfewer than|\bunder|\bbelow|\bmax(?:imum)?\.?(?: of)?|[<≤])\s*[~≈]?\s*$", re.I)


_NOT_ASKED = re.compile(r"\(?(?:typically\s+)?\b(?:\d|one)\+? (?:year|yr)s?(?: of)?(?: \w+)? experience\s*(?:=|equals)\s*(?:\d|one) (?:year|yr)s?(?: of)? \w+\)?|"  # "1 year experience = 1 year education"
                        r"(?:\b\d{1,2}\s*\+?\s*(?:years?|yrs?)\s*[,|/]?\s*){4,}", re.I)  # a form's tick boxes: "1+ years 3+ years 5+ years 7+ years"
_YEARS_DOING = re.compile(r"^[\W_]*(?:(?:you|have|has|having|bring|bringing|possess\w*|with|must|should|at least|a|minimum|of|around|about|over) ){0,4}\d{1,2}\s*\+?\s*(?:years?|yrs?)\s+(?:shipping|building|developing|designing|writing|coding|programming|managing|leading|"
                          r"operating|delivering|maintaining|testing|using|deploying|implementing|supporting)\b", re.I)


def _years_in(clause):
    """Experience years asked in one clause: list of (min, max or None, text)."""
    out = []
    clause = _NOT_ASKED.sub(" ", clause)
    if _NOT_EXP_CLAUSE.search(clause) and not re.search(r"experience", clause, re.I):
        return out  # "Service bond: 2 years", "Age limit: 18-24 years"
    about_company = _COMPANY_CTX.search(clause) and not _CANDIDATE_CTX.search(clause)
    months_count = _EXP_MONTHS.search(clause)
    for rx, scale in ((YEARS_RX, 1.0), (MONTHS_RX, 1 / 12)):
        for m in rx.finditer(clause):
            lo = _num(m.group(1)) * scale
            hi_raw = m.group(3) if rx is YEARS_RX else m.group(2)
            hi = _num(hi_raw) * scale if hi_raw else None
            if lo > 20 or (hi and hi > 25) or (hi is not None and hi < lo):
                continue
            if rx is MONTHS_RX and not months_count:
                continue
            before, after = clause[max(0, m.start() - 40):m.start()], clause[m.end():m.end() + 45]
            if _NOT_EXP_AFTER.match(after) or _NOT_EXP_BEFORE.search(before):
                continue
            near = clause[max(0, m.start() - 70):m.end() + 70]
            bare = len(clause.strip(" .:-–")) <= len(m.group(0)) + 14
            if not (bare or _EXP_WORDS.search(near) or re.match(r"\s*(?:of|in|as|with|'|’)\b", after) or _YEARS_DOING.match(clause)
                    or (_DEGREE_PLUS.search(before) and _degrees(clause[:m.start()]))):
                continue
            if about_company:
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
_REQ_AHEAD = re.compile(r"\b(?:required|minimum|basic|mandatory|must[- ]have|essential)\s+(?:qualif|skills?\b|requirements?\b|experience|education)|\bminimum (?:of )?\d|"
                        # "Nice to Have Exposure to LLMs Qualifications Bachelor's or Master's degree"
                        r"(?-i:" + "".join(f"(?<!{w} )" for w in ("Preferred", "Desired", "Desirable", "Additional", "Other", "Optional", "Have", "Bonus")) + r"\b(?:Qualifications|Requirements)\s+(?=[A-Z\d]))", re.I)
_PREF_FILLER = re.compile(r"\b(?:strongly|highly|much|is|are|be|would|will|should|an?|the|it|but|also|considered|as|not|added|advantage|advantageous|preferred|"
                          r"preferably|ideally|plus|points?|nice|good|to|have|desirable|bonus|great|beneficial|required|mandatory|optional)\b|[\W_]+", re.I)
_PREF_CUT = re.compile(r"\s+[–—-]\s+|,?\s+(?=(?:including|with (?:at least|a minimum|overall|experience|prior|exposure|knowledge))\b)|,\s+(?=(?:preferably|ideally)\b)", re.I)
_WISH_VERB = re.compile(r"\b(?:is|are|would be|will be)\s+(?:an?\s+|strongly\s+|highly\s+|considered\s+|added\s+)*(?:preferred|plus|advantage|desirable|nice|good|bonus|beneficial)", re.I)
_KNOW_HOW = re.compile(r"\b(?:experience|knowledge|exposure|familiarity|familiar|certifi\w+|skills?)\b", re.I)
_ITEM_START = re.compile(r"(?<=[a-z0-9)\].,;:]) (?=[A-Z][a-z]+(?:['’]s)? [a-z0-9])")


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
            about = re.match(r"\s*\([^()]*\)", c[m.end():])  # "Master's degree preferred (MBA/MS)"
            at = m.end() + (about.end() if about else 0)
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
_MUST_KNOW = re.compile(r"\bmust have (?:[\w-]+ ){0,3}experience (?:in|with|of|on|as)\b|\bexperience (?:in|with|of|on|as)\b[^.;\n]{0,90}(?:\bis (?:mandatory|a must)\b|\(mandatory\))|"
                        r"\b(?:prior|previous) (?:[\w-]+ ){0,3}experience (?:in|with|of|on|as)\b[^.;\n]{0,90}\bis (?:required|essential)\b|"
                        r"\b(?:proven|strong|solid|extensive|demonstrated) (?:[\w-]+ ){0,3}experience (?:in|with|as|of|managing|working)\b", re.I)
_TYPICAL = re.compile(r"\btypically (?:[\w-]+ ){0,3}\d{1,2}\s*(?:\+|-|–|—|to\b|or more\b|years?|yrs?)[^.]{0,30}(?:years?|yrs?)?", re.I)  # Boeing, under "Preferred": "typically 4 or more years' related work experience"
_YEARS_OF_YOU = re.compile(r"(?=.*\b\d{1,2}\s?\+?\s*(?:years?|yrs?)\b)(?=.*\bexperience)(?:.*\b(?:looking for|seeking|hiring) |(?!.*\b(?:we|our|us)\b).*\b(?:should|must|mandatory|candidates?|applicants?|you (?:have|bring|need)|requires?|expects?)\b)", re.I)


def _sections(text):
    """(required, preferred) sentences of a posting. Company blurbs and benefits are dropped. Section headings must
    be short lines made of heading words, so a bullet such as "Experience with Spark" never switches section."""
    req, pref, mode = [], [], "req"
    for line in (text or "").split("\n"):
        s = line.strip()
        if not s:
            continue
        kind = _turn(s, mode)
        if kind:
            mode = kind
            continue
        for sent in _sentences(s):
            asks = _ASKS_YEARS.match(sent) and re.search(r"experience|years?['’]?\s+(?:of|in|as|with)\b|yrs?\b", sent, re.I) and not _COMPANY_CTX.search(sent) or _YEARS_OF_YOU.match(sent)
            # "Experience: 3-5 years" counts wherever it sits, so do "4+ years of Python experience" after an "About us"
            # whose next heading wasn't recognised, and "Must have a Master's degree" under "Preferred qualifications"
            degree_first = mode == "other" and re.match(r"[\W_]*(?:an? |minimum )?(?:bachelor|master|b\.?\s?tech\b|b\.?e\.?\b|ph\.?\s?d\b)", sent, re.I)
            if mode == "req" or _KV_REQ.match(sent) or (mode == "other" and asks) or degree_first or (mode == "pref" and (_MUST.match(sent) or _TYPICAL.search(sent))):
                req.append(sent)
            elif mode == "pref":
                pref.append(sent)
    return req, pref


_BRANCH = re.compile(r"\b(?:mechanical|mechatronics|optical|optics|photonics|quality(?= engineering\b)|materials(?= (?:science|engineering)\b)|civil|chemical|electrical|electronics?|ece|eee|e ?& ?i|instrumentation|industrial|automobile|automotive|aerospace|aeronautical|metallurg\w*|production|manufacturing|textile|"
                     r"supply chain|operations management|logistics|fashion|design|hci|architecture|marketing|commerce|[bm]\.?\s?com|account(?:ing|ancy)|finance|business administration|economics|journalism|"
                     r"mass communication|psychology|life sciences?|biolog\w*|biotech\w*|biomedical|pharm\w*|nursing|agricultur\w*|geography|geology|hotel management|law)\b(?: (?:engineering|studies|management|design)\b)?", re.I)
_OPEN_BRANCH = re.compile(r"\b(?:computers?|comput(?:ing|ational)|cse?|i\.?t\.?|information|software|data|ai|ml|artificial intelligence|machine learning|cyber\w*|mca|bca|any|all|every|stem|engineering|technical|technology|sciences?|quantitative|"
                          r"math\w*|statistics|circuit\w*)\b", re.I)


_ANY_ENGINEER = re.compile(r"\bb\.?\s?(?:e|tech)\b(?!(?:\.?\s*(?:[/,&|]|or\b)\s*[bm]\.?\s?(?:e|tech|sc)\b)*\.?\s*(?:degree\s*)?(?:in\b|of\b|[-–:(]|" + _BRANCH.pattern + "))", re.I)  # "B.E., B.Tech, M.Com, MBA": no branch named


_DEGREE_W = re.compile(r"\b(?:degree|diploma|graduates?)\b", re.I)
_ENGINEERING_IN = re.compile(r"\bengineering (?:graduates?|degree|students?|diploma)\b(?=[\s(:–-]*(?:(?:from|in|of|with)\s+)?(?:an?\s+)?(?:" + _BRANCH.pattern + "))", re.I)  # "Engineering graduate from ECE/EEE"


_HEAD_IN_LINE = re.compile(r"(?:^|(?<=\s))([A-Z][\w&/'’-]{0,24}(?: (?:[A-Z][\w&/'’-]{0,24}|and|or|of|to|for|the|in|you|your|we|&)){0,5}) ?:(?=\s)")


def _heads_in(x):
    """Where the headings inside a line begin and end: "... EEE/ ECE REQUIRED TECHNICAL EXPERTISE: Awareness of ..."."""
    for m in _HEAD_IN_LINE.finditer(x):
        starts = [m.start(1) + w.start() for w in re.finditer(r"\S+", m[1])]
        at = next((i for i in starts if _heading(x[i:m.end(1)])), None)  # "Computer Science Experience:" begins at "Experience"
        if at is not None:
            yield at, m.end()


def _around_degree(x):
    """The part of a long line around the degree, up to the next heading: a posting without line breaks puts all it asks
    for in one."""
    out = []  # [from, to] of each passage; those that overlap become one
    for m in sorted((m for rx in (_DEGREE_W, _BACH, _BACH_CS, _MASTER, _MASTER_CS) for m in rx.finditer(x)), key=lambda m: m.start()) if len(x) > 300 else []:
        first, last = max(0, m.start() - 60), m.end() + 120
        first += max([end for _, end in _heads_in(x[first:m.start()])], default=0)
        last = m.end() + min([start for start, _ in _heads_in(x[m.end():last])], default=120)
        if out and first <= out[-1][1]:
            out[-1][1] = max(out[-1][1], last)
        else:
            out.append([first, last])
    return " … ".join(x[i:j].strip() for i, j in out) or x


def _other_branch(lines):
    """The line that wants a degree in another branch than computing ("B.E. in Mechanical Engineering"), and that branch,
    or ("", "")."""
    asked = [_around_degree(x) for x in lines if _degrees(x) or _DEGREE_W.search(x)]
    named = [(x, m.group(0)) for x in asked if not re.search(r"\bprefer", x, re.I) for m in _BRANCH.finditer(x)]
    if not named or any((_degrees(x) and not _BRANCH.search(x)) or _OPEN_BRANCH.search(_BRANCH.sub(" ", _ENGINEERING_IN.sub(" ", x))) or _ANY_ENGINEER.search(x) for x in asked):
        return "", ""
    return named[0]


_LENGTH = r"\b(?:\d(?:\.\d)?|one|two|three|four|five)[- ]?(?:years?|yrs?)['’]?(?: (?:service|employment|mandatory|training|[\w-]*monetary)){0,2} "
_BOND = re.compile(_LENGTH + r"(?:bond|service agreement|agreement)\b|\b(?:service|training|employment) bond\b|\bbond (?:period|applies|is mandatory|of \d)|\bsign(?:ing)? (?:an? )?(?:[\w-]+ ){0,3}(?:bond|service agreement)\b", re.I)
_NO_BOND = re.compile(r"\b(?:no|without|zero|any) (?:[\w-]+ ){0,3}bond\b", re.I)
_UNPAID = re.compile(r"\bunpaid (?:\w+ )?(?:internship|training|period|position|role|trial)\b|\binternship[^.\n]{0,40}\bunpaid\b|\b(?:no|without(?: a)?) stipend\b", re.I)


def _clip(s, n=150):
    s = re.sub(r"\s+", " ", s).strip(" -•*·")
    return s if len(s) <= n else s[:n - 1].rstrip() + "…"


# A posting that names no years may still show that it's for someone who starts out. Of 2,366 Indian tech postings that do name them,
# this wording was in 13.5% of those for 0-1 years and in 0.8% of those for 3 or more (Dec 2026).
_GUIDED = re.compile(r"\b(?:under|with|receiv\w+|follow\w*) (?:the |some |close |direct |regular |appropriate )?(?:guidance|supervision|mentorship|mentoring|direction)(?: and \w+)?(?: (?:of|from|by|on)\b|\s*[.,;\n])|"
                     r"\b(?:guidance|mentorship|mentoring|coaching) (?:from|of|by) (?:the |our |your |an? )?(?:senior|experienced|principal|seasoned|expert|lead|mentors?|team (?:leads?|members?))\b|"
                     r"\b(?:assist\w*|support\w*|help\w*|learn\w* from|shadow\w*|work\w* (?:closely )?(?:under|alongside)) (?:the |our |an? )?(?:senior|experienced|seasoned) \w+|"
                     r"\b(?:training|mentorship) (?:will be |is )?(?:provided|given)\b|\bwe(?:'ll| will) (?:train|teach|mentor) you\b|\b(?:start|begin|launch|kick-?start)(?:ing)? (?:of )?your career\b", re.I)
_STARTS_OUT = [re.compile(x, re.I | re.M) for x in (
    r"\b(?:basic|foundational|fundamental|theoretical|academic) (?:\w+ )?(?:understanding|knowledge|exposure|familiarity|concepts?|programming|coding|skills?)\b",
    r"\b(?:willing\w*|eager\w*|desire|keen\w*|passion\w*|zeal|ability|able|attitude|hungry) (?:to|for|about) (?:quickly |continuously )?learn\w*\b|\b(?:quick|fast) learners?\b",
    r"\b(?:academic|college|university|course|capstone|personal|final[- ]year|internship|hackathon|side) projects?\b|\bcoursework\b|\bhackathons?\b|\binternships?\b",
    r"(?:^|[\n.;:•*-]\s*)assist(?:ing)? (?:in|with|the)\b")]
_LEADS = re.compile(r"\b(?:mentor(?:s|ing)?|coach(?:es|ing)?|guid(?:e|es|ing)|lead(?:s|ing)?|manag(?:e|es|ing)|supervis(?:e|es|ing)|train(?:s|ing)?|onboard(?:ing)?) (?:and (?:\w+ ){1,3})?(?:the |an? |other |our |more )?"
                    r"(?:juniors?|less experienced|team members|engineers|developers|teams?|analysts|others|peers|freshers|new (?:hires|joiners)|cross[- ]functional team)\b|"
                    r"\b(?:architect(?:s|ing)? (?:and|scalable|the|solutions|end)|set(?:s|ting)? (?:the )?(?:technical )?(?:direction|vision|strategy)|(?:technical|thought) leadership|subject matter expert|"
                    r"drive (?:the )?(?:strategy|architecture|roadmap|technical)|own(?:s|ing)? (?:the )?(?:end[- ]to[- ]end|roadmap|architecture|delivery|strategy)|stakeholder management|people management|pre-?sales|"
                    r"minimal (?:supervision|guidance|direction))\b", re.I)
_SEASONED = re.compile(r"\b(?:extensive|proven|deep|significant|in[- ]depth|advanced|expert(?:[- ]level)?|solid|strong|demonstrated|substantial|rich|considerable|prior|previous|relevant|professional|industry|commercial|"
                       r"real[- ]world|hands[- ]on|practical|working|production) (?:\w+ ){0,2}?(?:experience|expertise|track record)\b|\bexperienced? (?:in|with|as|building|designing|developing|working|using|leading|integrating)\b|"
                       r"\bexpertise\b|\btrack record\b|\bexpert (?:in|with|knowledge)\b|\bseasoned\b", re.I)
_JUNIOR_MARK = "(Reads like a junior role)"  # brief() puts it before the sentence that shows it


def reads_junior(text):
    """The sentence that shows a posting is for someone who starts out ("with guidance from senior team members"), or "". One that also
    asks to lead others, or for much experience, doesn't count."""
    if _JUNIOR_MARK in text:
        return text.partition(_JUNIOR_MARK)[2].strip().split("\n")[0]
    if _LEADS.search(text):
        return ""
    guided, signs, asks = _GUIDED.search(text), [m for m in (rx.search(text) for rx in _STARTS_OUT) if m], len(_SEASONED.findall(text))
    if not (guided and (asks <= 1 or signs and asks <= 3) or len(signs) >= 2 and asks <= 1 or len(signs) >= 3 and asks <= 3):
        return ""
    m = guided or signs[0]
    line = text[text.rfind("\n", 0, m.start()) + 1:].partition("\n")[0] if "\n" in text else text
    return next((" ".join(x.split()).strip(" -•*·") for x in _sentences(line) if m[0].strip().lower()[:25] in x.lower()), " ".join(m[0].split()))


_PATENT_BLURB = re.compile(r"\b(?:we|our|us|hundreds|thousands|\d{2,}\+?)\b[^.]{0,70}\b(?:patents?|publications?)\b", re.I)  # about the company, not you
_GRADS = r"(?:recent|fresh|new)\s+(?:college\s+|university\s+)?grad(?:uate)?s?\b"
_OR_FRESHER = re.compile(rf"\bfreshers?\b|\bfinal[- ]year (?:\w+ )?students?\b[^.;]{{0,30}}\bor\b|\bor\b[^.;]{{0,40}}\b{_GRADS}|\b{_GRADS}[^.;]{{0,30}}\bor\b", re.I)
_WITH_MBA = re.compile(r"\bexp(?:erience)?,? (?:with|and|\+) (?:an? )?(?:MBA|PGDM)\b(?! (?:students?|graduates?|teams?))", re.I)  # "0-1 years' experience with MBA"
_WITH_MASTERS = re.compile(r"\s*(?:with|having|from)\s+(?:an?\s+|regular\s+|full[- ]time\s+)*(?:mba|pgdm|master|m\.?\s?tech|post[- ]?graduat|ph\.?\s?d)", re.I)
# "not for freshers", "except tech freshers", "freshers need not apply" (but not "freshers with no PF account")
_NOT_FRESHER = re.compile(r"\b(?:not (?:for|open to|suitable for|considering|hiring|accepting)|no|non|except|excluding)[\s-]+(?:(?!experience)\w+[\s-]+)?freshers?\b|"
                          r"\bfreshers?\b,?\s+(?:\w+\s+){0,2}(?:not|cannot|don['’]t)\s+(?:be\s+|to\s+)?(?:apply|eligible|considered|allowed|accepted|qualif\w+|suitable)\b|"
                          r"\bfreshers?\b,?\s+(?:please\s+|kindly\s+)?excuse\b", re.I)
# "Graduation must be completed: candidates pursuing their final year are not eligible"
_NOT_STUDENTS = re.compile(r"\b(?:final[- ]year|pursuing|result[- ]awaited|yet to graduate|still studying|current students?)\b[^.;\n]{0,60}?\b(?:(?:are|is|will be) not (?:be )?(?:eligible|considered|accepted|allowed)|not eligible|(?:can ?not|can['’]t|need not|should not|do not|don['’]t) apply)\b", re.I)
_LEARNER_T = re.compile(r"\b(?:interns?|internship|trainee|apprentice\w*|freshers?)\b(?!\s+(?:program\w*\s+)?(?:manager|lead|coordinator|head)\b)", re.I)


_SPAN = re.compile(r"(?<![\w©-])(20[12]\d)\s?(?:-|–|—|to|/)\s?(?:20)?([23]\d)(?![\w-])|\bbetween (?:[a-z]+ )?(20[12]\d) (?:and|to) (?:[a-z]+ )?20([23]\d)\b", re.I)


def _batch_span(m, win):
    """The years of a span near a batch word: "2023-2025 passouts" are three batches, but a "2023-2027 batch" is one course
    of four years, so only its last year counts. "Graduate Trainee, FY 2025-26" is no batch: there the span must come first."""
    out, word = set(), m.group(0).lower()
    for s in _SPAN.finditer(win):
        first, last = int(s[1] or s[3]), 2000 + int(s[2] or s[4])
        if word == "graduate" or re.search(r"\b(?:fy|financial|fiscal|academic|session)\W+(?:year\W+)?$", win[:s.start()], re.I):
            if not re.match(r"\W*graduates?\b", win[s.end():], re.I):
                continue
        if 0 < last - first <= 6:
            out |= {last} if last - first == 4 and word == "batch" and not m.string.startswith("es", m.end()) else set(range(first, last + 1))
    return {y for y in out if y >= 2022}


_YEARS_FIELD = re.compile(r"\s*Experience: (\d{1,2}(?:\.\d+)?) years?\s*\n")


def _without_top_years(desc):
    """A posting without its job system's own years field, when that holds the top of what the text asks: some companies
    type 2 there for "0-2 years, freshers welcome" (Keka)."""
    field = _YEARS_FIELD.match(desc)
    if not field or not float(field[1]):
        return desc
    rest = desc[field.end():]
    asked = [y for line in _sections(rest)[0] for c in _clauses(line) for y in _years_in(_required(c.strip(" ,.")))]
    top = any(lo < float(field[1]) <= hi for lo, hi, _ in asked if hi) or (not asked and re.search(r"\bexperience ?:\s*freshers?\b", rest, re.I))
    return rest if top else desc


def assess(title, desc, profile=None, campus=False, manager=False):
    """Can someone with this profile apply? Returns fit (Apply / Stretch / Maybe / Not eligible), why, exp_text,
    degree, batch and the evidence line, read from the posting's required qualifications."""
    p = dict(DEFAULT_PROFILE, **(profile or {}))
    have = float(p.get("experience_years", 0))
    grad = int(p.get("graduation_year", 2027))
    own_level = p.get("degree_level", "bachelor")
    t = re.sub(r"\b(sde|swe|mts)\s*[-–]\s*", r"\1 ", (title or "").replace("_", " "), flags=re.I)  # "SDE-2" reads like "SDE 2"
    desc = _without_top_years(_same_words(desc))
    out = dict(exp_text="not stated", degree="not stated", batch="", evidence="")

    # ---- batch / graduation year (anywhere in the posting)
    years = set()
    later = False
    for m in _BATCH_KW.finditer(desc):
        win = desc[max(0, m.start() - 40):m.end() + 40]
        ys = {int(y) for y in re.findall(r"(?<![\w©-])(20(?:2[2-9]|30))(?![\w-])", win)} | _batch_span(m, win)
        rest = re.split(r"\n|[.;]\s", desc[m.end():m.end() + 90])[0]  # to the end of the sentence: a "Preferred" heading after it says nothing
        if ys and (_PREF_CLAUSE.search(desc[max(0, m.start() - 40):m.end()] + rest[:40]) or _WILL_PREFER.match(rest)):  # "2026 batch preferred" is not a rule
            continue
        if ys:
            years |= ys
            later = later or bool(_LATER.search(win))
            out["evidence"] = out["evidence"] or _clip(win)
    batch_ok = None
    for m in re.finditer(r"\bbatch\b|\bclass of\b|\bpass(?:ed)?[- ]?outs?\b|\byop\b", t, re.I):  # "Software Engineer - 2026 Batch"
        years |= {int(y) for y in re.findall(r"(?<![\w-])(20(?:2[2-9]|30))(?![\w-])", t)} | _batch_span(m, t)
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
            if not ys and re.search(r"\b(?:(?:extensive|significant|several|many|multiple|substantial)\s+(?:years|yrs)|a few (?:years|yrs)(?:['’])? (?:of )?(?:[\w-]+ ){0,3}experience)\b", clause, re.I) \
                    and _EXP_WORDS.search(clause):
                ys = [(3.0, None, "several yrs")]
            open_to = ys and _OR_FRESHER.search(clause)
            if open_to and own_level == "bachelor" and _WITH_MASTERS.match(clause[open_to.end():]):  # "1-3 years or fresher with regular MBA"
                open_to = None
            if open_to and not re.search(r"\bC?GPA\b", clause[max(0, open_to.start() - 40):open_to.end()]) and not _NOT_FRESHER.search(clause):  # "freshers or 2+ years", "2 years, or a recent graduate"
                ys = [(0.0, None, "fresher")]
            if "bachelor" in deg:
                bach_any = True
                bare_bachelor = not ys
                if ys:
                    bach_years.append((min(y[0] for y in ys), ys, clause))
            elif deg and ys and _ASKS_YEARS.match(clause) and not (_WITH_MBA.search(clause) and "bachelor" not in _degrees(line)):  # "5+ years of ML experience, or relevant work in a PhD"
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
    graduate = bool(adv_clauses) and not bach_any and all(_GRADUATE_DEGREE.search(c) and not {"master", "phd"} & _degrees(_GRADUATE_DEGREE.sub(" ", c)) for c in adv_clauses)
    if graduate:
        bach_any, adv_clauses, gen_years = True, [], gen_years + adv_years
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
    if bach_years:  # "a minimum of 2 years" counts for more than "less than 2 years", the wording of a whole job grade (RTX)
        lo, ys, ev = min([x for x in bach_years if not all(y[2].startswith("up to") for y in x[1])] or bach_years, key=lambda x: x[0])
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
    finished_only = _NOT_STUDENTS.search(desc) if (grad, int(p.get("graduation_month") or 6)) >= (today().year, today().month) else None
    invited = None if refused else _early_wording(desc, _INVITES)
    but_open = ""  # "Minimum 2 years is required … Recent graduates are encouraged to apply": the posting says both
    if min_years is not None and min_years > have and (invited or (not refused and re.search(r"\bfreshers?\b", t, re.I))):
        if min_years > have + 1 and not re.search(r"\bfreshers?\b", t, re.I):
            but_open = out["exp_text"]
        min_years, out["exp_text"] = 0.0, but_open or "fresher"  # "1-3 years ... Freshers with a security internship are encouraged to apply"
        ev_years = desc[invited.start():invited.end() + 60].strip() if invited else title
    early_m = None if refused else _early_wording(desc)
    early_d = bool(early_m)
    if min_years is None and early_d:
        out["exp_text"] = "fresher / new grad"
    unread = no_text(t, desc)
    senior = None if _LEARNER_T.search(t) else _SENIOR_T.search(t)  # "Product Manager Intern", "Lead Generation Intern"
    adv_t = None  # "PhD Research Intern", "Masters Intern" (but not "BS/MS/PhD Intern")
    if not re.search(r"\b(?:bachelor(?:'|’)?s?|undergrad\w*|b\.?\s?tech|b\.?\s?e|b\.?\s?sc?|bs)\b", t, re.I):
        if _PHD.search(t) and own_level != "phd":
            adv_t = "PhD"
        elif re.search(r"\bmaster(?:'|’)?s\b|\bm\.?\s?tech\b", t, re.I) and own_level == "bachelor":
            adv_t = "Master's"
        elif re.search(r"\bMBAs?\b|\bPGDM\b", t) and own_level == "bachelor":
            adv_t = "MBA"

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
    elif finished_only and not batch_ok:
        fit, why = "Not eligible", f"only for people who have finished their degree (you graduate {grad})"
        out["evidence"] = _clip(desc[max(0, finished_only.start() - 60):finished_only.end() + 20])
    elif min_years is not None and min_years > have + 1:
        fit, why = "Not eligible", f"asks {out['exp_text']} of experience"
        out["evidence"] = _clip(ev_years)
    elif adv_only:
        fit, why = "Stretch", f"asks a {out['degree']}"
        out["evidence"] = _clip(ev_degree)
    elif min_years is not None and min_years > have and not (intern and min_years <= 0.5):  # "3-6 months" is how long the internship lasts
        fit, why = "Stretch", f"asks {out['exp_text']}; you have about {have:g} yr plus internships"
        out["evidence"] = _clip(ev_years)
    elif graduate and not (early_t or early_d or batch_ok):
        fit, why = "Stretch", "asks for a “graduate degree”: in India that is usually a Bachelor's, so check"
        out["evidence"] = _clip(ev_degree)
    elif research and not (early_t or early_d or batch_ok):
        fit, why = "Stretch", "asks for published research (papers or patents)"
        out["evidence"] = _clip(research)
    elif batch_ok:
        fit, why = "Apply", f"open to {grad} graduates"
    elif but_open:
        fit, why = "Stretch", f"asks {but_open}, but says fresh graduates can apply too"
        out["evidence"] = _clip(ev_years)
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
        must = next((x for x in req_lines if _MUST_KNOW.search(x)), "")
        fit, why = ("Stretch", "asks for experience, without saying how much") if must else ("Apply", "associate / level-I title and no years asked")
        out["evidence"] = _clip(must)
    elif _LEVEL2_T.search(t):
        fit, why = "Stretch", "level II role: these usually want 2+ yrs"
    elif unread:
        fit, why = "Maybe", "couldn't read the requirements here: open the posting"
    else:
        fit, why = "Maybe", NO_YEARS
    if fit in ("Apply", "Stretch") and _LEVEL2_T.search(t) and min_years is None:
        fit, why = "Stretch", "level II role: these usually want 2+ yrs"
    if min_years is None and fit in ("Apply", "Maybe") and not (batch_ok or intern or early_d or campus or intake or fit == "Maybe" and unread):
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
    line, branch = _other_branch(req_lines) if own_level == "bachelor" and fit in ("Apply", "Maybe") and not _BRANCH.search(p.get("degree") or "") else ("", "")
    if branch:
        fit, why = "Stretch" if fit == "Apply" else fit, f"asks for a degree in another branch ({one_line(branch, 40).lower() if len(branch) > 4 else branch})"
        out["evidence"] = _clip(line)
    if limit and fit in ("Apply", "Maybe"):
        fit, why = "Stretch", "asks for graduates of top colleges, such as IIT or NIT"
        out["evidence"] = _clip(limit.string[max(0, limit.start() - 60):limit.end() + 60])
    elif limit and fit == "Stretch":
        why += "; also asks for graduates of top colleges, such as IIT or NIT"
    if fit == "Apply" and unread and not campus and str(grad) not in t:
        # The posting couldn't be read (a Workday rate limit, say), so the title is all there is, and a title can't
        # show the years or the batch asked: "Associate Engineer" postings often want 2-3 years.
        fit, why = "Maybe", ("couldn't read the posting: it's an internship, but check which batch it takes" if intern
                             else "couldn't read the posting: the title looks entry-level, but check the years asked")
    if why.startswith(NO_YEARS):
        junior = _clip(reads_junior(desc))
        if junior:
            why, out["evidence"] = SEEMS_JUNIOR + why[len(NO_YEARS):], junior
    if fit != "Not eligible":  # what a student should know before applying
        low = desc.lower()
        if ("bond" in low or "agreement" in low) and _BOND.search(desc) and not _NO_BOND.search(desc):
            why += "; asks you to sign a bond: read its terms first"
        if ("unpaid" in low or "stipend" in low) and _UNPAID.search(desc):
            why += "; may be unpaid"
    out.update(fit=fit, why=why)
    return out


_LABELS = re.compile(r"\(s\)|\b(?:brief|role|job|position|possible|tasks?|within|this|the|and|of|for|your|our|about|us|areas?|responsib\w+|descriptions?|profile|qualifications?|requirements?|required|"
                     r"skills?|summary|overview|details?|title|location|company|what|you|will|do|duties|key|main|preferred|education|experience|benefits)\b", re.I)


def no_text(title, text):
    """True when the job system gave no real text: nothing at all, the title again, or bare headings ("Area(s) of
    responsibility", "Brief Role Description")."""
    text = " ".join((text or "").split())
    if len(text) > 300:
        return False
    if (title or "").strip():
        text = re.sub(re.escape(" ".join(title.split())), " ", text, flags=re.I)
    return len(re.sub(r"[\W_]+", "", _LABELS.sub(" ", text))) < 3


_DECIDES = (_BOND, _NO_BOND, _UNPAID, YEARS_RX, MONTHS_RX, _BATCH_KW, _MUST_KNOW, _EARLY_D, _NOT_FRESHER, _NOT_STUDENTS, _PHD, _MASTER, _MASTER_CS, _BACH, _BACH_CS, _ANY_DEGREE, _TOP_ANY,
            re.compile(r"\bfinal[- ]year|\byears\b|\bpublications?\b|\bpatents?\b|\bpeer[- ]reviewed", re.I))
_CONTACT = re.compile(r"[^\s@]{1,80}@\S+|(?:\+\d{1,3}[\s-]?)?(?<!\d)\d{5}[\s-]?\d{5}(?!\d)|(?:https?://|www\.)\S+", re.I)


READ_IN_FULL = "(Read in full.)"  # what brief() gives for a posting that names no years, degree or batch


def brief(text, title=""):
    """The part of a posting that decides who can apply: its headings and the sentences on years, degrees, batches and
    freshers. assess() reads the same from it as from the whole posting. Contact details are left out."""
    if no_text(title, text):
        return ""
    keep, after_heading, found, mode = [], False, False, "req"
    for line in _same_words(text).split("\n"):
        s = line.strip()
        kind = _turn(s, mode) if s else None
        if kind:
            mode = kind
            s = s if _heading(s) else "Requirements" if kind == "req" else "Preferred"
            keep[-1:] = [s] if after_heading else keep[-1:] + [s]  # of two headings in a row, only the last one counts
            after_heading = True
            continue
        for sent in _sentences(s):
            if any(rx.search(sent) for rx in _DECIDES):
                keep.append(sent)
                after_heading, found = False, True
    junior = reads_junior(text)
    return _CONTACT.sub("", "\n".join(keep + ([f"{_JUNIOR_MARK} {junior}"] if junior else []))) if found or junior else READ_IN_FULL


READ_FIELDS = ("fit", "why", "exp_text", "degree", "batch", "evidence")
NO_YEARS = "no years or degree asked: read the posting"
SEEMS_JUNIOR = "doesn't say how many years it wants, but reads like a junior role"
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
_keka_lists = {}  # a company -> when its list was read, and the numbers of the jobs on it


def _on_keka(slug, number):
    """Keka's pages open for any number, so its list of open jobs tells. One reading does for all of a company's jobs. None: it doesn't tell."""
    at, numbers = _keka_lists.get(slug) or (0, None)
    if not at or time.monotonic() - at > 600:
        r = get(f"https://{slug}.keka.com/careers/api/jobs/default/active", allow_redirects=False)
        numbers = {str(j["id"]) for j in r.json()} if r.status_code == 200 else None
        _keka_lists[slug] = time.monotonic(), numbers
    return number in numbers if numbers else None


def check_source(job):
    """The link check for job systems whose pages open for a job that has closed, or for any number at all: asks the system
    itself. None when the link isn't one of theirs, or when the system doesn't tell."""
    url = (job.get("apply_url") or job["url"]).split("?")[0].rstrip("/")
    kind, _, board = board_of(url).partition(":")
    host, number = urlparse(url).netloc.lower(), url.rsplit("/", 1)[-1]
    try:
        if kind == "oracle":
            r = get(ORACLE_JOB.format(host, number, board.partition("|")[2]))
            found = r.json()["items"] if r.status_code == 200 else None
            open_now = bool(found) if isinstance(found, list) else None
            if found:
                job["closes"] = _oracle_end(found[0]) or job.get("closes") or ""
                if has_ended(job):
                    return "CLOSED", 200, "the last day to apply is over"
        elif kind == "eightfold":
            r = get(f"https://{host}/api/pcsx/position_details?position_id={re.search('/careers/job/([0-9]+)', url)[1]}&hl=en")
            open_now = True if r.status_code == 200 and r.json()["data"]["id"] else False if r.status_code == 404 and "position not found" in r.text.lower() else None
        elif kind == "phenom":  # many of its sites have a hidden "no longer available" on every job's page
            r = get(url, first=PAGE_BYTES)
            open_now = True if _phenom_job(r.text) else False if r.status_code in (404, 410) else None
            everywhere = re.sub(r"(//[^/]+)/[^/]+/[^/]+/job/", r"\1/global/en/job/", url)
            if open_now is False and everywhere != url and _phenom_job(get(everywhere, first=PAGE_BYTES).text):  # the link was to its site for another country
                job["url"], job["apply_url"], open_now = everywhere, everywhere, True
        elif kind == "greenhouse":
            r = get(f"https://boards-api.greenhouse.io/v1/boards/{board}/jobs/{number}")
            open_now = True if r.status_code == 200 else False if r.status_code == 404 and "Job not found" in r.text else None
        elif kind == "lever":
            r = get(f"https://api.lever.co/v0/postings/{board}/{re.search('[0-9a-f]{8}-[0-9a-f-]{27}', url)[0]}")
            open_now = True if r.status_code == 200 else False if r.status_code == 404 and "Document not found" in r.text else None
        elif kind == "smartrecruiters":
            r = get(f"https://api.smartrecruiters.com/v1/companies/{board}/postings/{re.match('[0-9]+', number)[0]}")
            open_now = r.json()["active"] if r.status_code == 200 else False if r.status_code == 404 else None
        elif kind == "keka":
            open_now = _on_keka(board, number)
        elif re.fullmatch(r"https://[\w-]+\.bamboohr\.com/careers/\d+", url, re.I):
            r = get(f"{url}/detail")
            open_now = r.json()["result"]["jobOpening"]["jobOpeningStatus"] == "Open" if r.status_code == 200 else False if r.status_code == 404 and '"not_found"' in r.text else None
        else:
            return None
    except Exception:  # no answer, or another kind of answer than expected: the page is checked instead
        return None
    if open_now is None:
        return None
    return ("LIVE", 200, "confirmed with the company's own job system") if open_now else ("CLOSED", 404, "the company has taken this job down")


GONE_PAGES = {  # other job systems whose page opens for a job that is gone: what shows it
    "ats.rippling.com": lambda r: "job_not_found" in r.url,
    "jobs.ashbyhq.com": lambda r: '"isListed":false' in r.text,  # taken off the company's list
    "apply.workable.com": lambda r: urlparse(r.url).path == "/oops",
    "applytojob.com": lambda r: urlparse(r.url).path.rstrip("/") == "/apply/jobs",  # the list of all jobs
    "ultipro.com": lambda r: "CandidateOpportunityDetail(" not in r.text,
    "www.google.com": lambda r: "Job not found." in r.text}


def _shown(page):
    """A web page's text as people see it, in lower case. Its code is left out: many sites keep every message there that they
    may ever show, such as "this job is no longer available"."""
    last = page.rfind("<script")
    if last >= 0 and page.find("</script", last) < 0:  # only the first part of the page was read
        page = page[:last]
    return re.sub(r"\s+", " ", strip_html(page)).lower()


def check_link(url):
    """Returns (status, http_code, note)."""
    try:
        r = get(url, first=1_000_000, allow_redirects=True)
    except requests.exceptions.ProxyError:
        return "NOT CHECKED", "", "couldn't check from this network: open the link to confirm"
    except requests.RequestException:
        return "UNREACHABLE", "", "the page couldn't be opened for a check: open the link"
    final = r.url
    body = _shown(r.text) if "text" in r.headers.get("content-type", "") else ""
    if r.status_code in (404, 410):
        return "BROKEN / CLOSED", r.status_code, "page not found"
    if r.status_code == 429:
        return "LIVE (in feed)", r.status_code, "site rate-limited the check; posting is in the company's live feed"
    if r.status_code in (401, 403, 406):  # the site refuses automated checks, which says nothing about the job itself
        return "NOT CHECKED", r.status_code, "the site turns away automated checks: open the link"
    if r.status_code >= 500:  # the site has a problem of its own, which says nothing about the job either
        return "UNREACHABLE", r.status_code, "the site had an error when the page was checked: open the link"
    if r.status_code >= 400:
        return "BROKEN", r.status_code, f"HTTP {r.status_code}"
    if "greenhouse" in final and "error=true" in final:
        return "CLOSED", r.status_code, "Greenhouse redirected: job closed"
    for pat in CLOSED_MARKERS:
        if re.search(pat, body):
            return "CLOSED", r.status_code, "page says the job is closed"
    host = urlparse(url).netloc.lower()
    if any((host == site or host.endswith("." + site)) and gone(r) for site, gone in GONE_PAGES.items()):
        return "CLOSED", r.status_code, "the job system no longer has this job"
    if len(body) < 20000 and "please enable javascript!" in body:  # Darwinbox: the page says nothing without a browser
        return "NOT CHECKED", r.status_code, "this site opens only in a browser: open the link"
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
            if not isinstance(info, dict):
                raise ValueError
        except Exception:  # not the answer it should be, so it doesn't tell whether the job is open
            job["_wd_resp"] = ("error", {})
            return
    elif status == 403 and '"S22"' in (r.text or "")[:300]:  # Workday's own "permission denied": the posting was taken down (a blocked check looks different)
        status = 404
    job["_wd_resp"] = (status, info)
    if info:
        job["description"] = strip_html(info.get("jobDescription"))
        closes = parse_date(info.get("endDate"))
        job["closes"] = closes.isoformat() if closes else ""
        if info.get("startDate"):
            job["posted"] = parse_date(info["startDate"]) or job.get("posted")
        more = info.get("additionalLocations")
        locs = [one_line(l, 200) for l in [info.get("location")] + (more if isinstance(more, list) else [])]
        if any(locs):
            job["location"] = "; ".join(l for l in locs if l)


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
        return "UNREACHABLE", "", "the job couldn't be checked today: open the link"
    if status == 200 and info:
        if info.get("canApply") is False:
            return "CLOSED", status, "the company has closed applications"
        return "LIVE", status, "confirmed with the company's own job system"
    if status in (404, 410) or status == 200:
        return "CLOSED", status, "the company has taken this job down"
    if status == 429:
        return "LIVE (in feed)", status, "the site limits automated checks; the job is in the company's live feed"
    if status in (401, 403, 406):
        return "NOT CHECKED", status, "the site turns away automated checks: open the link"
    if status >= 500:
        return "UNREACHABLE", status, "the site had an error when the job was checked: open the link"
    return "BROKEN", status, f"HTTP {status}"


FEED_SOURCES = ("Greenhouse", "Lever", "Ashby", "SmartRecruiters", "Workable", "Workday", "Amazon Jobs",
                "Keka", "Freshteam", "Zoho Recruit", "Darwinbox", "MyNextHire", "Zwayam", "Recruitee", "Gem", "Oracle", "Eightfold", "SuccessFactors", "Phenom",
                "D. E. Shaw careers", "Company careers site")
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
OPEN_JOBS_DAYS = 3  # a list that wasn't refreshed for longer than this isn't used
UNSURE_SHOWN = 5  # openings that don't say who can apply, named per company when someone searches for it
VAGUE_LISTED = 10  # ... and this many are listed with the others when they come from the company's own job list
OPEN_JOBS_KINDS = {
    "workday": "Workday", "successfactors": "SuccessFactors", "oracle": "Oracle", "phenom": "Phenom", "eightfold": "Eightfold",
    "avature": "Avature", "taleo_enterprise": "Taleo", "cornerstone": "Cornerstone", "icims": "iCIMS", "jobvite": "Jobvite",
    "ukg": "UKG", "dayforce": "Dayforce", "keka": "Keka", "darwinbox": "Darwinbox", "zoho_recruit": "Zoho Recruit",
    "smartrecruiters": "SmartRecruiters", "greenhouse": "Greenhouse", "lever": "Lever", "ashby": "Ashby", "workable": "Workable",
    "recruitee": "Recruitee", "bamboohr": "BambooHR", "teamtailor": "Teamtailor", "rippling": "Rippling",
    "talentbrew": "TalentBrew", "pinpoint": "Pinpoint", "jazzhr": "JazzHR", "breezy": "Breezy", "adp": "ADP", "gem": "Gem",
    "google": "Google careers", "apple": "Apple careers", "meta": "Meta careers", "uber": "Uber careers", "tesla": "Tesla careers",
    "brassring": "BrassRing", "jibe": "Jibe", "career_site": "Company careers site"}
_ENTRY_TEXT = (r"(?i)(fresher|entry[- ]level|(new|recent|fresh) (college |university |engineering |b\.?tech |computer science |cs )?grad|final[- ]year|early[- ](in[- ])?(your[- ]|their[- ])?career|BATCH_YEARS (batch|graduat|pass)|(batch|graduat[a-z]*|class)( of| in)? BATCH_YEARS|"
               r"\b0 ?(\+|-|–|to)? ?\d{0,2} ?\+? ?(years|yrs)|up ?to ([1-5]|one|two|three) (year|yr)|less than (1|one|2|two) year|\b(6|six) months|\b(1|one) ?(\+|-|–|to)? ?\d{0,2} ?\+? ?(year|yr)|"
               r"no (prior |previous )?([a-z]+ )?experience)")
_YEARS_SQL = r"(?i)(\b\d{1,2} ?(\+|plus|-|–|to|or more)? ?\d{0,2} ?\+? ?(or more )?(years?|yrs?)\b|\b(two|three|four|five|six|seven|eight|ten)\b[^.\n]{0,12}years)"
_TECH_SQL = "|".join(re.sub(r"\(\?![^()]*(?:\([^()]*\)[^()]*)*\)", "", rx.pattern) for _, rx in _FAMILY_T)  # DuckDB has no "not followed by"
_SENIOR_SQL = r"(?i)\b(senior|sr|lead|leader|staff|principal|manager|mgr|director|head|avp|svp|vp|vice president|architect|chief|iii|iv|professor)\b"
_AGENCY = re.compile(r"training|academy|academia|institute|bootcamp|consultanc|staffing|recruit|placement|manpower|talent|hiring|\bhr\b|human resource|\bjobs?\b|careers? (?:services|consult)|search partners", re.I)
_COMPANY_TAIL = re.compile(r"\s*\((?:[^)]*(?:careers|private|external|emea|apac|lateral)[^)]*)\)|\s*\b(?:candidate portal|careers?(?: site| page)?|(?:pvt|private)\.? (?:ltd|limited)\.?|ltd\.?|limited|llp|inc\.?|gmbh|plc)(?=\W*$)", re.I)
_SAME_COMPANY = {"tata consultancy services": "TCS", "hcl technologies": "HCLTech", "hcl tech": "HCLTech", "international business machines": "IBM"}


def _plain(s):
    """Only the letters and digits: "Société Générale" -> "societegenerale". Without "and": people write it for "&"."""
    s = re.sub(r"\band\b", " ", (s or "").lower())
    return re.sub(r"[^a-z0-9]", "", s if s.isascii() else unicodedata.normalize("NFKD", s))


# what stands behind a name, and people leave out: "Bosch Group", "NVIDIA Corporation", "PwC Asia"; "Razorpay Software"
_LEGAL = r"corporation|corp|incorporated|company|group|se|ag|a/?s|llc|sas|s\.?a\.?|s\.?p\.?a\.?|s\.?a\.?r\.?l\.?|n\.?v\.?|b\.?v\.?|pte|india|asia|apac"
_FILLER = r"technolog(?:y|ies)|solutions?|software|services?|international|worldwide|analytics|labs?"


def _shorter(name, endings):
    """The name, and then with less and less behind it: "Acme Software (India) SE", "Acme Software SE", "Acme Software", "Acme"."""
    out = [name, re.sub(r"\s*\([^)]*\)", "", name).strip()]
    out.append(re.split(r"\s+[-–|:]\s|,\s", out[1])[0])
    while out[-1]:
        n = re.sub(rf"(?i)[\s,.\-–|_]+(?:{endings})\W*$", "", out[-1])
        if n == out[-1]:
            break
        out.append(n)
    return out


def company_names(cfg):
    """The ways to write each company on the lists, as _plain() has them: {"optumunitedhealthgroup", "uhg", "optum" -> "Optum (UnitedHealth Group)"}"""
    listed, out = [*company_parks(cfg), *cfg["companies"]], {}
    for n in listed:
        for short in _shorter(n, _LEGAL)[1:] + [x for x in called(n)[1:] if len(_plain(x)) > 2]:  # ... and "Elevance Health" -> "Carelon (Elevance Health)"
            out.setdefault(_plain(short), n)
    others = [(a, n) for n, c in cfg["companies"].items() for a in c.get("also") or []]
    out |= {_plain(n): n for n in listed} | {_plain(x): n for a, n in others if len(_plain(a)) > 2 for x in (tidy_company(a, {}), a)}
    out |= {_plain(n): n for n in cfg["companies"]}
    out |= {f"={a.lower()}": n for a, n in others if len(_plain(a)) <= 2}  # "D&B" only as a whole name: "DB Group" is another company
    out.pop("", None)  # a name in other letters than ours
    return out


def tidy_company(name, known):
    """"Birlasoft Limited" -> "Birlasoft", spelled the way the park and company lists spell it. `known`: see company_names()."""
    n = re.sub(r"(?i)^careers at (?=\w)", "", html.unescape(name or "")[:200].strip())
    for _ in range(3):
        n = _COMPANY_TAIL.sub("", n).strip(" ,.-|")
    listed = (known.get(f"={n.lower()}") or next((known[_plain(x)] for x in _shorter(n, f"{_LEGAL}|{_FILLER}") if _plain(x) in known), "")) if known else ""
    return _SAME_COMPANY.get(n.lower()) or listed or n or (name or "").strip()


def _open_jobs_row(kind, status, total=0, matched=0, note=""):
    return dict(company="Open jobs list (Stapply)", source=OPEN_JOBS_KINDS.get(kind, kind), feed=kind, status=status, jobs_total=total, matched=matched, note=note)


def fits_a_fresher(title, text):
    """True when someone who graduates around now, with up to a year of work, could apply."""
    return _best_fit(title, text, degree_level="master", experience_years=1)["fit"] in ("Apply", "Stretch")


def _best_fit(title, text, **who):
    """The best verdict that someone who graduates this year, next year or graduated last year would get."""
    year, best = today().year, None
    for y in (year, year + 1, year - 1):
        verdict = assess(title, text, dict(who, graduation_year=y))
        if not best or FITS.index(verdict["fit"]) < FITS.index(best["fit"]):
            best = verdict
        if not verdict["batch"] and not re.search(r"20\d\d", title):  # it names no year, so the others give the same answer
            break
    return best


def by_its_text(title, text, excludes=()):
    """The role family of a job that only its text shows to be tech work for freshers, or None: a "Firmware Engineer" or a
    "Technical Analyst" with 0-1 years of experience. When a title says nothing ("Specialist"), its text has to say more."""
    if not text or office_work(title, excludes) or other_work(title, text):
        return None
    if not says_software(title) and not about_software(text, 3 if _OPEN_T.search((title or "").replace("_", " ")) else 4):
        return None
    return (tech_family(title) or OTHER_TECH) if _best_fit(title, text, degree_level="bachelor", experience_years=0)["fit"] == "Apply" else None


def _in_india(country, place):
    """Whether an opening of the open jobs list is in India. Its country alone doesn't tell: some files give "US" for "Hyderabad, IN"."""
    return country == "IN" or bool(re.search(r"\bindia\b|\bIND?\b|bengaluru|bangalore|chennai|mumbai|pune|gurgaon|gurugram|noida|coimbatore|telangana|new delhi", place or "", re.I))


def for_a_coming_batch(title, text):
    """True when a posting names a batch that hasn't graduated yet ("2027 Campus Hire"): those stay open for months."""
    named = assess(title, text)["batch"] if re.search(r"20\d\d", text or "") else ""
    return bool(coming_years(named + (" " + title if looks_early(title) else "")))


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


def board_of(url):
    """The job board a posting is on, as its reader takes it ("keka:acme"), or "" when the address doesn't tell."""
    p = urlparse(url or "")
    host, path = p.netloc.lower(), [x for x in p.path.split("/") if x]
    low = [x.lower() for x in path]
    if host.endswith(".keka.com"):
        return f"keka:{host[:-9]}"
    if re.search(r"\.zohorecruit\.[a-z.]+$", host) or re.match(r"/jobs/careers/\d{12,}", p.path, re.I):
        return f"zohorecruit:{host}"
    if host.endswith(".myworkdayjobs.com") and "job" in low[1:]:
        return f"workday:{host}|{host.split('.')[0]}|{path[low.index('job', 1) - 1]}"
    if host.endswith(".recruitee.com") or low[:1] == ["o"]:
        return f"recruitee:{host}"
    if host.endswith(".oraclecloud.com") and "sites" in low[:-1]:
        return f"oracle:{host}|{path[low.index('sites') + 1]}"
    if re.match(r"/careers/job/\d{6,}", p.path):
        return f"eightfold:{host}"
    if re.match(r"(?:/[\w-]+)?/job/[^/]+/\d{5,}/?$", p.path):
        return f"successfactors:{host}"
    m = re.match(r"(/[a-z]{2,8}/[a-z]{2})/job/[^/]+/?$", p.path)
    if m:
        return f"phenom:{host}{m[1]}"
    for kind, site in (("greenhouse", "greenhouse.io"), ("lever", "jobs.lever.co"), ("ashby", "jobs.ashbyhq.com"), ("smartrecruiters", "jobs.smartrecruiters.com"),
                       ("gem", "jobs.gem.com"), ("workable", "apply.workable.com")):
        if (host == site or host.endswith("." + site)) and path and low[0] not in ("embed", "j"):
            return f"{kind}:{path[0]}"
    return ""


def _board_key(spec):
    """One way to write a job board's address: some of Zoho Recruit's have two (acme, acme.zohorecruit.in)."""
    return re.sub(r"\.zohorecruit\.(in|com)$", "", spec.lower())


class FresherRoles:
    """Picks the fresher-level roles out of any list of postings, by one set of rules. A role that is there twice counts once."""

    def __init__(self, cfg, boards=None):
        self.cfg, self.jobs, self.seen, self.asks = cfg, [], {}, functools.lru_cache(None)(brief)
        self.boards = {} if boards is None else boards  # job boards with roles like these: "keka:acme" -> [company, last day it had one for freshers]
        self.spelled = {b.lower(): b for b in self.boards}
        self.place = places(cfg["cities"], cfg)
        self.counts, self.unsure = {}, {}  # company -> {job system: [openings in the cities, those in tech, the cities of these]}; company -> its AI, data and software roles that don't say who can apply
        self.excludes = [x.lower() for x in cfg["exclude_title_words"]]
        known, spelled = company_names(cfg), {}

        def name_of(company):
            name = tidy_company(company, known)
            return spelled.setdefault(_plain(name) or name, name)  # "ACME LABS" and "Acme Labs" are one
        self.name_of = functools.lru_cache(None)(name_of)
        self.listed = {*company_parks(cfg), *cfg["companies"]}
        self.own_boards = {_board_key(a): n for n, c in cfg["companies"].items() for a in c.get("ats") or []}
        self.same = {}  # see same_board()
        days = cfg.get("max_posting_age_days", 120)
        self.oldest, self.oldest_ours, self.oldest_coming = (today() - dt.timedelta(days=n) for n in ((cfg.get("open_jobs") or {}).get("max_age_days", days), days, COMING_BATCH_DAYS))

    def saw(self, j, company, fits=False):
        """Remembers the job board that a posting is on."""
        board = j.get("board") or board_of(j["apply_url"])
        if board:
            seen = self.boards.setdefault(self.spelled.setdefault(board.lower(), board), [company, ""])
            seen[1] = today().isoformat() if fits else seen[1]

    def same_board(self, company, ours):
        """What to call a company of the open jobs list whose posting is on the job board of `ours`, one of our companies: "SPGI"
        there is S&P Global. A name that is on our lists itself stays (Elsevier's jobs are on its parent's board)."""
        if self.name_of(company) in self.listed:
            return company
        self.same[company] = ours if self.same.get(company, ours) == ours else ""  # a name that postings on other boards have too ("Careers") tells nothing
        return ours or company

    def count(self, kind, company, location, openings, tech, india=False):
        """Notes how many openings a company has in a place on one job system, and how many of them are in tech."""
        hit, label = self.place(location, india)
        if label and company and not _AGENCY.search(company):
            seen = self.counts.setdefault(self.same.get(company) or self.name_of(company), {}).setdefault(kind, [0, 0, set()])
            seen[0], seen[1] = seen[0] + openings, seen[1] + tech
            seen[2].update(hit if tech else ())

    def checked(self):
        """What was found of each company: {name: [openings in the cities, those in tech, AI, data and software roles that don't say who can apply (each once), the newest of these, the cities with tech openings]}"""
        out = {}
        for c in sorted({*self.counts, *self.unsure}):
            # the list often has the same openings twice, from the company's site and from the job system behind it (Uber): the longer one counts
            found = list(self.counts.get(c, {}).values()) or [(0, 0, ())]
            openings, tech, where = max(x[0] for x in found), max(x[1] for x in found), {city for x in found for city in x[2]}
            unsure = sorted(self.unsure.get(c, ()), key=lambda x: x[3], reverse=True)
            out[c] = [openings, tech, len(unsure), unsure[:UNSURE_SHOWN], sorted(where)]
        return out

    def look(self, title, location, india=False):
        """(role family or None, whether only its text can tell that it suits a fresher, cities, place)"""
        hit, label = self.place(location, india)
        role = (match_role(title, self.cfg["roles"], self.excludes) or fresher_role(title, self.excludes)) if label else None
        by_text = bool(label and not role and tech_family(title) and not office_work(title, self.excludes))  # "Firmware Engineer"
        return tech_family(title) if by_text else role, by_text, hit, label

    def worth_opening(self, j, early_only=False):
        """Whether a posting may be a fresher-level role, as far as its title, place and date tell."""
        title, day = j["title"], j.get("posted")
        if _SENIOR_T.search(title) or (early_only and not looks_early(title)) or (day and day < (self.oldest_coming if looks_early(title) else self.oldest)):
            return False
        if j.get("_loc_pending") or (j.get("_india_only") and re.match(r"\d+ locations?$", j["location"].strip(), re.I)):  # the place is on its own page
            return bool(match_role(title, self.cfg["roles"], self.excludes) or fresher_role(title, self.excludes))
        return bool(self.look(title, j["location"], j.get("_india_only"))[0])

    def add(self, j, company, owner=None, day=None):
        """Adds a posting, with its text, when it is a fresher-level role in one of the cities. Of `owner`, one of the config's
        companies, every opening is added. `day`: when a posting without a date was first seen. True when it suits a fresher."""
        title, text, day = j["title"], j["description"], j["posted"] or day
        role, by_text, hit, label = self.look(title, j["location"], j.get("_india_only"))
        if label and not role:  # "Technical Analyst": its text may tell more
            role = by_its_text(title, text, self.excludes)
            by_text = bool(role)
        vague = role == "?" or (not says_software(title) and (not owner or re.search(r"\bassociate engineer\b", title, re.I)))
        if not role or (vague and not about_software(text)) or other_work(title, text):
            return False
        self.saw(j, company)
        if label == NO_CITY and (named := city_it_names(title, text, self.cfg["cities"])):
            hit, label = named, ", ".join(named)
        # one job on two career sites, or listed per city. Many companies open every posting with the same long
        # introduction, so what it asks for has to match too
        alike = self.seen.setdefault((_plain(title), _plain(text)[:600]), {})
        twin = next((x for x in alike if x == text or self.asks(x) == self.asks(text)), None)
        if twin:
            job = alike[twin]
            if isinstance(job, list) and day and day.isoformat() > job[3]:  # it doesn't say who can apply: the newest copy is named
                job[1:] = [label, j["apply_url"], day.isoformat()]
            elif isinstance(job, dict):
                job["cities"] = job["cities"] + [c for c in hit if c not in job["cities"]]
                job["where"] = ", ".join(job["cities"]) or job["where"]
            return False
        old = bool(day and day < self.oldest) and not (day >= self.oldest_coming and for_a_coming_batch(title, text))
        if (old and not (owner and day >= self.oldest_ours)) or has_ended(j) or scam_flags((title + " " + text).lower()):
            return False
        alike[text] = None
        if old:
            fits = False
        elif by_text:
            fits = _best_fit(title, text, degree_level="bachelor", experience_years=0)["fit"] == "Apply"
        else:
            verdict = _best_fit(title, text, degree_level="master", experience_years=1)
            fits = verdict["fit"] == "Apply" or verdict["fit"] == "Stretch" and says_early(title, text) or verdict["why"].startswith(SEEMS_JUNIOR)
            if not fits and not owner and verdict["fit"] == "Maybe":
                alike[text] = [title, label, j["apply_url"], day.isoformat() if day else ""]
                self.unsure.setdefault(self.name_of(company), []).append(alike[text])
        if fits:
            self.saw(j, company, True)
        if not fits and (by_text or not owner):
            return False
        alike[text] = dict({k: v for k, v in j.items() if k in ("title", "location", "url", "apply_url", "posted", "closes", "source", "via", "board", "_wd_resp")}, description=text[:12000],
                           company=owner or self.name_of(company), cities=hit, where=label, role_family=(tech_family(title) or OTHER_TECH) if role == "?" else role,
                           _fits=fits, _standin=bool(owner), **({"by_text": True} if by_text else {}), **({"first_seen": day.isoformat()} if day and not j["posted"] else {}))
        self.jobs.append(alike[text])
        return fits


def read_dataset(cfg, log=print, pick=None, read=()):
    """Fresher-level roles in every city and role of the config, from Stapply's files: (jobs, run log rows). Of the
    config's own Workday companies it brings every opening, marked `_standin` (and `_fits` when it suits a fresher):
    Workday often refuses cloud servers, and these then stand in for the company's own list. The roles are added to
    `pick`, except those on the boards in `read`: those were read directly today."""
    pick = pick or FresherRoles(cfg)
    try:
        import duckdb
    except ModuleNotFoundError:
        return pick.jobs, [_open_jobs_row("open_jobs", "not read", note="needs the duckdb package: py -m pip install duckdb")]
    except (ImportError, OSError) as e:  # Windows can block a package it doesn't know yet
        return pick.jobs, [_open_jobs_row("open_jobs", "not read", note=f"the duckdb package couldn't start: {str(e)[:120]}")]
    opts, cities_kw = cfg.get("open_jobs") or {}, cfg["cities"]
    try:
        manifest = get(OPEN_JOBS_URL).json()
        files, stale = manifest["by_ats"], manifest.get("stale_sources") or {}
        made = parse_date(manifest.get("generated_at"))
        if made and (today() - made).days > OPEN_JOBS_DAYS:  # the whole list has stopped
            return pick.jobs, [_open_jobs_row("open_jobs", "not read", note=f"Stapply's list hasn't been refreshed since {_day(made.isoformat())}")]
        db = duckdb.connect()
    except Exception as e:  # the list is an extra: a problem with it must not stop the run
        return pick.jobs, [_open_jobs_row("open_jobs", "error", note=f"{type(e).__name__}: {str(e)[:120]}")]
    words = _as_titled([k for kws in cfg["roles"].values() for k in kws])
    title_sql, batches = "replace(title, '_', ' ')", f"({today().year}|{today().year + 1})"  # PwC: "IN_Intern_Java Developer_Advisory"
    # the country alone doesn't tell (see _in_india()), and neither do the names of the cities: where_label() decides
    where = ["(country_iso = 'IN' OR regexp_matches(location, ?))",
             f"(regexp_matches({title_sql}, ?) OR (regexp_matches(coalesce(description, ''), ?) AND len(list_distinct(regexp_extract_all(lower(coalesce(description, '')), ?))) >= 3))",  # see by_its_text()
             f"NOT regexp_matches({title_sql}, ?)",
             f"(posted_at IS NULL OR try_cast(posted_at AS TIMESTAMP) >= ? OR (try_cast(posted_at AS TIMESTAMP) >= ? AND regexp_matches({title_sql} || ' ' || coalesce(description, ''), ?)))",
             f"(regexp_matches({title_sql}, ?) OR regexp_matches(coalesce(description, ''), ?) OR NOT regexp_matches(coalesce(description, ''), ?) OR %s)"]
    entry = _ENTRY_TEXT.replace("BATCH_YEARS", batches)
    args = [r"(?i)\b(india|" + "|".join(re.escape(k) for kws in cities_kw.values() for k in kws) + r")\b", rf"(?i)(\b{words}\b|{EARLY_TITLE}|{_TECH_SQL})",
            entry, "|".join(rx.pattern for rx in (_SOFTWARE, _SOFTWARE_TOO)), _SENIOR_SQL, pick.oldest.isoformat(), pick.oldest_coming.isoformat(), batches,
            rf"(?i:{EARLY_TITLE})|\b(I|1|{batches})\b", entry, _YEARS_SQL]
    rows = []
    for kind in opts.get("kinds") or OPEN_JOBS_KINDS:
        meta = files.get(kind)
        if not meta:
            continue
        if kind in stale:  # its jobs may have closed since
            rows.append(_open_jobs_row(kind, "not read", note=f"Stapply's copy hasn't been refreshed since {_day(stale[kind])}"))
            continue
        cols = set(meta.get("columns") or [])
        years = "try_cast(experience AS DOUBLE) <= 1" if "experience" in cols else "false"
        ours, wanted, values = our_workday_sites(cfg) if kind == "workday" else {}, " AND ".join(where) % years, args
        if ours:
            wanted = (f"{' AND '.join(where[:2])} AND (({' AND '.join(where[2:]) % years}) OR (list_contains(?, split_part(url, '/', 3)) "
                      "AND (posted_at IS NULL OR try_cast(posted_at AS TIMESTAMP) >= ?)))")
            values = args + [list(ours), pick.oldest_ours.isoformat()]
        want = ["title", "company", "location", "country_iso", "posted_at", "uuid", "url", "apply_url", "description", "experience", "application_deadline"]
        try:
            found = db.execute(f"SELECT {', '.join(f'CAST({c} AS VARCHAR)' if c in cols else 'NULL' for c in want)} FROM read_parquet('{meta['parquet']}') "
                               f"WHERE {wanted}" + (" AND coalesce(is_stale, false) = false" if "is_stale" in cols else ""), values).fetchall()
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
            if not link.startswith("https://") or not text or (_AGENCY.search(company or "") and not owner) or not _in_india(iso, location):
                continue
            board = board_of(link)
            company = pick.same_board(company, owner or pick.own_boards.get(_board_key(board)))
            if read and board.lower() in read:
                continue
            text = strip_html(text) if re.search(r"<\w+[^>]*>", text) else text
            if exp and (exp, kind) != ("0", "darwinbox"):  # Darwinbox gives 0 when nobody filled it in
                text = f"Experience: {_years(exp)}\n{text}"
            given = parse_date(posted)  # some systems (SuccessFactors) give no date: use the day the list first had the job
            day = given or (dt.datetime.fromtimestamp(int(uid.replace("-", "")[:12], 16) / 1000, dt.timezone.utc).date() if uid and uid[14:15] == "7" else None)
            n += pick.add(dict(title=title, location=location, url=url or link, apply_url=link, posted=given, closes=closes, description=text,
                               source=f"{OPEN_JOBS_KINDS.get(kind, kind)}, via Stapply", via=f"stapply:{kind}", _india_only=iso == "IN"), company, owner, day)
        rows.append(_open_jobs_row(kind, "ok", len(found), n))
        log(f"  {'Open jobs list':<28} {kind:<15} {len(found):>4} jobs, {n} match")
        try:  # how many openings each company has here, so that the page can say who was checked
            for iso, *row in db.execute(f"SELECT country_iso, company, location, count(*), count(*) FILTER (WHERE regexp_matches({title_sql}, ?)) FROM read_parquet('{meta['parquet']}') WHERE {where[0]}" + (
                    " AND coalesce(is_stale, false) = false" if "is_stale" in cols else "") + " GROUP BY ALL", [rf"(?i)(\b({words})\b|{_TECH_SQL})"] + args[:1]).fetchall():
                if _in_india(iso, row[1]):
                    pick.count(kind, *row, iso == "IN")
        except Exception as e:
            log(f"  Couldn't count the openings in {kind}: {type(e).__name__}: {str(e)[:120]}")
    return pick.jobs, rows


# The backup. Most fresher roles come through the open jobs list, so they would go with it if it ever stopped. The app
# remembers the job boards where it has seen such roles, and reads them itself for each job system the list doesn't bring.
BOARDS_FILE = "known_boards.json"
BOARD_NOTES_FILE = "board_notes.json"  # postings of those boards that needn't be opened again soon
BOARD_SYSTEMS = {"keka": "keka", "zoho_recruit": "zohorecruit", **{k: k for k in (  # the list's name for a job system -> its reader here
    "workday", "successfactors", "oracle", "phenom", "eightfold", "smartrecruiters", "greenhouse", "lever", "ashby", "workable", "recruitee", "gem")}}
ALWAYS_READ = ("keka", "zoho_recruit")  # by the website's run: their own boards are ahead of the list, and give the years asked in full
BOARDS_MINUTES = 12
BOARD_PAGES = 60  # postings of one job board opened in a run, for the lists without texts: the early-career ones first, then the newest


def known_boards(data_dir):
    """The job boards seen with fresher-level roles, as FresherRoles keeps them. Some come with the app; each run adds to its own copy."""
    def seen(v):
        company, _, last = v.rpartition(" | ")
        return [company, dt.date.fromisoformat(last).isoformat() if last else ""]
    out = _entries(os.path.join(HERE, BOARDS_FILE), seen)
    for board, (company, last) in _entries(os.path.join(data_dir, BOARDS_FILE), seen).items():
        out[board] = [company, max(last, (out.get(board) or ["", ""])[1])]
    return out


def says_early(title, text):
    """Whether a posting's title or text has any sign that it's for people who start out. What the open jobs list is asked for, too."""
    title, batches = title.replace("_", " "), f"({today().year}|{today().year + 1})"
    return bool(re.search(rf"(?i:{EARLY_TITLE})|\b(I|1|{batches})\b", title) or re.search(_ENTRY_TEXT.replace("BATCH_YEARS", batches), text)
                or re.search(r"(?i)^Experience: ?(0|1|fresher)\b", text))


def read_boards(cfg, pick, systems, log=print, progress=None, minutes=BOARDS_MINUTES, notes=None):
    """Reads the known job boards of these job systems and adds their fresher-level roles to `pick`. Returns the run log rows and
    the boards that were read in full. Boards with such a role in the last month come first; when the time is up, the rest wait.
    `notes` is what earlier runs learned from postings' own pages: {link: [the day it opened, or "" when it isn't for people who
    start out, the day of the note]}. Those that are old or not for freshers aren't opened again, so each run gets further."""
    notes = {} if notes is None else notes
    names = {BOARD_SYSTEMS[k]: k for k in systems}
    todo = [(b, *seen) for b, seen in pick.boards.items() if b.partition(":")[0] in names and _board_key(b) not in pick.own_boards]  # those are read with the companies' own feeds
    lately, turn = (today() - dt.timedelta(days=30)).isoformat(), today().toordinal() * 997
    todo.sort(key=lambda t: (t[2] < lately, (zlib.crc32(t[0].encode()) + turn) % 1009))  # in another order each day, so a short time limit isn't always for the same ones
    stop, turns, read = time.monotonic() + minutes * 60, WorkdayTurns(), set()

    def one(board):
        """(the board's jobs, those worth a look with their texts, whether some couldn't be read)"""
        kind, _, slug = board.partition(":")
        if time.monotonic() > stop:
            return [], [], None
        jobs = fetch_workday(slug, cfg["cities"], turns) if kind == "workday" else FETCHERS[kind](slug)
        good, missed, pages, look = [], isinstance(jobs, PartOfAList), 0, []
        for j in filter(None, map(sound, jobs or [])):
            undated, note = j["posted"] is None, notes.get(j["apply_url"])
            if note and not note[0]:
                continue
            if note and undated:
                j["posted"], note[1] = parse_date(note[0]), today().isoformat()
            if pick.worth_opening(j, early_only=kind == "workday"):  # (Workday allows too few requests for the others)
                look.append((j, undated))
        look.sort(key=lambda x: (not looks_early(x[0]["title"]), -(x[0]["posted"] or today()).toordinal()))
        for j, undated in look:
            if j.get("_detail") or not j["description"]:
                pages += 1
                if pages > BOARD_PAGES or time.monotonic() > stop:
                    missed = True
                    continue
                try:
                    read_text(j, turns)
                    j = sound(j)
                except Exception:  # one page that can't be read
                    missed = True
                    continue
                if j["description"] and not says_early(j["title"], j["description"]) and not reads_junior(j["description"]):
                    notes[j["apply_url"]] = ["", today().isoformat()]
                elif undated and j["posted"]:
                    notes[j["apply_url"]] = [j["posted"].isoformat(), today().isoformat()]
            status, info = j.get("_wd_resp") or (200, {})
            missed = missed or status == 429
            if j["description"] and info.get("canApply") is not False:
                good.append(j)
        return jobs or [], good, missed

    tally = {names[k]: dict(boards=0, read=0, waiting=0, jobs=0, matched=0, problem="") for k in names}
    pools = {k: ThreadPoolExecutor(max_workers=n) for k, n in (("", 16), ("workday", 3), ("workable", 2))}
    try:
        futs = {pools[board.partition(":")[0] if board.partition(":")[0] in pools else ""].submit(one, board): (board, company) for board, company, _ in todo}
        for done, fut in enumerate(as_completed(futs), 1):
            board, company = futs[fut]
            t = tally[names[board.partition(":")[0]]]
            t["boards"] += 1
            try:
                listed, good, missed = fut.result()
            except Exception as e:  # one broken board must not stop the rest
                listed, good, missed, t["problem"] = [], [], True, f"{type(e).__name__}: {str(e)[:120]}"
            t["waiting"] += missed is None
            if missed is False:
                t["read"] += 1
                if listed and not isinstance(listed, SearchResults):  # (a site that shows nothing at all is no proof that its jobs have closed)
                    read.add(board.lower())
            t["jobs"] += len(listed)
            for j in good:
                name = j.get("_company") or company
                if not _AGENCY.search(name):
                    t["matched"] += pick.add(dict(j, via=f"board:{names[board.partition(':')[0]]}", board=board), name)
            if progress:
                progress(done, len(todo))
    finally:
        for pool in pools.values():
            pool.shutdown(wait=False, cancel_futures=True)
    rows = []
    for kind, t in tally.items():
        if t["boards"]:
            note = f"{t['read']} of {t['boards']} job boards read directly" + (f"; {t['waiting']} wait for the next run" if t["waiting"] else "")
            rows.append(dict(_open_jobs_row(kind, "ok" if t["read"] else "error", t["jobs"], t["matched"], note if t["read"] else t["problem"] or note), company="Known job boards"))
            log(f"  {'Known job boards':<28} {kind:<15} {t['jobs']:>4} jobs, {t['matched']} match ({note})")
    return rows, read


def _checked_row(v):
    """One company's numbers as FresherRoles.checked() gives them, from a saved file."""
    openings, tech, unsure, newest, where = v
    return [int(openings), int(tech), int(unsure), [[one_line(title, 300), one_line(place, 120), as_link(link), one_line(day, 10)] for title, place, link, day in newest if as_link(link)],
            [one_line(c, 60) for c in where]]


def read_shared_list(url, checked=None):
    """The same roles from the small file that the website's daily run shares: (jobs, run log rows, job systems it covers).
    What it found of each company goes into `checked`."""
    row = lambda *a, **k: dict(_open_jobs_row("shared list", *a, **k), source="Shared list")  # noqa: E731
    r = None
    try:
        r = get(url)
        shared = r.json()
        jobs = [dict(j, posted=parse_date(j["posted"]), _fits=fits, _standin=not fits or bool(j.get("standin")))
                for part, fits in (("jobs", True), ("others", False)) for j in _each(shared.get(part) or [], saved_job)
                if j and j.get("company") and j.get("where") and j.get("role_family") and "cities" in j]
        made = dt.date.fromisoformat(shared["date"])
        systems = [x for x in shared.get("read") or [] if isinstance(x, str)]
    except Exception as e:
        refused = r is not None and r.status_code != 200
        return [], [row("error", note=f"HTTP {r.status_code}" if refused else f"{type(e).__name__}: {str(e)[:120]}")], []
    if (today() - made).days > 2:  # the website's run has stopped, so these may have closed
        return [], [row("not read", len(jobs), note=f"the website's list hasn't been refreshed since {_day(shared['date'])}")], []
    for name, v in (shared.get("checked") or {}).items() if checked is not None and isinstance(shared.get("checked"), dict) else ():
        try:
            checked[one_line(name, 120)] = _checked_row(v)
        except (TypeError, ValueError):  # one odd entry
            continue
    return jobs, [row("ok", len(jobs), note=f"made by the website's run on {_day(shared['date'])}")], systems


def share_open_jobs(jobs, covered, path, checked=None):
    """Write what read_shared_list() reads: each role with only the part of its posting that decides who can apply. The
    fresher-level ones are `jobs`; `others` are the rest at the config's Workday companies, except senior titles. `covered`:
    the job systems and boards they were read from. `checked`: what was found of each company."""
    keep = ("title", "company", "location", "cities", "where", "role_family", "url", "apply_url", "first_seen", "closes", "source", "via", "board", "by_text")
    def tidy(j):
        return dict({k: j[k] for k in keep if k in j}, posted=j["posted"].isoformat() if j["posted"] else None, description=brief(j["description"], j["title"]), **({"standin": True} if j.get("_standin") else {}))
    out = dict(about="Fresher-level openings in Indian cities from Stapply's public-domain job dataset (github.com/kalil0321/ats-scrapers) and companies' own job boards, picked by Job Finder",
               date=today().isoformat(), read=list(covered), jobs=[tidy(j) for j in jobs if j.get("_fits", True)],
               others=[tidy(j) for j in jobs if not j.get("_fits", True) and not _SENIOR_T.search(j["title"])], checked=checked or {})
    _save_json(path, out, ensure_ascii=False, separators=(",", ":"))


def read_open_jobs(cfg, cities, role_of, profile, data_dir, log=print, refused=(), progress=None, checked=None, searched=()):
    """This run's fresher roles from the open jobs list, and from the known job boards of the systems it doesn't bring today:
    (jobs, run log rows, the job systems and boards read). Each is judged by its own text for this profile, and only Apply,
    Stretch and those that read like a junior role are kept. Of the companies in `refused`, whose own list couldn't be read
    today, every opening is kept: the best ones first, and only those are checked one by one. Of those in `searched`, whose
    own list is too long to read whole, openings that name no years are kept too. What was found of each company goes into
    `checked`, a dictionary."""
    checked = {} if checked is None else checked
    opts = cfg["open_jobs"]
    pick = FresherRoles(cfg, known_boards(data_dir) if opts.get("known_boards") else None)
    month_ago = (today() - dt.timedelta(days=30)).isoformat()
    notes = _entries(os.path.join(data_dir, BOARD_NOTES_FILE), lambda v: [v[0] and dt.date.fromisoformat(v[0]).isoformat(), v[1]] if len(v) == 2 and v[1] > month_ago else None)

    asked = []

    def directly(systems):
        if not opts.get("known_boards") or not systems:
            return [], []
        asked.extend(systems)
        more, read = read_boards(cfg, pick, systems, log, progress, notes=notes)
        return more, sorted(read)

    if opts.get("read_dataset"):
        rows, covered = directly(ALWAYS_READ)
        jobs, done = read_dataset(cfg, log, pick, set(covered))
        rows, covered = rows + done, covered + [r["feed"] for r in done if r["status"] == "ok"]
        checked.update(pick.checked())
    elif opts.get("url"):
        jobs, rows, covered = read_shared_list(opts["url"], checked)
        for j in jobs:
            pick.saw(j, j["company"], j["_fits"])
    else:
        return [], [], []
    missing = [k for k, reader in BOARD_SYSTEMS.items() if k not in asked + covered and not any(c.startswith(reader + ":") for c in covered)]
    more, read = directly(missing)
    rows, covered = rows + more, covered + read
    listed = {id(j) for j in jobs}
    if jobs is not pick.jobs:
        jobs = jobs + pick.jobs
        if more and rows[0]["status"] != "ok":
            rows[0]["note"] += "; the app read the job boards itself instead"
    try:
        if opts.get("read_dataset") and covered:  # nothing could be read: the last list is better than an empty one
            share_open_jobs(jobs, covered, os.path.join(data_dir, OPEN_JOBS_FILE), checked)
        if opts.get("known_boards"):
            _save_json(os.path.join(data_dir, BOARDS_FILE), {b: " | ".join(seen) for b, seen in sorted(pick.boards.items())}, ensure_ascii=False, indent=0)
            _save_json(os.path.join(data_dir, BOARD_NOTES_FILE), notes, indent=0)
    except OSError as e:
        log(f"  Couldn't save the list of fresher roles: {e.strerror}")
    mine = []
    for j in jobs:
        j["cities"] = [c for c in j["cities"] if c in cities]
        if not (role_of(j["title"]) or (j.get("by_text") and role_of(j["title"], j["role_family"]))) or has_ended(j) or not (j["cities"] or j["where"] in (REMOTE, NO_CITY)):
            continue
        if workday_api(j["url"]):
            j["wd_detail"] = workday_api(j["url"])  # one gentle check with the company itself
        j["where"] = ", ".join(j["cities"]) or j["where"]
        verdict = assess(j["title"], j["description"], profile)
        good = (verdict["fit"] in ("Apply", "Stretch") or verdict["why"].startswith(SEEMS_JUNIOR)) and not bank_associate(dict(verdict, company=j["company"], title=j["title"]))
        missed = bool(j.get("_standin")) and j["company"] in searched and verdict["fit"] == "Maybe"  # a search by role words can miss it (Genpact)
        j["_standin"] = bool(j.get("_standin")) and j["company"] in refused
        if j["_standin"] or missed or (good and j.get("_fits", True)):
            j["_no_check"], j["_order"] = not (good or missed), FITS.index(verdict["fit"])
            mine.append(j)
    mine.sort(key=lambda j: (j["_no_check"], j["_order"]))
    if not opts.get("read_dataset"):
        rows[0]["matched"] = sum(id(j) in listed for j in mine)
        log(f"  {'Open jobs list':<28} {'shared list':<15} {rows[0]['jobs_total']:>4} jobs, {rows[0]['matched']} match")
    return mine, rows, covered


def last_day(job):
    """The last day to apply, or "" when the company gives none. Workday takes a job down as its end date (`closes`)
    begins, not when that day is over: seven Indian jobs ending 23 Dec 2026 were gone at one minute past midnight."""
    return (dt.date.fromisoformat(job["closes"]) - dt.timedelta(days=1)).isoformat() if job.get("closes") else ""


def looks_early(title):
    """A title that may suit a fresher: intern, trainee, graduate, junior, associate, level I..."""
    return bool(_EARLY_T.search(title) or _INTAKE_T.search(title) or _ASSOC_T.search(title) or _LEVEL1_T.search(title))


_DRIVE_DAY = re.compile(r"\b(\d{1,2})(?:st|nd|rd|th)?(?:\s+of)?[\s-]+(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\b", re.I)


def drive_over(job):
    """True when the walk-in day in the title is over: "Walk In Drive - Trainee RPA Developer (1st October)"."""
    title, posted = job.get("title") or "", str(job.get("posted") or "")[:10]
    days = _DRIVE_DAY.findall(title) if re.search(r"\bwalk[- ]?ins?\b|\bdrive\b", title, re.I) else []
    if not days or not re.match(r"\d{4}-\d\d-\d\d$", posted):
        return False
    try:
        day = max(dt.date(int(posted[:4]), "jan feb mar apr may jun jul aug sep oct nov dec".split().index(m.lower()) + 1, int(d)) for d, m in days)
        return dt.date.fromisoformat(posted) <= day < today()
    except ValueError:  # "31 Nov"
        return False


def has_ended(job):
    """True once the last day to apply, or the walk-in day, is over."""
    return bool(job.get("closes")) and last_day(job) < today().isoformat() or drive_over(job)


def off_the_open_list(job, covered):
    """True for a role known from the open jobs list, or from a board read directly, that is no longer there: it has closed.
    `covered`: the job systems and boards read today."""
    how, _, kind = (job.get("via") or "").partition(":")
    return bool(how) and (how == "stapply" and kind in covered or (job.get("board") or board_of(job.get("apply_url"))).lower() in covered)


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


def plain_note(note):
    """A run-log error in plain words."""
    note = note or ""
    m = re.search(r"HTTP (\d{3})", note)
    if m:
        refused = "The job site turns away automated checks"
        return {"401": refused, "403": refused, "429": "The job site asked for fewer requests: it's tried again on the next run"}.get(m.group(1), f"The job site answered with an error ({m.group(1)})")
    if re.search(r"ProxyError|ConnectionError|SSLError|Max retries", note):
        return "Couldn't connect to the job site"
    if "is down today" in note:
        return "The job site is down today"
    if "Timeout" in note or "timed out" in note:
        return "The job site took too long to answer"
    if note.startswith("TooMuch"):
        return "The job site sent far more than a job list ever is"
    return "Couldn't read the job site" if re.search(r"\b\w+(?:Error|Exception|Redirects|URL)\b", note) else note


def has_closed(job, runlog):
    """True when the company's full job list was read today and this job, known from an earlier run, is no longer on it.
    The link alone can't tell: many company pages open normally for a job that is gone."""
    source = (job.get("source") or "").split(" (")[0]
    return any(r["company"] == job.get("company") and FULL_FEEDS.get(r["source"]) == source and (
        r["status"] == "ok" or r["source"] == "smartrecruiters" and r["status"] == "not found")  # its answer for "none in India" as well
        for r in runlog)


# ----------------------------------------------------------------- the search
def company_parks(cfg):
    """company -> {city: [park, ...]} from tech_parks and other_offices."""
    out = {}
    for city, parks in (cfg.get("tech_parks") or {}).items():
        for p in parks:
            for c in p["companies"]:
                out.setdefault(c, {}).setdefault(city, []).append(p["park"])
    for city, comps in (cfg.get("other_offices") or {}).items():
        for c in comps:
            out.setdefault(c, {}).setdefault(city, [])
    return out


def linkedin_search(company, city):
    """LinkedIn job search for one company in one city ("": all of India), internship and entry level (a link only: LinkedIn forbids bots)."""
    name = re.sub(r"\s*\(.*?\)", "", company).strip() or company
    return (f"https://www.linkedin.com/jobs/search/?keywords={quote(name)}"
            f"&location={quote(city + ', India' if city else 'India')}&f_E=1%2C2")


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
    return ("https://www.linkedin.com/search/results/people/?keywords=" + quote(f'"{as_text(name)}"')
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
_BATCH_CTX = re.compile(r"batch|passing|pass(?:ed|ing)?[ -]?out|graduat|year of passing|\byop\b|eligib|class of|apprentice|"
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
    seen = _entries(path, lambda v: v if isinstance(v["sig"], str) and dt.date.fromisoformat(v["since"]) else None)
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
        try:
            _save_json(path, seen, indent=1)
        except OSError:
            pass
    order = {p["url"]: i for i, p in enumerate(progs)}
    return sorted(rows, key=lambda r: (not r["changed"], not r["status"].startswith("Names your batch"), order[r["url"]]))


PROBE_RECHECK_DAYS = 14  # a probed name that had no job board is skipped for this long
LOST_CONNECTION = ("ConnectionError", "ConnectTimeout", "ReadTimeout", "ProxyError", "SSLError", "ChunkedEncodingError")


def run_search(cfg, cities=None, roles=None, probe=True, data_dir=DATA_DIR, progress=None, log=print):
    """Runs the whole search. `progress(stage, done, total)` is only ever called from the calling thread."""
    os.makedirs(data_dir, exist_ok=True)
    for name in os.listdir(data_dir):  # what is left of a save that was cut short
        path = os.path.join(data_dir, name)
        try:
            if name.endswith(".tmp") and time.time() - os.path.getmtime(path) > 86400:
                os.remove(path)
        except OSError:
            pass
    started = dt.datetime.now()
    cities = [c for c in (cities or list(cfg["cities"])) if c in cfg["cities"]]
    cities_kw = {c: cfg["cities"][c] for c in cities}
    role_cfg = {r: kws for r, kws in cfg["roles"].items() if not roles or r in roles}
    excludes = [x.lower() for x in cfg["exclude_title_words"]]
    parks_of = company_parks(cfg)
    profile = cfg.get("profile") or {}
    skip = profile.get("skip_companies") or []
    prog = progress or (lambda *a: None)

    def remember(name, data, **how):
        """Saves what later runs use. When that fails (the disk is full, say), this run's openings still count."""
        try:
            _save_json(os.path.join(data_dir, name), data, **how)
        except OSError as e:
            log(f"  Couldn't save {name}: {e.strerror}")

    def role_of(title, found=None):
        """A title's role family, when it's one you picked. `found`: the family where the posting's text had to tell."""
        role = match_role(title, role_cfg, excludes) or fresher_role(title, excludes) or found
        return role if role in role_cfg or (role in (OTHER_TECH, "?") and "Software Engineer" in role_cfg) else None

    # ---- fetch tasks
    tasks = []
    for name, c in cfg["companies"].items():
        for spec in c.get("ats") or []:
            kind, _, arg = spec.partition(":")
            tasks.append((name, kind, arg))
    known = {t[2].lower() for t in tasks}
    known_specs = {(t[1], t[2].lower()) for t in tasks}
    probe_cache = _entries(os.path.join(data_dir, "probe_cache.json"), lambda v: v if dt.date.fromisoformat(v["checked"]) and set(v["found"]) <= set(FETCHERS) else None)
    probes_skipped = 0
    cand_key = {}  # task -> probe-cache key, for job boards listed under board_candidates
    if probe:
        for slug in cfg.get("probe") or []:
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
            for slug in map(str, slugs if isinstance(slugs, (list, dict)) else []):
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
    turns, spoilt = WorkdayTurns(), {}  # spoilt: feed -> how many of its postings can't be read
    _silent.clear()

    def run(task):
        name, kind, arg = task
        try:
            if kind == "workday":
                jobs = fetch_workday(arg, cities_kw, turns)
            elif kind == "amazon":
                jobs = fetch_amazon([n for c in cities for n in site_names(c, "amazon")])
            else:
                jobs = FETCHERS[kind](arg)
            if jobs is not None:
                good = [j for j in map(sound, jobs) if j]
                spoilt[task], jobs[:] = len(jobs) - len(good), good
            return task, jobs, None
        except Exception as e:  # one broken feed must not stop the run
            return task, None, f"{type(e).__name__}: {str(e)[:120]}"

    place = places(cities_kw, cfg)
    runlog, raw, on_own = [], [], {}  # on_own: company -> [openings in the cities, those in tech], from its own job list
    searched = set()  # companies whose own list is too long to read whole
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

    probe_seen, lost, lost_kinds, cut_off = {}, 0, set(), 0

    def failed(err, key):
        """A refused name that never had a job board is left alone for two weeks, like one that isn't there."""
        return bool(err) and not (re.search(r"HTTP 40[13]$", err) and not (probe_cache.get(key) or {}).get("found"))

    for (name, kind, arg), jobs, err in results():
        done += 1
        prog("Reading company job feeds", done, len(tasks))
        if err:
            lost += 1
            lost_kinds.add(kind)
            cut_off += err.startswith(LOST_CONNECTION)
            # nothing at all can be read: stop here, or every opening found so far would be replaced by an empty list
            if lost == done and (cut_off == len(tasks) or (done >= 20 and len(lost_kinds) >= 3)):
                raise NoInternet("None of the job sites could be reached. Check your internet connection, then try again. (College and office "
                                 "networks sometimes block job sites.)" + (" The openings from your last search are kept." if os.path.exists(
                                     os.path.join(data_dir, "latest_results.json")) else ""))
        probed = name not in cfg["companies"]
        ckey = cand_key.get((name, kind, arg))
        if ckey:  # a candidate board is kept while it has jobs in one of the cities (or no stated place)
            ps = probe_seen.setdefault(ckey, {"errors": 0, "found": []})
            if failed(err, ckey):
                ps["errors"] += 1
            elif jobs and any(j.get("_loc_pending") or where_label(j["location"], cfg["cities"], cfg)[1] for j in jobs):
                ps["found"].append(kind)
        elif probed:
            ps = probe_seen.setdefault(arg.lower(), {"errors": 0, "found": []})
            if failed(err, arg.lower()):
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
        n_match, seen_of = 0, on_own.setdefault(display, [0, 0])
        for j in jobs:
            role = role_of(j["title"])
            hit, label = ([], "pending") if j.get("_loc_pending") else place(j["location"], j.get("_india_only"))  # pending: its place is only on its own page
            if label is None and j.get("_india_only") and re.match(r"^\d+ locations?$", j["location"].strip(), re.I):
                label = "pending"  # Workday "2 Locations": resolved from the job's own details below
            if label is None:
                continue
            if not role and role_of(j["title"], tech_family(j["title"]) or OTHER_TECH):  # not one of the role words: its text may say that it's for freshers
                role = by_its_text(j["title"], j.get("description"), excludes)
                j["by_text"] = bool(role)
            seen_of[0] += 1
            seen_of[1] += bool(role or tech_family(j["title"]))
            if not role:
                continue
            j.update(company=display, role_family=role, cities=hit, where=label)
            raw.append(j)
            n_match += 1
        if isinstance(jobs, SearchResults):
            searched.add(display)
        part, odd = isinstance(jobs, PartOfAList), spoilt.get((name, kind, arg))
        note = f"stopped part-way: {jobs.why}" if part else "auto-detected" if probed else ""
        if odd:
            note = "; ".join(x for x in (note, f"{odd} posting{'s' if odd > 1 else ''} couldn't be read") if x)
        runlog.append(dict(company=display, source=kind, feed=arg, status="partial" if part else "ok", jobs_total=len(jobs), matched=n_match, note=note))
        log(f"  {display:<28} {kind:<15} {len(jobs):>4} jobs, {n_match} match")

    for slug, ps in probe_seen.items():  # remember where each probed name has a job board (errors: try again next run)
        if not ps["errors"]:
            probe_cache[slug] = {"checked": today().isoformat(), "found": ps["found"]}
    remember("probe_cache.json", probe_cache, indent=1)
    if turns.groups:
        log(f"  Workday's answers: {turns.report()}")
    timings["Reading company job feeds"] = round(time.monotonic() - t_stage)
    t_stage = time.monotonic()

    # ---- fresher roles at companies these feeds don't cover
    covered, instead, on_list = set(), {}, {}  # job systems and boards read for the open jobs list today, companies it stands in for, and what it has of each
    if cfg.get("open_jobs"):
        prog("Reading the open jobs list", 0, 1)
        refused = {r["company"] for r in runlog if r["source"] == "workday" and r["status"] != "ok"}
        try:
            extra, rows, covered = read_open_jobs(cfg, cities, role_of, profile, data_dir, log=log, refused=refused, searched=searched, checked=on_list,
                                                  progress=lambda done, total: prog("Reading more job boards", done, total))
        except Exception as e:  # the list is an extra: a problem with it must not stop the run
            extra, rows, covered = [], [_open_jobs_row("open_jobs", "error", note=f"{type(e).__name__}: {str(e)[:120]}")], []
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
        covered = set(covered)
        prog("Reading the open jobs list", 1, 1)
        timings["Reading the open jobs list"] = round(time.monotonic() - t_stage)
        t_stage = time.monotonic()

    # ---- dedupe + age filter
    max_age = cfg.get("max_posting_age_days", 120)

    def too_old(j):
        age = (today() - j["posted"]).days if j["posted"] else 0
        return age > max_age and not (age <= COMING_BATCH_DAYS and for_a_coming_batch(j["title"], j.get("description")))
    seen, jobs = set(), []
    for j in raw:
        key = j["apply_url"] or j["url"]
        if key in seen:
            continue
        seen.add(key)
        if too_old(j) or drive_over(j):
            continue
        jobs.append(j)

    # ---- merge earlier runs (a feed can fail or rate-limit on any given day)
    cache = _entries(os.path.join(data_dir, "jobfinder_cache.json"), saved_job)

    def off_the_list(cj):
        """The open list stands in for this job's company today and doesn't have it. (It runs a day or two behind.)"""
        return cj.get("company") in instead and (cj.get("source") or "").startswith("Workday") and not cj.get("via") \
            and (cj.get("posted") or cj.get("first_seen") or "") < (today() - dt.timedelta(days=2)).isoformat()

    for key, cj in cache.items():
        if key in seen or has_closed(cj, runlog) or has_ended(cj) or off_the_list(cj):
            continue
        in_scope = bool(set(cj.get("cities") or []) & set(cities)) or \
            (not cj.get("cities") and cj.get("where") in (REMOTE, NO_CITY))
        if not in_scope or off_the_open_list(cj, covered):
            continue
        if not role_of(cj.get("title") or "", cj.get("by_text") and cj.get("role_family")):  # config changed since that run, or a role you didn't pick
            continue
        cj = dict(cj)
        cj["posted"] = dt.date.fromisoformat(cj["posted"]) if cj.get("posted") else None
        if too_old(cj):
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
        try:
            read_text(j)
        except Exception:  # its page can't be read today: the title and an earlier read still count
            pass
        j.update(sound(j) or {})
        return j

    def read_site(js):
        """One company's careers site: its pages one at a time, without hurry."""
        for j in js:
            detail(j)
            time.sleep(0 if _SENIOR_T.search(j["title"]) else CAREERS_GAP)
        return js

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
    since = (today() - dt.timedelta(days=WORKDAY_REREAD_DAYS)).isoformat()

    def usable(r):
        dates = [dt.date.fromisoformat(r[k]) for k in ("read_on", "closes", "posted") if r[k]]
        return r if dates and r["read_on"] > since and isinstance(r["description"], str) and isinstance(r["location"], str) else None
    read_before = _entries(os.path.join(data_dir, "workday_read.json"), usable)
    first, rest, done = {}, {}, 0
    for j in need:
        if not j.get("wd_detail"):
            continue
        if j.get("_wd_resp"):  # its board was read directly, just now
            done += 1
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
        careers = {}
        for j in need:
            if (j.get("_detail") or [""])[0] == "careers":
                careers.setdefault(urlparse(j["_detail"][1]).netloc, []).append(j)
        others = [ex.submit(read_site, js) for js in careers.values()] + [
            ex.submit(detail, j) for j in need if not j.get("wd_detail") and (j.get("_detail") or [""])[0] != "careers"]
        for sites, futs in ((first, []), (rest, others)):
            for fut in as_completed(futs + [submit(js) for js in sites.values()]):
                r = fut.result()
                done += len(r) if isinstance(r, list) else 1
                prog("Reading job details", done, len(need))
        again = [j for j in need if not j.get("wd_detail") and not j.get("description") and not j.get("_link")][:200]
        list(ex.map(detail, again))  # a page that fails once in a busy moment mostly opens a minute later
    for pool in pools.values():
        pool.shutdown()
    jobs = [j for j in jobs if not too_old(j)]  # some lists give no dates: a job's own page may show that it opened years ago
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
    remember("workday_read.json", read_before, indent=0)

    timings["Reading job details"] = round(time.monotonic() - t_stage)
    t_stage = time.monotonic()
    kept = []
    for j in jobs:
        if j.get("where") == "pending":
            hit, label = where_label(j["location"], cities_kw, cfg, j["location"] and j.get("_india_only"))
            before = (cache.get(j["apply_url"] or j["url"]) or {}).get("location")
            if label is None and before:  # its own page can't be read today: an earlier run saw where it is
                j["location"] = before
                hit, label = where_label(before, cities_kw, cfg, j.get("_india_only"))
            if label is None:
                continue
            j["cities"], j["where"] = hit, label
        text = j.get("description")
        if j.get("where") == NO_CITY and (named := city_it_names(j["title"], text, cities_kw)):
            j["cities"], j["where"] = named, ", ".join(named)
        if j.get("role_family") == "?" or (text and not j.get("via") and not says_software(j["title"]) and re.search(r"\bassociate engineer\b", j["title"], re.I)):
            if not about_software(text):  # the title doesn't say what the job is ("Graduate Engineer Trainee"): its text does
                continue
            j["role_family"] = (tech_family(j["title"]) or OTHER_TECH) if j["role_family"] == "?" else j["role_family"]
        if text and not j.get("via") and other_work(j["title"], text):  # (the open list's own texts are only extracts: it was checked there)
            continue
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
            j["link_status"], j["http"], j["link_note"] = j.get("_link") or check_source(j) or check_link(j["apply_url"] or j["url"])
        if "earlier run" not in j["source"] and j["link_status"] in ("NOT CHECKED", "UNREACHABLE"):
            j["link_status"] = "LIVE (in feed)"
            j["link_note"] = ("on today's list of open jobs; " if (j.get("via") or "").startswith("stapply") else "in the company's live job feed today; ") + j["link_note"]
        if "earlier run" in j["source"] and j["link_status"] in ("LIVE (in feed)", "NOT CHECKED", "UNREACHABLE"):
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
        futs = {ex.submit(verify, j): j for j in jobs}
        for i, fut in enumerate(as_completed(futs), 1):
            if fut.exception():  # one odd posting must not stop the run
                log(f"  Left out: {futs[fut]['company']}, {futs[fut]['title'][:60]}: {type(fut.exception()).__name__}: {str(fut.exception())[:100]}")
            else:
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
    # role -> [first seen, last seen]: a repeat posting of a role isn't new
    roles_seen = _entries(os.path.join(data_dir, "first_seen.json"), lambda v: v if len([dt.date.fromisoformat(x) for x in v]) == 2 else None)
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
    remember("first_seen.json", {k: v for k, v in roles_seen.items() if v[1] >= forget}, indent=0)

    # ---- save cache (keeps other cities' openings too)
    new_cache = {k: v for k, v in cache.items() if k not in seen}
    for j in jobs:
        if j["link_status"].startswith("LIVE") or j["link_status"] == "LIKELY LIVE":
            d = {k: v for k, v in j.items() if not k.startswith("_") and k != "description"}
            d["posted"] = j["posted"].isoformat() if j.get("posted") else None
            if j.get("description"):  # so a later run can re-check "Can you apply?" if the feed fails that day
                d["description"] = j["description"][:12000]
            new_cache[j["apply_url"] or j["url"]] = d
    remember("jobfinder_cache.json", new_cache, indent=1)

    # A company that seldom says how many years it wants (Xoriant: 48 roles) would bury the others. Some of its roles are
    # listed, those in the chosen roles first, then the newest. The rest are counted, like those of the open jobs list.
    vague, held_back = {}, {}
    for j in jobs:
        if j["fit"] == "Maybe" and j["why"].startswith(NO_YEARS):
            vague.setdefault(j["company"], []).append(j)
    for name, js in vague.items():
        js.sort(key=lambda j: (j["role_family"] == OTHER_TECH, -(j["posted"].toordinal() if j.get("posted") else 0)))
        if js[VAGUE_LISTED:]:
            held_back[name] = js[VAGUE_LISTED:]
    out = {id(j) for js in held_back.values() for j in js}
    jobs = [j for j in jobs if id(j) not in out]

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
    gone = {r["company"] for r in runlog if r["status"] == "not found"} - {r["company"] for r in runlog if r["status"] != "not found"}

    # what was looked at today, company by company: so that a search for one can say why it shows nothing
    troubled = {r["company"]: r for r in runlog if r["status"] == "error"}
    checked_rows = []
    for name in sorted({*on_own, *on_list, *(n for n in troubled if n in cfg["companies"])}, key=str.lower):
        own, listed_ = on_own.get(name) or [0, 0], on_list.get(name) or [0, 0, 0, [], []]
        unsure, rest = listed_, held_back.get(name, [])
        if own[0] or rest:  # from its own list, every opening is among the results, but for those held back above
            unsure = [0, 0, len(rest), [(j["title"], j["where"], j["apply_url"] or j["url"], j["posted"].isoformat() if j.get("posted") else "") for j in rest[:UNSURE_SHOWN]]]
        checked_rows.append(dict(company=name, openings=max(own[0], listed_[0]), tech=max(own[1], listed_[1]), unsure=unsure[2],
                                 newest=[dict(title=t, city=place, link=link, posted=day) for t, place, link, day in unsure[3]],
                                 note=plain_note(troubled[name]["note"]) if name in troubled and not own[0] and not listed_[0] else ""))

    def how_to_see(name, link):
        if cfg["companies"].get(name, {}).get("ats") and name not in gone or (on_list.get(name) or [0])[0]:
            return "Live job feed (auto)"
        return "Careers page (open the link)" if link else "LinkedIn search (open the link)"
    park_rows, park_lists = [], []
    for city in cities:
        for p in (cfg.get("tech_parks") or {}).get(city, []):
            for s in p.get("sources") or [{"name": "", "url": ""}]:
                park_lists.append(dict(city=city, park=p["park"], area=p["area"], top20=bool(p.get("top20")),
                                       companies=len(p["companies"]), list=p.get("list", ""),
                                       source=s.get("name", ""), url=s.get("url", "")))
            for comp in p["companies"] or ["(no tenant list found)"]:
                cc = cfg["companies"].get(comp, {})
                link = (cc.get("careers") or "").replace("{city}", quote(city))
                how = "" if comp.startswith("(") else how_to_see(comp, link)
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
            via = (["Tech park list"] if by_city[city] else []) + list(cc.get("found_via") or [])
            company_rows.append(dict(company=name, city=city, parks=", ".join(by_city[city]), how=how_to_see(name, link),
                                     link=link or linkedin_search(name, city), openings=live_count.get((name, city), 0),
                                     found_via="; ".join(via) or "Office list"))
    # and those that no list names, but that have openings there today: for you, or any in tech on the open jobs list
    listed = {(r["company"], r["city"]) for r in company_rows}
    for name, city in sorted({*live_count, *((n, c) for n, found in on_list.items() for c in found[4])}, key=lambda x: (x[0].lower(), x[1])):
        if (name, city) in listed or city not in cities:
            continue
        cc, n = cfg["companies"].get(name, {}), live_count.get((name, city), 0)
        link = (cc.get("careers") or "").replace("{city}", quote(city))
        company_rows.append(dict(company=name, city=city, parks="", how="Live job feed (auto)",
                                 link=link or linkedin_search(name, city), openings=n,
                                 found_via="; ".join(["Has openings here (job feed)" if n else "Has tech openings here (open jobs list)"] + list(cc.get("found_via") or []))))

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
                  companies=company_rows, checked=checked_rows, also={n: c["also"] for n, c in cfg["companies"].items() if c.get("also")}, programmes=programmes,
                  boards=boards, fresher_boards=fresher, seconds=int((dt.datetime.now() - started).total_seconds()), timings=timings,
                  probes_skipped=probes_skipped, profile={k: v for k, v in profile.items() if not k.startswith("_")})
    result = apply_skip(result, skip)  # marks them in the park and company lists
    try:
        _save_json(os.path.join(data_dir, "latest_results.json"), result, indent=1)
    except OSError as e:
        raise BadFile(f"The openings were found but couldn't be saved ({e.strerror}). Free some disk space, or close any program that has data/latest_results.json open, then search again.") from None
    live = sum(1 for j in out_jobs if j["link_status"].startswith("LIVE"))
    can = sum(1 for j in out_jobs if j["fit"] == "Apply" and j["link_status"].startswith(("LIVE", "LIKELY")))
    log(f"Done: {len(out_jobs)} openings ({live} live links, {can} you can apply to) in {result['seconds']}s")
    log("Time per stage: " + ", ".join(f"{k} {v}s" for k, v in timings.items()))
    return result


# ----------------------------------------------------------------- why a search shows nothing
_NO_NAME = {"india", "global", "us", "uk", "philippines", "karnataka", "guangzhou", "globe", "health", "apply", "experienced", "experienced professionals", "p", "i"}  # in brackets behind one


def called(name, also=()):
    """What people call a company, in lower case: "Optum (UnitedHealth Group)" is optum and unitedhealth group, "Acme (India)" only acme."""
    aside = [re.sub(r"(?i)^(?:formerly|by)\s+", "", x.strip()) for part in re.findall(r"\(([^)]*)\)", name) for x in re.split("[,/]", part)]
    return [x.strip().lower() for x in (re.sub(r"\s*\([^)]*\)", "", name), *(x for x in aside if x.lower() not in _NO_NAME), *also) if x.strip()]


def search_words(text):
    """What must all be found in an opening's company and title."""
    return [w for w in (text or "").lower().split() if w not in ("and", "&")]


_JOB_WORDS = {"job", "jobs", "career", "careers", "opening", "openings", "vacancy", "vacancies", "hiring"}
_FIRM_WORDS = {"india", "pvt", "private", "ltd", "limited", "inc"}


def asked(text, names, also=None):
    """A search without the words that say nothing here: "google jobs", and "google india" when Google is one of the companies
    `names` ("air india" stays)."""
    def cut(words, last):
        while len(words) > 1 and words[-1].rstrip(".,") in last:
            words = words[:-1]
        return words
    words = cut(search_words(text), _JOB_WORDS)
    name = " ".join(cut(words, _FIRM_WORDS))
    return name if name != " ".join(words) and any(meant(c, name, (also or {}).get(c) or ()) == 0 for c in names) else " ".join(words)


def _spaced(name):
    """Each word with only its letters and digits: "Johnson & Johnson" -> "johnson johnson"."""
    return " ".join(filter(None, map(_plain, re.split(r"[\s/_-]+", name))))


def meant(name, text, also=()):
    """How well a search means a company: 0 when it is just its name, 1 when the name starts with it, 2 when a later word does,
    3 when it only has the name in it, None when it doesn't. Spaces, signs and accents don't matter: "united health", "moodys"."""
    typed = " ".join(search_words(text))
    q = _spaced(typed)
    bare = q.replace(" ", "")

    def fits(n):
        s = _spaced(n)
        words, p = s.split(), s.replace(" ", "")
        if p == bare:
            return 0
        if len(bare) < 3:
            return 1 if len(typed) > 2 and n.startswith(typed) else 9  # "s&p"
        if p.startswith(bare):
            return 1
        if any("".join(words[i:]).startswith(bare) for i in range(1, len(words))):
            return 2
        return 3 if len(p) > 2 and f" {s} " in f" {q} " else 9
    best = min(map(fits, called(name, also)), default=9) if bare else 9
    return best if best < 9 else None


def to_search(name, also=()):
    """What a search for a company looks through: its names, and each again without spaces and signs."""
    return " ".join([name, *also, *(_plain(n) for n in (name, *also))]).lower()


def why_nothing(result, text, most=3):
    """Why a search for a company shows none of its openings: it was checked and has nothing for freshers, its job list couldn't be
    read, or nobody reads it. For the best matches to `text`: [{company, say, newest, links}]; [] when no company is called that."""
    also, day = result.get("also") or {}, _day(result["date"])
    listed, checked = {}, {r["company"]: r for r in result.get("checked") or []}
    for r in result.get("companies") or []:
        listed.setdefault(r["company"], r)
    found = [(meant(n, text, also.get(n) or ()), -(checked.get(n) or {}).get("openings", 0), n) for n in {*listed, *checked}]
    here, out = {}, []
    for j in result.get("jobs") or []:
        here[j["company"]] = here.get(j["company"], 0) + (j["fit"] != "Not eligible")
    for far, _, name in sorted(f for f in found if f[0] is not None)[:most]:
        row, seen = listed.get(name) or {}, checked.get(name)
        newest, links = [], [("Its entry-level jobs on LinkedIn", linkedin_search(name, ""))]
        if row.get("link") and "linkedin.com/jobs/search" not in row["link"]:
            links.insert(0, ("Its careers page", row["link"]))
        if row.get("how") == SKIPPED:
            say, links = "is on your skip list, so its openings are hidden. You can change that under Your profile.", []
        elif far == 3 and here.get(name):  # "google bangalore"
            say, links = f"has {here[name]} opening{'s' if here[name] > 1 else ''} here, but not with all the words you typed. Search for just its name.", []
        elif seen and seen["note"]:
            say = f"couldn't be checked on {day}. {seen['note']}."
        elif seen and seen["openings"]:
            n, tech, unsure = seen["openings"], seen["tech"], seen["unsure"]
            say = f"has {n:,} opening{'s' if n > 1 else ''} in these cities, " + (f"{tech:,} of them in tech. " if tech else "but none in tech ")
            if tech and unsure:
                say += f"None says it is for freshers (checked on {day}), but {_no_years(unsure)}. The newest:"
                newest = seen["newest"]
            else:
                say += f"None says it is for freshers (checked on {day})." if tech else f"(checked on {day})."
        elif seen:
            say = f"has no openings in these cities (checked on {day})."
        else:
            say = "isn't checked, because Job Finder can't read its job list. Look there yourself:"
        out.append(dict(company=name, say=say, newest=newest, links=links))
    return out


def _no_years(n, more=""):
    return f"{n:,} {more}AI, data or software role" + (" doesn't say how many years it wants" if n == 1 else "s don't say how many years they want")


def others_of(result, text):
    """When a search shows openings of the company it names: the company's others, which don't say how many years they want."""
    also, out = result.get("also") or {}, []
    for r in result.get("checked") or []:
        n = r["unsure"]  # (each role once: IBM lists some a hundred times)
        if n and meant(r["company"], text, also.get(r["company"]) or ()) == 0:
            out.append(dict(company=r["company"], say=f": {_no_years(n, 'more ')}. The newest:", newest=r["newest"], links=[]))
    return out


def load_latest(data_dir=DATA_DIR):
    """The last run's results, or None when there are none that can be used."""
    result = _read_json(os.path.join(data_dir, "latest_results.json"), {})
    return None if _misfit(result, _RESULTS) else result


def load_applied(data_dir=DATA_DIR):
    """What you ticked and noted, by apply link. Nothing else holds this, so a damaged file is put aside instead of being
    written over by the next tick, and one that can't be opened raises BadFile."""
    path = os.path.join(data_dir, "applied.json")
    try:
        data = _load_json(path)
    except FileNotFoundError:
        return {}
    except OSError as e:
        raise BadFile(f"Your list of applied jobs, data/applied.json, can't be opened ({e.strerror}). Close any program that has it open, then try again.") from None
    except (ValueError, RecursionError):
        data = None
    if isinstance(data, dict):
        return {k: v for k, v in data.items() if isinstance(v, dict)}
    os.replace(path, os.path.join(data_dir, f"applied-damaged-{dt.datetime.now():%Y-%m-%d-%H%M%S}.json"))
    return {}


def save_applied(applied, data_dir=DATA_DIR):
    _save_json(os.path.join(data_dir, "applied.json"), applied, indent=1)


# ----------------------------------------------------------------- excel
HDR_FILL = PatternFill("solid", fgColor="1F3864")
FILLS = {"LIVE": "E2EFDA", "LIKELY LIVE": "EAF3E2", "CLOSED": "FCE4D6", "BROKEN": "F8CBAD",
         "UNREACHABLE": "FFF2CC", "NOT CHECKED": "EDEDED"}
LINK_FONT = Font(color="0563C1", underline="single")
FIT_FILLS = {"Apply": "C6EFCE", "Stretch": "FFEB9C", "Maybe": "EDEDED", "Not eligible": "FFC7CE"}


def profile_text(profile):
    p = sound_profile(dict(DEFAULT_PROFILE, **(profile or {})))
    deg = p.get("degree") or p.get("degree_level", "").title()
    month = dt.date(2000, int(p["graduation_month"]), 1).strftime("%b ") if p.get("graduation_month") else ""
    return f"{deg}, graduating {month}{p['graduation_year']}, about {p['experience_years']:g} yr of work experience"


def _sheet(wb, title, headers, rows, widths, link_cols=()):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for n, r in enumerate(rows, 2):
        ws.append([v if v is None or isinstance(v, (int, float, dt.date)) else as_text(v) for v in r])
        for col, v in enumerate(r, 1):
            if isinstance(v, str) and v.startswith("="):  # a job title, say: it's a text, not a formula
                ws.cell(n, col).data_type = "s"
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
                if cell.value and len(ws._hyperlinks) < 65000:  # Excel can't open a sheet with many more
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
            for b in result.get("fresher_boards") or []], [12, 11, 22, 44, 12, 100], link_cols=(6,))
    _sheet(wb, "Job Board Searches", ["City", "Search", "Board", "Link"],
           [[b["city"], b["search"], b["board"], b["url"]] for b in result["boards"]], [12, 26, 12, 110], link_cols=(4,))
    _sheet(wb, "Run Log", ["Company", "Job system", "Feed id", "Status", "Jobs in feed", "Matched you", "Note"],
           [[x["company"], x["source"], x["feed"], x["status"], x["jobs_total"], x["matched"], plain_note(x["note"])]
            for x in sorted(result["runlog"], key=lambda x: (x["status"] != "ok", -x["matched"], x["company"]))],
           [26, 16, 56, 10, 12, 12, 50])
    wb.active = 1
    try:
        wb.save(path)
    except PermissionError:  # today's file is open in Excel
        path = f"{os.path.splitext(path)[0]} {dt.datetime.now():%H.%M}.xlsx"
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
    if cfg.get("_profile_problem"):  # or every opening would be judged for someone else
        raise BadFile(cfg["_profile_problem"])
    if args.read_dataset:
        cfg["open_jobs"] = dict(cfg.get("open_jobs") or {}, read_dataset=True)
    result = run_search(cfg, cities=args.cities, probe=not args.no_probe, data_dir=args.data_dir,
                        log=lambda *a: print(*a, flush=True))
    out = args.out or os.path.join(HERE, "..", f"Job_Openings_{result['date']}.xlsx")
    print("Excel:", os.path.abspath(write_xlsx(out, result, load_applied(args.data_dir))))


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Problem as e:
        sys.exit(str(e))
