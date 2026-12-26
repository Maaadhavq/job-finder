# Job Finder: verified openings in Bengaluru, Hyderabad, Chennai, Mumbai, Pune, Delhi NCR and Coimbatore

A small app that finds live openings for **AI Engineer, Data Scientist,
Data / Product Analyst, Data Engineer and Software Engineer** roles, checks
that every apply link works, reads each
posting's required qualifications to tell you whether **you** can apply
(based on the degree, graduation year and experience you enter), and gives you a list
you can apply from (plus an Excel file).

## Get the code

Clone it (needs [Git for Windows](https://git-scm.com/download/win)):

```
git clone https://github.com/Maaadhavq/job-finder.git
cd job-finder
```

Or on the GitHub page press **Code → Download ZIP**, right-click the zip →
*Extract All*, and open the `job-finder` folder inside.

To get later updates: `cd job-finder` then `git pull`.

## Start the app (Windows)

1. Install Python 3.10 or newer from https://www.python.org/downloads/ if you
   don't have it. Tick **Add python.exe to PATH** during setup.
2. Open a Command Prompt **in the app folder**: either click the folder's
   address bar in File Explorer, type `cmd` and press Enter, or run
   `cd path\to\job-finder` first. The app must be started from this folder.
3. Run:

   ```
   py start_app.py
   ```

   (`python start_app.py` works too if `python` is on your PATH.) The first
   start installs what the app needs (about 90 MB, with a progress bar), then
   your browser opens at http://localhost:8501. If it doesn't, open that link
   yourself. Later starts skip the install.
4. **Set your profile first.** In the left sidebar, open **Your profile**,
   enter your degree, degree level, graduation year and month, and years of
   work experience, then press **Save profile**. The app uses it to decide
   which openings you can apply to. It is saved to `profile.json` on your
   computer only (not to GitHub). Until you save one, an example profile
   (Bachelor's, graduating June 2026, no experience) is used.
5. Pick cities and roles on the left and press **Find jobs now**. A full run
   takes about 5 to 10 minutes. Results are saved, so next time the app opens
   straight to your last results.

Keep the black window open while you use the app; close it to stop the app.

`start_app.bat` does the same with a double-click, but Windows Smart App
Control blocks .bat files downloaded from the internet, so use
`py start_app.py` if you see that warning.

On Mac or Linux: `python3 start_app.py`.

## What is not in this repo

Your own data stays on your computer and is ignored by git
(`.gitignore`): `profile.json` (your degree, graduation year and experience),
`data/latest_results.json`, `data/jobfinder_cache.json`,
`data/probe_cache.json`, `data/applied.json` (your Applied ticks and notes) and
the `Job_Openings_<date>.xlsx` export. The app creates them on first run.
`config.json` (cities, roles, tech parks, companies and an example profile) is in the repo.

## What you see in the app

| Tab | What it has |
|---|---|
| Openings | Every matching opening: company, role, city, **Can you apply?** with the reason and the line from the posting, experience and degree asked, **Apply** link, link status, legit check, posted date, last day to apply (when the company gives one), tech park. Search for a company or a role: when a company shows nothing, it says why. Filter by city, role, verdict and link status (*Not eligible* is hidden by default), or show only internships and trainee roles. **Referral** opens a LinkedIn search for people from your college at that company (or your own 1st and 2nd connections there if no college is set). Tick **Applied** and add notes; they're saved. A bar shows this week's applications against your weekly target, and **Open the next 5** opens the five best openings you haven't applied to or opened this week (Apply first, then Stretch, then Maybe) in new browser tabs. **Download Excel** gives the same list as a spreadsheet. |
| Fresher drives | Big companies' graduate programmes (TCS NQT, TCS iON NQT, CodeVita, Infosys, Wipro Elite, Cognizant GenC, Accenture, Capgemini, HCLTech, LTM, Tech Mahindra, IBM, ZS, Wells Fargo, Macquarie): what each official page says about batches today (for example *Other batches only (2024, 2025, 2026)* or *Names your batch: check now*), the line it comes from, dated notes, and when that wording last changed. A page whose wording changes moves to the top. Companies on your skip list are left out. |
| All companies | Every company the app knows in a city (about 2,000 across the seven cities, plus any company with openings in a city on its job feed, or tech openings there on the open jobs list): its tech park if one is known, how it's checked (job feed, careers page or LinkedIn search link), live matching openings, and where the name comes from. Filter by how it's checked, search by name, or show only companies with openings now. |
| Tech parks | Pick a city: its IT parks (the main ones first, up to 20), every company found in each, how each company is checked (job feed, careers page or LinkedIn search link), live openings found per park, and where each park's list comes from. |
| Careers pages | Big employers with no public job feed (TCS, Infosys, Cognizant, Google, Microsoft, JPMorgan…), with a careers search link filtered to the city where the site allows it. |
| Job boards | **For your graduating batch and freshers**: internship searches for each of your roles (Internshala categories and LinkedIn internships, last 30 days), Internshala fresher jobs, Unstop jobs and internships, LinkedIn posts that mention your batch (e.g. "2026 batch"), Naukri 0-year searches; **Show** picks internships, jobs or both. Delhi NCR gets separate Delhi, Gurugram and Noida searches where a site lists them apart. Then Naukri, LinkedIn, Foundit, Indeed and Wellfound searches per city and role (links only; those sites forbid bots). |
| Run log | Which company feeds worked, how many jobs each had, errors, and time per stage. |

## The website

**https://maaadhavq.github.io/job-finder/** shows the same openings, companies and tech parks without installing
anything. It is checked for a B.Tech or B.E. student graduating in 2027 with no full-time experience. Your Applied
ticks, notes, weekly target and companies to skip are saved in your own browser only.

GitHub refreshes it once a day (`.github/workflows/website.yml`). The run is set for 1:47 AM India time, but GitHub often
starts it some hours late; the page shows when it was last checked. It runs the search with
`web/site_profile.json` and `--read-dataset`, then `web/build_site.py` writes the page and its data. To refresh it by hand, open **Actions >
Website > Run workflow**. GitHub pauses daily runs when a repository has had no commits for 60 days; the same page turns
them back on. To try it on your computer: `python web/build_site.py`, then `python -m http.server -d _site`.

## How it finds and checks jobs

1. **Company job systems, not job boards.** It reads the official feeds that
   companies publish their own openings through: Greenhouse, Lever, Ashby,
   SmartRecruiters, Workable, Workday, Oracle, SuccessFactors, Phenom, Eightfold
   and Amazon Jobs, plus systems many Indian companies use: Keka, Freshteam,
   Zoho Recruit, Darwinbox, MyNextHire and Zwayam (about 1,000 companies with a
   feed in `config.json`, including 60 large employers on Workday). Some big
   companies (Optum, Siemens, Synopsys, ServiceNow, Intuit…) have no such
   feed: for them it reads the job list on their own careers site, unless the
   site's rules (`robots.txt`) ask programs not to, one page at a time. A
   job only appears while the company is actively publishing it. Each
   posting's full text is read, including the experience and education that
   Workable boards list. Workday limits how fast it can be asked, so requests to
   it are spaced out, postings that look right for a fresher are read first, and
   one that is still on the company's list isn't read again for two weeks. When
   Workday refuses a company's list (it often refuses cloud servers), its
   openings come from the open jobs list below instead.
2. **Auto-detects more companies.** Every name in `probe` is tried on each
   supported job system, and any board it finds is searched too. If you add a
   `board_candidates` list (Keka, Freshteam, Zoho Recruit and Darwinbox job
   pages; this repo doesn't ship one yet), those are checked as well: the ones with
   openings in your cities are searched every run, the rest are skipped for
   14 days, so the first run is a few minutes slower than later ones. On Workday
   a company's whole India list is read; the few with more than 500 jobs there are
   searched for your kind of roles, "intern", "graduate" and "trainee"
   instead.
3. **Adds fresher roles from an open jobs list.**
   [Stapply](https://github.com/kalil0321/ats-scrapers) publishes a free list of
   openings read from companies' own job systems, refreshed every day. It covers
   thousands of companies that aren't in `config.json`, a few systems this app
   can't read itself, and Workday, which limits cloud servers. Its files are
   large (about 2 GB), so only the website's daily run reads them. It keeps the
   fresher-level roles of the last 120 days in the seven cities, leaves out
   staffing agencies and training institutes, and shares the rest as one small
   file, which the app reads. A plain title such as "Software Engineer" is kept
   only when its text takes freshers. Each role is then judged for your own profile. If
   the app also reads the company's own feed, that one is used. The file also
   holds the other openings of the Workday companies in `config.json`, for runs
   that Workday refuses.

   The list also tells how many openings each company has in the seven cities, so
   a search for a company can say what was checked (see *No company goes missing*
   below).

   **The backup.** If that list stops, or leaves out a job system one day, the app
   reads the companies' job boards itself. `known_boards.json` names about 3,500
   boards that have had openings in the seven cities. Keka and Zoho Recruit boards
   are read this way on every website run, because the list has many of their
   openings without the text. The backup finds fewer roles than the list: most
   Darwinbox sites turn programs away, a few small job systems have no reader,
   and Workday limits cloud servers such as GitHub's. It remembers which postings
   ask for years of experience, so each run gets further through the boards.
4. **Filters** to your roles (title keywords in `roles`) and cities
   (`cities`, with locality names like Whitefield, HITEC City, Hinjewadi,
   Powai, Siruseri). PIN codes, short forms and common misspellings count too:
   "Haryana, IN, 122002" is Gurugram. When a company gives only its office's name
   ("IN - TDC 1"), the city comes from the posting's own words, if it says one.
   Remote-India and "India" postings are kept and labelled.
   Postings older than `max_posting_age_days` are dropped, except those for a
   batch that hasn't graduated yet, which are kept for 300 days. Fresher titles that
   the role words miss are kept too: "Software Engineering Intern", or testing,
   cloud and security internships (shown as *Other tech roles*). So is any other
   tech job whose text takes freshers ("DevOps Engineer", 0-1 years). A title that
   doesn't say what the job is, such as "Graduate Engineer Trainee", "Systems
   Engineer I" or "Technical Analyst", counts only if its text is about software or
   data (and, when nothing in the title says junior, if it takes freshers). A job whose
   text shows another kind of work (graphic design, marketing, record keeping) is
   left out, whatever its title says.
5. **Checks every apply link.** LIVE = the page (or the company's job system)
   confirms the job is open. CLOSED / BROKEN = the page is gone or says the job
   is filled. LIVE (in feed) = the site blocked the automated check but the job
   is in the company's live feed. LIKELY LIVE = seen on a run in the last 7 days
   and today's re-check was blocked. A job that is gone from the company's own
   feed is dropped, even if its page still opens, and so is a job whose last day
   to apply is over. (Workday takes a job down as its end date begins, so "ends
   23 Dec" is shown as *apply by 22 Dec*.) Roles you could apply to that come
   from the open jobs list are looked up with the company once per run. Some job
   systems (Oracle, Eightfold, Workable, BambooHR and a few more) open a page for
   any job number, so the app asks the system itself, or looks for its sign that
   the job is gone. Darwinbox pages open only in a browser: those roles show
   *LIVE (in feed)*.
6. **Legit check.** Verified = official company job system, recent posting,
   and no scam phrases (fees, deposits, WhatsApp-only, personal Gmail/Yahoo
   contacts). Otherwise *Check manually* or *Suspicious*, with the reason.
7. **Can you apply?** Reads the posting's *required* qualifications (what is
   only "preferred", "nice to have" or "a plus" never rules you out) and checks
   them against your profile (`profile.json`, set in the app's sidebar):
   - **Not eligible**: senior title (Senior, Lead, Manager, Principal, Staff,
     III…), asks 2+ years (in the title or the text), needs a Master's or PhD
     (an MBA too) with no Bachelor's route, says freshers can't apply, or is only
     for other graduation batches.
   - **Stretch**: asks about 1 year, a level II title, a Master's/PhD or
     published research preferred for a scientist role, a Master's "or
     equivalent experience", a junior title that would like 2 or more years, a
     degree in another branch (mechanical, design, commerce…), years of experience
     while also inviting fresh graduates, or graduates of top colleges only (IIT,
     NIT, "Tier 1"), unless your college is one of them.
   - **Apply**: asks 0 years (0 to 2 counts), fresher / new grad / intern /
     trainee, open to your graduation batch, a current-student role, or it
     plainly invites freshers, even if it names a year of experience elsewhere.
   - **Maybe**: the posting states no years or degree, or it couldn't be read
     (when it was read on an earlier run, that verdict is kept); read it yourself.
     When its words suggest a junior role ("with guidance from senior team
     members"), it says so and quotes them.
   The *From the posting* column quotes the line that decided it. Change your
   graduation year or experience under **Your profile** in the app's sidebar.
8. **Tech parks.** The 20 main IT parks in each city first (TIDEL, ITPC,
   Olympia, DLF Cybercity, SIPCOT Siruseri, Manyata, Embassy TechVillage,
   Bagmane, ITPB, Mindspace and Cyber Towers in HITEC City, Hinjawadi, EON
   Kharadi, Magarpatta, Mindspace Airoli, SEEPZ, DLF Cyber City, Candor
   TechSpace, TIDEL Park Coimbatore…), with every company found in
   each. Each company is checked by its live job feed, its careers page, or a
   LinkedIn search for that company in that city (internship and entry level).
   Each park says where its list comes from: official SEZ unit lists (Pune,
   Mumbai and Delhi NCR: they name every company registered in the park's SEZ
   part), the SEZ offices' approval-committee papers from 2024 to 2026 (Chennai,
   two Coimbatore parks and a few Hyderabad parks: they name the companies whose
   approvals came up), park guides, REIT filings, lease news, and office
   addresses in the companies' own job postings (for example "Embassy
   TechVillage, Bellandur").
   Bengaluru's and Hyderabad's SEZ offices publish no unit list that can be
   downloaded, and public pages name only some tenants, so big parks without
   an official list can have more companies than shown.
9. **Where the company names come from** (the *All companies* tab and Excel
   sheet show it for each company): the park lists above; public lists of
   company job boards, keeping only companies whose own board has openings in
   your cities (staffing agencies, job-ad sites and test boards are left out);
   and a directory of global capability centres (GCCs) in each city.
   A company with tech openings in a city that is on none of these lists is added by itself.
   Many companies go by several names (Optum is "UnitedHealth Group" on its job
   system, "Bosch Group" is Bosch): endings such as Group, Corporation or India are
   ignored, other names are in the company's `also` entry, and the same job board
   means the same company ("SPGI" is S&P Global).
10. **No company goes missing without a word.** When a search for a company shows
   nothing, it says why: your filters hide its openings; it was checked and has
   nothing for freshers (with how many openings it has, and up to five of the
   newest that don't say how many years they want); its job list couldn't be read
   that day; or nobody can read its job list, with a link to its careers page and
   to LinkedIn. When a company has many openings that don't say how many years they
   want, ten of them are listed and the rest are counted, so that it can't bury the
   others.
11. **Watches fresher programmes.** Each run reads the official pages in
   `fresher_programmes` and looks for the graduation years they name next to
   words like batch, passing out or eligible, so a page that starts naming
   your batch stands out. Dates and steps still need checking on the page.
12. **Referral searches.** Each opening gets a LinkedIn people search for
   people from your college (`profile.college`) at that company, so you can
   ask for a referral; the Excel file has the same link.
13. **Remembers earlier runs** (`data/jobfinder_cache.json`), so a feed that
   fails one day doesn't drop its openings while their links stay live.

Run it from your own internet connection: Workday sites (Walmart, Comcast,
Salesforce, NVIDIA…) rate-limit cloud servers but not home connections.

## Command line (optional)

```
py jobfinder.py                          # all cities, writes ../Job_Openings_<date>.xlsx
py jobfinder.py --cities Bengaluru Pune  # some cities
py jobfinder.py --no-probe               # faster: skip auto-detect
```

## Customise `config.json`

- `profile`: your degree, graduation year and month, and years of experience,
  used for *Can you apply?*; `college` for the referral searches; and
  `weekly_target`, how many applications a week you aim for; and
  `skip_companies`, companies to leave out (their openings, careers pages and
  fresher programmes; the park and company lists mark them as skipped).
  The one in `config.json` is only an example: set your own in the app's
  sidebar and press **Save profile**. It goes to `profile.json`
  (git-ignored), which overrides it. You can also write `profile.json` by
  hand, for example:
  `{"degree": "B.Tech CSE", "degree_level": "bachelor", "graduation_year": 2027, "graduation_month": 5, "experience_years": 0, "college": "", "weekly_target": 10, "skip_companies": []}`
- `cities`: city → locality keywords. Add a city by adding a line. If job
  boards name the city differently (Delhi NCR is Delhi, Gurugram and Noida),
  add it to `CITY_SITE_NAMES` in `jobfinder.py`.
- `roles`: title keywords for each role family. `exclude_title_words`: titles to skip.
- `fresher_programmes`: graduate-programme pages to watch: `company`, `programme`,
  `url` (the official page), `notes` (what you know, with a date) and
  `check: false` for pages that need a sign-in or a browser (link only).
- `tech_parks`: per city, each park, its area and companies, `top20` (one of
  the city's 20 main parks), `list` (how complete the list is) and `sources`
  (where the list comes from).
  `other_offices`: companies with an office in the city outside a listed park.
- `open_jobs`: fresher roles from Stapply's open jobs list. `url` is the small
  file the website shares every day. Remove the section to turn it off. To make
  that file yourself, for other cities say: `pip install duckdb`, then
  `py jobfinder.py --read-dataset` (reads about 2 GB) writes it to
  `data/fresher_jobs.json`. `max_age_days` is how old a posting may be then, and
  `kinds` (optional) picks job systems, such as `["workday", "keka"]`.
  `known_boards` turns the backup on. A run adds the boards it comes across to
  `data/known_boards.json`; copy that file over `known_boards.json` now and then
  to keep the backup up to date.
- `companies`: one entry per company:
  - `"ats": ["greenhouse:<slug>"]` (or `lever:`, `ashby:`, `smartrecruiters:`,
    `workable:`), the slug from the company's job board URL, such as
    `job-boards.greenhouse.io/<slug>`.
  - `"ats": ["workday:<host>|<tenant>|<site>"]`, from a Workday job URL such as
    `https://kla.wd1.myworkdayjobs.com/en-US/Search/job/...` →
    `kla.wd1.myworkdayjobs.com|kla|Search`.
  - `"ats": ["keka:<slug>"]` (or `freshteam:`, `zohorecruit:`, `darwinbox:`),
    the first part of the job page's address, such as `<slug>.keka.com/careers`,
    `<slug>.freshteam.com/jobs`, `<slug>.zohorecruit.in/jobs/Careers` or
    `<slug>.darwinbox.in/ms/candidate/careers`. A Zoho careers page on the company's
    own address works too: `zohorecruit:careers.example.com`.
  - `"ats": ["mynexthire:<slug>"]` from `<slug>.mynexthire.com`,
    `"recruitee:<slug>"` from `<slug>.recruitee.com`, `"gem:<slug>"` from
    `jobs.gem.com/<slug>`, and `"zwayam:<address>"` with the company's careers
    address, such as `zwayam:careers.practo.com`.
  - Big companies' careers sites, by the look of a job's link:
    `oracle:<host>|<site>` for `<host>.oraclecloud.com/…/sites/<site>/job/123`,
    `eightfold:<address>` for `<address>/careers/job/563…`,
    `successfactors:<address>` for `<address>/job/Pune-Analyst/1450100933/`, and
    `phenom:<address>/<country>/<language>` for `<address>/global/en/job/R123`.
  - `careers:<address>` for a careers site without any of these: it needs a
    `sitemap.xml` with job links that name the city, such as
    `/job/hyderabad/data-engineer/34088/104451018768`. When its site map has
    another name, add that (`careers:careers.example.com|/jobs.xml`); for a job
    list in numbered pages, or a search on an Avature site (such as Siemens'), add
    its path (`careers:careers.example.com|/jobs/`).
  - `"careers": "<url>"` for companies without a feed. `{city}` in the URL is
    replaced with the city name.
  - `"also"`: other names of the company, as job lists write them and as people
    search for them, such as `["UnitedHealth Group", "UHG"]`.
  - `"found_via"`: where the name comes from (shown in the app; optional).
- `probe`: company slugs to auto-detect on Greenhouse, Lever, Ashby,
  SmartRecruiters and Workable.
- `board_candidates`: job-system → slugs to check (`keka`, `freshteam`,
  `zohorecruit`, `darwinbox`); boards with openings in your cities are searched.
  Optional; not included in this repo yet.

## Credits

- Many fresher roles, and most of the job boards in `known_boards.json`, come from
  [Stapply's open jobs list](https://github.com/kalil0321/ats-scrapers)
  (public domain, CC0).
- Many company job boards in `config.json` were found by checking the
  [StoreSignal ATS job boards directory](https://github.com/storesignalhq/ats-job-boards)
  (CC BY 4.0) for boards with openings in the five cities.
- More board names, and the Keka, Freshteam, Zoho Recruit and Darwinbox pages
  in `board_candidates`, come from lists that
  [resumgiously](https://github.com/nevrohelios/resumgiously) found in Common Crawl.
- GCC names per city come from Flexiple's global capability centre directory
  pages (December 2026).
- Companies in Delhi NCR's private SEZs come from the
  [Noida SEZ office's list](https://nsez.gov.in/PrivateSez.aspx) (December 2026).
- Some park names and offices in Delhi NCR and Coimbatore come from
  [OpenStreetMap](https://www.openstreetmap.org/copyright) (© OpenStreetMap
  contributors, ODbL) and Wikipedia (CC BY-SA).

## Files

| File | What it is |
|---|---|
| `start_app.py` | Starts the browser app (`python start_app.py`) |
| `start_app.bat` | Same, by double-click (blocked when Smart App Control is on) |
| `app.py` | The app (Streamlit) |
| `jobfinder.py` | The search engine and Excel writer; also runs on its own |
| `config.json` | Cities, roles, tech parks, companies, example profile |
| `known_boards.json` | Job boards with openings in the cities, read directly when the open jobs list doesn't bring them |
| `profile.json` | Your own profile (created when you press Save profile; not committed) |
| `run_jobfinder.bat` | Command-line run that just writes the Excel file |
| `web/` | The public website: the page, who it checks openings for, and the script that builds it |
| `.github/workflows/website.yml` | Refreshes and publishes the website every day |
| `tests/` | Checks for the verdicts, the fresher titles and the website (`python -m unittest discover tests`) |
| `data/` | Saved results, your Applied/Notes, and the run memory (created on first run) |
