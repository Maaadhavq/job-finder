"""
Job Finder: browser app.

Start it with start_app.bat (Windows) or:
    python -m streamlit run app.py
It opens at http://localhost:8501
"""
import datetime as dt
import hashlib
import io
import json
import os
import re
import webbrowser

import pandas as pd
import streamlit as st

import jobfinder as jf

st.set_page_config(page_title="Job Finder", page_icon="🔎", layout="wide")

try:
    cfg = jf.load_config()
except jf.BadFile as e:
    st.error(str(e))
    st.stop()
CITIES = list(cfg["cities"])
ROLES = list(cfg["roles"])
LIVE_STATES = ["LIVE", "LIVE (in feed)", "LIKELY LIVE"]
ALL_STATES = LIVE_STATES + ["NOT CHECKED", "UNREACHABLE", "CLOSED", "BROKEN", "BROKEN / CLOSED"]


def keep(applied):
    """Saves your ticks and notes, or says why it can't."""
    try:
        jf.save_applied(applied)
        return True
    except OSError as e:
        st.error(f"Your ticks and notes couldn't be saved ({e.strerror}). Close any program that has data/applied.json open, or free some disk space, then try again.")
        return False


@st.cache_data(max_entries=1, show_spinner=False)
def excel(_result, made, skip, applied, college):
    """The Excel file. It takes a second or more, so it's made again only when one of the other arguments has changed."""
    buf = io.BytesIO()
    jf.write_xlsx(buf, _result, applied, college=college)
    return buf.getvalue()


def plain(text):
    """Text for a line of Markdown, where signs like $ and * would change how it looks."""
    return re.sub(r"([\\`*_\[\]<>$:|~#])", r"\\\1", text)


# ----------------------------------------------------------------- sidebar: run a search
with st.sidebar:
    st.title("🔎 Job Finder")
    st.caption("Live openings from companies' own job systems, with every apply link checked.")
    cities = st.multiselect("Cities", CITIES, default=CITIES)
    roles = st.multiselect("Roles", ROLES, default=ROLES)
    probe = st.checkbox("Also auto-detect more companies", value=True,
                        help="Tries ~100 extra company names on Greenhouse, Lever, Ashby, SmartRecruiters and Workable, and "
                             "about 1,200 company job pages on Keka, Freshteam, Zoho Recruit and Darwinbox (job systems many "
                             "Indian companies use). The first run checks them all (a few extra minutes); after that only the "
                             "ones with jobs in your cities are read, and the rest are re-checked every 2 weeks.")
    run = st.button("Find jobs now", type="primary", width="stretch", disabled=not cities or not roles)
    st.caption("A full run takes about 5 to 10 minutes. Results are saved, so you can come back to them any time.")
    prof = dict(jf.DEFAULT_PROFILE, **cfg.get("profile", {}))
    problem = cfg.get("_profile_problem")
    if problem:
        st.warning(f"{problem} Or fill in **Your profile** below, then press Save profile.")
    elif not os.path.exists(jf.PROFILE_PATH):
        st.warning("Set your degree, graduation year and experience under **Your profile** below, then press Save profile.")
    with st.expander("Your profile (used for 'Can you apply?')", expanded=bool(problem) or not os.path.exists(jf.PROFILE_PATH)):
        p_deg = st.text_input("Degree", prof.get("degree", "B.Tech"))
        p_level = st.selectbox("Degree level", ["bachelor", "master", "phd"],
                               index=["bachelor", "master", "phd"].index(prof.get("degree_level", "bachelor")))
        c1, c2 = st.columns(2)
        p_year = c1.number_input("Graduation year", *jf.GRADUATION_YEARS, int(prof.get("graduation_year", 2027)))
        p_month = c2.number_input("Month", 1, 12, int(prof.get("graduation_month") or 5))
        p_exp = st.number_input("Years of work experience", 0.0, 50.0, float(prof.get("experience_years", 0.5)), step=0.5)
        p_college = st.text_input("College", prof.get("college", ""),
                                  help="For the Referral column: a LinkedIn search for people from your college at each company.")
        p_target = st.number_input("Applications per week (your target)", 1, 100, int(prof.get("weekly_target", 10)))
        p_skip = st.text_area("Companies to skip", ", ".join(prof.get("skip_companies") or []),
                              help="Separate names with commas. Their openings, careers pages and fresher programmes are "
                                   "left out; the park and company lists still name them, marked as skipped.")
        if st.button("Save profile", width="stretch"):
            cfg["profile"] = dict(cfg.get("profile", {}), degree=p_deg, degree_level=p_level, graduation_year=int(p_year),
                                  graduation_month=int(p_month), experience_years=float(p_exp),
                                  college=p_college.strip(), weekly_target=int(p_target),
                                  skip_companies=[s.strip() for s in p_skip.replace("\n", ",").split(",") if s.strip()])
            try:
                jf.save_profile(cfg["profile"])
                st.success("Saved. Press Find jobs now to re-check openings against it.")
            except OSError as e:
                st.error(f"Your profile couldn't be saved ({e.strerror}). Close any program that has profile.json open, then try again.")

if run:
    with st.status(f"Searching {', '.join(cities)}...", expanded=True) as status:
        bar = st.progress(0.0, text="Starting")

        def progress(stage, done, total):
            bar.progress(min(done / max(total, 1), 1.0), text=f"{stage}: {done} of {total}")

        try:
            result = jf.run_search(cfg, cities=cities, roles=roles, probe=probe, progress=progress, log=lambda *a: None)
        except jf.Problem as e:
            status.update(label="The search couldn't finish", state="error")
            st.error(str(e))
        else:
            xlsx_path = os.path.join(jf.HERE, "..", f"Job_Openings_{result['date']}.xlsx")
            try:
                jf.write_xlsx(xlsx_path, result, jf.load_applied())
            except (OSError, jf.BadFile):  # the Download Excel button still has it
                pass
            status.update(label=f"Done: {len(result['jobs'])} openings found in {result['seconds'] // 60} min",
                          state="complete", expanded=False)

result = jf.load_latest()
if not result:
    st.header("Welcome 👋")
    if os.path.exists(os.path.join(jf.DATA_DIR, "latest_results.json")):
        st.warning("The openings from your last search couldn't be read: the file is damaged, or another program has it open. Press **Find jobs now** to search again.")
    else:
        st.info("No results yet. Pick your cities and roles on the left, then press **Find jobs now**.")
    st.stop()
SKIP = (cfg.get("profile") or {}).get("skip_companies") or []
result = jf.apply_skip(result, SKIP)  # so a change to the skip list shows without a new run

try:
    applied = jf.load_applied()
except jf.BadFile as e:
    st.error(str(e))
    st.stop()
for name in sorted(os.listdir(jf.DATA_DIR)):
    if name.startswith("applied-damaged-") and name[16:26] >= (dt.date.today() - dt.timedelta(days=7)).isoformat():
        st.warning(f"Your list of applied jobs was damaged, so a new one was started. The old file is kept as data/{name}.")
jobs = pd.DataFrame(result["jobs"])
ran = dt.datetime.fromisoformat(result["ran_at"])
st.header("Job openings")
st.caption(f"Last run {ran:%d %b %Y, %I:%M %p} · {', '.join(result['cities'])} · {', '.join(result['roles'])}")

if jobs.empty:
    st.warning("The last run found no matching openings. Try more cities or roles, or run again later.")
    st.stop()

old_format = "why" not in jobs.columns
for col in ("why", "degree", "batch", "evidence", "exp_text"):
    if col not in jobs.columns:
        jobs[col] = ""
if old_format:
    jobs["fit"] = "Maybe"
    st.warning("These results were found before the 'Can you apply?' check existed. Press **Find jobs now** to re-check them.")
jobs["apply_by"] = [jf.last_day(j) for j in jobs.to_dict("records")]
jobs.loc[[jf.has_ended(j) for j in jobs.to_dict("records")], "link_status"] = "CLOSED"  # its last day passed since the last run
jobs["key"] = jobs["apply_url"].where(jobs["apply_url"].astype(bool), jobs["url"])
jobs["Applied"] = jobs["key"].map(lambda k: bool(applied.get(k, {}).get("applied")))
jobs["Notes"] = jobs["key"].map(lambda k: applied.get(k, {}).get("notes", ""))
COLLEGE = (cfg.get("profile") or {}).get("college") or ""
jobs["referral"] = jobs["company"].map(lambda c: jf.referral_search(c, COLLEGE))
is_live = jobs["link_status"].isin(LIVE_STATES)
today = dt.date.today().isoformat()

st.caption(f"'Can you apply?' is checked against: {jf.profile_text(result.get('profile') or cfg.get('profile'))}"
           + (f" · Skipping {', '.join(SKIP)} (change under Your profile)" if SKIP else ""))
m = st.columns(5)
m[0].metric("Live openings", int(is_live.sum()))
m[1].metric("You can apply", int((is_live & (jobs["fit"] == "Apply")).sum()),
            help="Fresher / intern / 0 yrs asked / open to your batch, and no Master's or PhD required")
m[2].metric("Worth a try", int((is_live & (jobs["fit"] == "Stretch")).sum()),
            help="Slightly above you: asks about 1 year, or a Master's/PhD is preferred (not required)")
m[3].metric("New today", int((jobs["first_seen"] == today).sum()))
m[4].metric("You applied", int(jobs["Applied"].sum()))

tab_open, tab_drives, tab_comp, tab_parks, tab_careers, tab_boards, tab_log = st.tabs(
    ["📋 Openings", "🎓 Fresher drives", "🏙️ All companies", "🏢 Tech parks", "🔗 Careers pages", "🔍 Job boards", "🧾 Run log"])

# ----------------------------------------------------------------- openings
with tab_open:
    city_opts = sorted({c.strip() for v in jobs["city"] for c in v.split(",") if c.strip()})
    f = st.columns([2, 2, 2, 2, 3])
    f_city = f[0].multiselect("City", city_opts, placeholder="All cities")
    f_role = f[1].multiselect("Role", sorted(jobs["role_family"].unique()), placeholder="All roles")
    f_fit = f[2].multiselect("Can you apply?", jf.VERDICTS, default=["Apply", "Stretch", "Maybe"], placeholder="All")
    f_status = f[3].multiselect("Link status", ALL_STATES, default=LIVE_STATES)
    f_text = f[4].text_input("Search company or title", "")
    tg = st.columns(2)
    hide_applied = tg[0].toggle("Hide jobs I've applied to", value=False)
    only_intern = tg[1].toggle("Internships and trainee roles only", value=False,
                               help="Titles with intern, internship, trainee or apprentice. Most internships are on "
                                    "Internshala and LinkedIn: see the links in the Job boards tab.")

    also = result.get("also") or {}  # other names of a company
    f_text = jf.asked(f_text, set(jobs["company"]), also)
    words = jobs["company"].map(lambda c: jf.to_search(c, also.get(c) or ())) + " " + jobs["title"].str.lower()
    near = {c for c in set(jobs["company"]) if jf.meant(c, f_text, also.get(c) or ()) in (0, 1)}
    named = jobs[words.map(lambda w: all(x in w for x in jf.search_words(f_text))) | jobs["company"].isin(near)]  # what the search finds, whatever the filters say
    view = named.copy()
    if f_city:
        view = view[view["city"].map(lambda v: any(c in v for c in f_city))]
    if f_role:
        view = view[view["role_family"].isin(f_role)]
    if f_status:
        view = view[view["link_status"].isin(f_status)]
    if hide_applied:
        view = view[~view["Applied"]]
    if only_intern:
        view = view[view["title"].str.contains(r"(?i)\b(?:intern(?:ship)?s?|trainee|apprentice(?:ship)?)\b", na=False)]
    hidden = len(view)
    if f_fit:
        view = view[view["fit"].isin(f_fit)]
    hidden -= len(view)

    # ---- weekly target and "open the next 5"
    if st.session_state.pop("_saved", False):
        st.toast("Saved")
    target = int((cfg.get("profile") or {}).get("weekly_target") or 10)
    week_start = (dt.date.today() - dt.timedelta(days=dt.date.today().weekday())).isoformat()
    done_week = sum(1 for v in applied.values() if v.get("applied") and (v.get("applied_on") or v.get("updated") or "") >= week_start)
    wk = st.columns([3, 2])
    wk[0].progress(min(done_week / target, 1.0),
                   text=f"This week: {done_week} of {target} applications (change the target under Your profile)")
    week_ago = (dt.date.today() - dt.timedelta(days=7)).isoformat()
    queue = view[view["link_status"].isin(LIVE_STATES) & ~view["Applied"] & view["key"].map(lambda k: bool(jf.as_link(k)))  # Windows would start a program's path
                 & view["key"].map(lambda k: (applied.get(k, {}).get("opened") or "") < week_ago)]
    # best verdict first, then your role types before other tech roles, then the newest postings
    queue = queue.assign(_r=queue["fit"].map({v: i for i, v in enumerate(jf.VERDICTS)}), _o=queue["role_family"] == jf.OTHER_TECH) \
                 .sort_values(["_r", "_o", "posted"], ascending=[True, True, False], kind="stable")
    label = f"Open the next {min(5, len(queue))} to apply" if len(queue) else "Nothing left to open in this list"
    if wk[1].button(label, disabled=queue.empty, width="stretch",
                    help="Opens the next 5 live openings in this list that you haven't applied to (Apply first, then "
                         "Stretch, then Maybe; your roles and the newest first) in new browser tabs. Tick Applied once you've sent each one; "
                         "opened ones are skipped for a week."):
        nxt = queue.head(5)
        for k in nxt["key"]:
            webbrowser.open_new_tab(k)
            applied[k] = dict(applied.get(k, {}), opened=today)
        keep(applied)
        st.markdown("Opened in your browser (or open them here):\n" + "\n".join(
            f"- [{plain(r.company)}: {plain(r.title)}](<{r.key}>)" for r in nxt.itertuples()))

    table = view.rename(columns={"company": "Company", "title": "Role", "city": "City", "fit": "Can you apply?",
                                 "why": "Why", "exp_text": "Experience asked", "degree": "Degree asked", "batch": "Batch",
                                 "evidence": "From the posting", "key": "Apply", "link_status": "Link status",
                                 "legit": "Legit check", "posted": "Posted", "apply_by": "Apply by", "first_seen": "First seen",
                                 "parks": "Tech park", "source": "Source", "location": "Location",
                                 "referral": "Referral"})
    cols = ["Applied", "Company", "Role", "City", "Can you apply?", "Why", "Experience asked", "Degree asked", "Apply",
            "Referral", "Link status", "From the posting", "Batch", "Legit check", "Posted", "Apply by", "First seen", "Tech park", "Location",
            "Source", "Notes"]
    st.caption(f"{len(table)} openings shown" + (f" ({hidden} hidden by 'Can you apply?')" if hidden else "")
               + ". Tick **Applied** and add notes to track your applications; they're saved automatically.")
    if f_text.strip():  # when a company shows nothing, say why
        its = lambda rows: rows["company"].map(lambda c: jf.meant(c, f_text, also.get(c) or ()) is not None).any()  # noqa: E731
        if len(named) and (view.empty or its(named) and not its(view)):
            by = ", ".join(f"{n} {v}" for v, n in ((v, int((named["fit"] == v).sum())) for v in jf.VERDICTS) if n)
            st.info(f"{len(named)} opening{'s match' if len(named) > 1 else ' matches'} “{plain(f_text)}”, but your filters hide {'some of them' if len(view) else 'them' if len(named) > 1 else 'it'}: {by}. "
                    "To see everything, empty the filter boxes above.")
        known = jf.others_of(result, f_text) if len(named) and its(named) else jf.why_nothing(result, f_text) if len(view) <= 30 else []
        if named.empty and not known:
            st.info(f"No company here is called “{plain(f_text.strip())}”, and no opening has these words. [Look for it on LinkedIn](<{jf.linkedin_search(f_text.strip(), '')}>)")
        for c in known:
            st.info("\n".join([f"**{plain(c['company'])}**{'' if c['say'][0] == ':' else ' '}{c['say']}"] + [f"- [{plain(x['title'])}](<{x['link']}>) · {plain(x['city'])}" for x in c["newest"]]
                              + ["", " · ".join(f"[{what}](<{url}>)" for what, url in c["links"])]))
    edited = st.data_editor(
        table[cols], hide_index=True, width="stretch", height=560,
        disabled=[c for c in cols if c not in ("Applied", "Notes")],
        column_config={
            "Applied": st.column_config.CheckboxColumn("Applied", width="small"),
            "Apply": st.column_config.LinkColumn("Apply", display_text="Apply ↗", width="small"),
            "Referral": st.column_config.LinkColumn(
                "Referral", display_text="Find alumni ↗" if COLLEGE else "Find people ↗", width="small",
                help=("LinkedIn people from your college who mention this company: ask one of them for a referral"
                      if COLLEGE else "Your 1st and 2nd LinkedIn connections who mention this company. Add your "
                      "college under Your profile to search for alumni instead.")),
            "Role": st.column_config.TextColumn("Role", width="large"),
            "Why": st.column_config.TextColumn("Why", width="medium"),
            "From the posting": st.column_config.TextColumn("From the posting", width="large"),
            "Notes": st.column_config.TextColumn("Notes", width="medium"),
        },
        # a new key whenever the rows or saved values change, so an edit can never land on a different job after filtering
        key="ed_" + hashlib.md5("|".join(f"{k}:{a}:{n}" for k, a, n in zip(table["Apply"], table["Applied"], table["Notes"])).encode()).hexdigest())
    changed = False
    for _, row in edited.iterrows():
        k = row["Apply"]
        cur = applied.get(k, {})
        new = dict(cur, applied=bool(row["Applied"]), notes=row["Notes"] or "")
        if bool(cur.get("applied")) != new["applied"] or (cur.get("notes") or "") != new["notes"]:
            new["updated"] = today
            if new["applied"] and not cur.get("applied"):
                new["applied_on"] = today  # counts toward this week's target
            elif not new["applied"]:
                new.pop("applied_on", None)
            applied[k] = new
            changed = True
    if changed and keep(applied):
        st.session_state["_saved"] = True
        st.rerun()  # so this week's count and the next-5 list include the change straight away

    made = (result["ran_at"], result["seconds"], len(result["jobs"]))
    st.download_button("⬇️ Download Excel", excel(result, made, SKIP, applied, COLLEGE), file_name=f"Job_Openings_{result['date']}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    with st.expander("What the columns mean"):
        st.markdown(
            "- **Link status**: LIVE = the apply page (or the company's own job system) confirms it's open. "
            "LIVE (in feed) = the site blocked the check, but the job is in the company's live feed right now. "
            "LIKELY LIVE = found on a run in the last 7 days; today's re-check was blocked. CLOSED / BROKEN = skip.\n"
            "- **Legit check**: Verified = official company job system, recent posting, no scam phrases "
            "(fees, deposits, WhatsApp-only, personal emails).\n"
            "- **Can you apply?** Apply = fresher / intern / 0 yrs asked / open to your batch. Stretch = slightly above you "
            "(about 1 yr asked, level II, Master's/PhD or published research preferred, or top colleges like IIT or NIT asked for). Maybe = no years or degree stated, or the posting couldn't be read: read it. "
            "Not eligible = senior title, 2+ yrs asked, Master's or PhD required, or only for other batches. "
            "**From the posting** quotes the line that decided it; 'preferred' and 'nice to have' lines are ignored.\n"
            "- **Source** ending in *(earlier run)*: found on a previous run and re-checked on this one.")

# ----------------------------------------------------------------- all companies
with tab_comp:
    comp = pd.DataFrame(result.get("companies") or [])
    if comp.empty:
        st.info("Press **Find jobs now** to list every company the app knows in your cities.")
    else:
        per_city = comp.groupby("city")["company"].nunique()
        st.caption(f"{comp['company'].nunique()} companies across {', '.join(f'{c} {n}' for c, n in per_city.items())}. "
                   "Names come from tech park lists, other office lists, companies whose public job boards list openings in "
                   "your cities, and global capability centre (GCC) lists.")
        c1, c2, c3 = st.columns([1, 1, 2])
        cc = c1.selectbox("City", ["All cities"] + result["cities"], key="comp_city")
        how = c2.selectbox("How it's checked", ["Any", "Live job feed (auto)", "Careers page (open the link)",
                                                 "LinkedIn search (open the link)"] + ([jf.SKIPPED] if SKIP else []),
                           key="comp_how")
        q = jf.asked(c3.text_input("Search company", key="comp_q"), set(comp["company"]), also)
        v = comp
        if cc != "All cities":
            v = v[v["city"] == cc]
        if how != "Any":
            v = v[v["how"] == how]
        if q:
            v = v[v["company"].map(lambda c: jf.meant(c, q, also.get(c) or ()) in (0, 1) or all(x in jf.to_search(c, also.get(c) or ()) for x in jf.search_words(q)))]
        if st.checkbox("Only companies with live openings for you", key="comp_open"):
            v = v[v["openings"] > 0]
        st.caption(f"{len(v)} rows shown")
        st.dataframe(
            v.sort_values(["openings", "company"], ascending=[False, True])[
                ["company", "city", "parks", "how", "openings", "link", "found_via"]].rename(columns={
                "company": "Company", "city": "City", "parks": "Tech park(s)", "how": "How it's checked",
                "openings": "Live openings", "link": "Link", "found_via": "Where the name comes from"}),
            hide_index=True, width="stretch", height=560,
            column_config={"Link": st.column_config.LinkColumn("Link", display_text="Open ↗")})
        st.caption("Live job feed: its openings are in the Openings tab. Careers page: open it and search for your role. "
                   "LinkedIn search: that company's internship and entry-level jobs in this city.")

# ----------------------------------------------------------------- tech parks
with tab_parks:
    parks = pd.DataFrame(result["parks"])
    if parks.empty:
        st.info("No tech parks for these cities in config.json.")
    else:
        park_cities = [c for c in result["cities"] if c in set(parks["city"])]
        pc = st.selectbox("City", park_cities, key="park_city")
        no_parks = [c for c in result["cities"] if c not in park_cities]
        if no_parks:
            st.caption(f"No tech park lists yet for {', '.join(no_parks)}: their companies with openings are in "
                       "the All companies tab.")
        p = parks[parks["city"] == pc]
        for col, default in (("list", ""), ("top20", False)):
            if col not in p:  # results from before the park survey
                p = p.assign(**{col: default})
        summary = (p.groupby(["park", "area"], sort=False)
                     .agg(Top20=("top20", "first"), List=("list", "first"),
                          Count=("company", lambda s: sum(1 for x in s if not x.startswith("("))),
                          Companies=("company", lambda s: ", ".join(x for x in s if not x.startswith("("))),
                          Openings=("openings", "sum")).reset_index())
        n_top = int(summary["Top20"].sum())
        st.caption(f"{len(summary)} IT parks in {pc}, the {n_top or len(summary)} main ones first. "
                   "Openings = live matching openings at companies in that park. "
                   "List: an official SEZ unit list names every company registered in the park's SEZ part; "
                   "government approval papers name the companies whose SEZ approvals came up in 2024-2026; "
                   "public pages name only some tenants, so big parks can have more companies than shown.")
        st.dataframe(summary.rename(columns={"park": "Tech park", "area": "Area", "Top20": "Top 20", "List": "List",
                                             "Count": "Companies found"})[
                         ["Tech park", "Area", "Top 20", "Companies found", "Openings", "List", "Companies"]],
                     hide_index=True, width="stretch",
                     column_config={"Companies": st.column_config.TextColumn("Companies", width="large"),
                                    "Top 20": st.column_config.CheckboxColumn("Top 20")})
        st.subheader("Companies in each park")
        park_pick = st.selectbox("Tech park", ["All parks"] + list(summary["park"]), key="park_pick")
        pp = p if park_pick == "All parks" else p[p["park"] == park_pick]
        st.dataframe(
            pp[["park", "company", "how", "openings", "careers"]].rename(columns={
                "park": "Tech park", "company": "Company", "how": "How it's checked", "openings": "Live openings",
                "careers": "Link"}),
            hide_index=True, width="stretch",
            column_config={"Link": st.column_config.LinkColumn("Link", display_text="Open ↗")})
        st.caption("Live job feed: its openings are in the Openings tab. Careers page: open it and search for your role. "
                   "LinkedIn search: that company's internship and entry-level jobs in this city.")
        srcs = pd.DataFrame(result.get("park_lists") or [])
        if not srcs.empty:
            with st.expander("Where each park's company list comes from"):
                s = srcs[srcs["city"] == pc]
                st.dataframe(s[["park", "list", "source", "url"]].rename(columns={
                    "park": "Tech park", "list": "List", "source": "Source", "url": "Link"}),
                    hide_index=True, width="stretch",
                    column_config={"Link": st.column_config.LinkColumn("Link", display_text="Open ↗")})

# ----------------------------------------------------------------- careers pages
with tab_careers:
    car = pd.DataFrame(result["careers"])
    st.caption("Big employers that don't publish a public job feed. Each link opens their careers search, filtered to the city where the site allows it."
               + (" Companies on your skip list are left out." if SKIP else ""))
    if not car.empty:
        cc = st.multiselect("City", result["cities"], placeholder="All cities", key="car_city")
        if cc:
            car = car[car["city"].map(lambda v: any(c in v for c in cc))]
        st.dataframe(car[["company", "city", "parks", "url", "status", "note"]].rename(columns={
            "company": "Company", "city": "City", "parks": "Tech park(s)", "url": "Careers page", "status": "Page status", "note": "Note"}),
            hide_index=True, width="stretch",
            column_config={"Careers page": st.column_config.LinkColumn("Careers page", display_text="Open ↗")})

# ----------------------------------------------------------------- fresher drives
with tab_drives:
    pr = pd.DataFrame(result.get("programmes") or [])
    if pr.empty:
        st.info("Press **Find jobs now** to check the fresher programme pages listed in config.json"
                + (" (companies on your skip list are left out)." if SKIP else "."))
    else:
        st.caption("Big companies' graduate programmes, read on every run. **What the page says** looks for the batch "
                   "years each official page names; when a page's wording about batches changes, it moves to the top. "
                   "Always confirm dates on the official page before you apply."
                   + (" Companies on your skip list are left out." if SKIP else ""))
        moved = pr[pr["changed"]]
        if not moved.empty:
            st.success("Changed since the last run: " + "; ".join(f"{r.company}, {r.programme}" for r in moved.itertuples()))
        st.dataframe(pr[["company", "programme", "status", "evidence", "notes", "since", "url"]].rename(columns={
            "company": "Company", "programme": "Programme", "status": "What the page says",
            "evidence": "Line about the batch", "notes": "Notes (date checked)", "since": "Last change seen",
            "url": "Official page"}),
            hide_index=True, width="stretch",
            column_config={"Official page": st.column_config.LinkColumn("Official page", display_text="Open ↗"),
                           "What the page says": st.column_config.TextColumn(width="medium"),
                           "Line about the batch": st.column_config.TextColumn(width="large"),
                           "Notes (date checked)": st.column_config.TextColumn(width="large")})

# ----------------------------------------------------------------- job boards
with tab_boards:
    st.caption("Ready-made searches on job boards. These open in your browser; the app doesn't scrape them because their terms forbid bots.")
    fb = pd.DataFrame(result.get("fresher_boards") or [])
    if not fb.empty:
        st.subheader(f"For {dict(jf.DEFAULT_PROFILE, **(result.get('profile') or cfg.get('profile') or {}))['graduation_year']} graduates and freshers")
        fcol = st.columns([2, 3])
        fc = fcol[0].selectbox("City", result["cities"], key="fresh_city")
        sel = fb[fb["city"] == fc]
        if "kind" in sel:  # results saved before 16 Dec 2026 have no Type or Role
            kinds = fcol[1].multiselect("Show", ["Internship", "Job"], default=["Internship", "Job"], key="fresh_kind",
                                        placeholder="Internships and jobs")
            if kinds:
                sel = sel[sel["kind"].isin(kinds)]
            sel = sel.assign(role=sel["role"].replace("", "All roles"))
        cols = [c for c in ("kind", "role", "what", "site", "url") if c in sel]
        st.dataframe(sel[cols].rename(columns={"kind": "Type", "role": "Role", "what": "What", "site": "Site", "url": "Link"}),
                     hide_index=True, width="stretch",
                     column_config={"Link": st.column_config.LinkColumn("Link", display_text="Open ↗")})
        st.subheader("Role searches (last 7 days, entry level where the site supports it)")
    b = pd.DataFrame(result["boards"])
    if not b.empty:
        bc = st.selectbox("City", result["cities"], key="board_city")
        grid = b[b["city"] == bc].pivot_table(index="search", columns="board", values="url", aggfunc="first").reset_index()
        st.dataframe(grid.rename(columns={"search": "Search"}), hide_index=True, width="stretch",
                     column_config={c: st.column_config.LinkColumn(c, display_text="Open ↗")
                                    for c in grid.columns if c != "search"})

# ----------------------------------------------------------------- run log
with tab_log:
    log = pd.DataFrame(result["runlog"])
    if not log.empty:
        log["note"] = log["note"].map(jf.plain_note)
        ok = log[log["status"] == "ok"]
        st.caption(f"{len(ok)} company job feeds read, {int(ok['jobs_total'].sum())} jobs scanned, "
                   f"{len(log) - len(ok)} feeds failed. Run took {result['seconds'] // 60} min {result['seconds'] % 60} s.")
        if result.get("timings"):
            st.caption("Time per stage: " + " · ".join(f"{k} {v // 60} min {v % 60} s" if v >= 60 else f"{k} {v} s"
                                                       for k, v in result["timings"].items())
                       + (f" · {result['probes_skipped']} auto-detect names skipped (no job board found in the last "
                          f"{jf.PROBE_RECHECK_DAYS} days)" if result.get("probes_skipped") else ""))
        st.dataframe(log.sort_values(["status", "matched"], ascending=[True, False]), hide_index=True, width="stretch")
