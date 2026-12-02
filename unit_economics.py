"""
WKT Unit Economics sheet
========================
Rewrites one tab ("Unit Economics") in the WKT Unit Economics Google Sheet on every run.
Everything is recomputed from scratch, so lifetime retention (and LTGP) for older months keeps
rising as late returns land. Sections, top to bottom: monthly, weekly, daily (per channel:
Facebook, Google, Total), then techs weekly.

Run (from ~/wkt-reports):
    ~/venv/bin/python unit_economics.py                   # pull everything, rewrite the sheet
    ~/venv/bin/python unit_economics.py --test            # print, change nothing
    ~/venv/bin/python unit_economics.py --xero-code CODE  # one-off: swap a Xero auth code for tokens

Lead, booking, retention and utilisation rules are imported from weekly_report.py (one source of truth).

Definitions
  Spend        Meta Ads + Google Ads APIs, by day (ex GST).
  Leads        lead emails in admin@ (weekly_report rules), repeat enquiries within 30 days merged.
  CPL          spend / leads.
  Booked       job on the calendar (or Completed) within 30 days of the lead.
  Throughput   booked / leads.
  Reached      lead had a connected RingCentral call (either direction, >= REACHED_MIN_SECS) with
               their number, from 1 day before to 30 days after the lead.
  Conversion   booked reached leads / reached leads.
  CAC          CPL / throughput.
  ASP          first earned sale per booked lead, ex GST.
  GP           ASP x GM (gross profit per customer on the first job).
  GM           Xero P&L gross profit / income for that month. Before TECH_WAGES_IN_COS_FROM, tech
               wages + super sat outside cost of sales, so they're taken from Xero pay runs (techs in
               TECH_PAYROLL_NAMES, pro-rated by day) and subtracted. Months without a figure (e.g. the
               current month) use the latest month that has one.
  Retention    lifetime retention of the cohort due that month, recomputed every run. The current
               month uses last month.
  LTGP         GP / (1 - lifetime retention).
  Utilisation  weekly_report rules: Sat-Fri weeks, 8h per tech per working day, booked job time plus
               gaps <= 1h. A tech only counts in a week they worked.
  $1,500 days  each tech-day is one event. Worked day = tech has anything on the calendar or completed
               a job that day. Hit = jobs they completed that day total > $1,500 ex GST.
"""
import os
import sys
import json
import time
import argparse
from collections import defaultdict
from datetime import date, datetime, timedelta, timezone

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
try:
    from dotenv import load_dotenv
    load_dotenv(os.path.join(HERE, ".env"))                                  # SM8, Microsoft, ads, Xero
    load_dotenv(os.path.join(HERE, "..", "wkt-retention", ".env"))           # RingCentral, Google key
except ImportError:
    pass

import weekly_report as wr                                                   # noqa: E402

# ── Settings ──────────────────────────────────────────────────────────────────
SHEET_ID           = os.getenv("UE_SHEET_ID")
START              = date.fromisoformat(os.getenv("UE_START", "2026-05-01")).replace(day=1)
SPEND_FROM         = wr.week_start(START)        # first week may start before START
DAILY_DAYS         = 60
GST                = 1.10
REACHED_MIN_SECS   = 45                          # shorter connected calls = voicemail / hang-up
REACH_BEFORE_DAYS  = 1
REACH_AFTER_DAYS   = 30
DAY_REVENUE_TARGET = 1500                        # ex GST
CHANNELS           = ["Facebook", "Google"]
RC_SERVER          = os.getenv("RC_SERVER_URL", "https://platform.ringcentral.com")
RC_CACHE           = os.path.join(HERE, "rc_calls_cache.json")
XERO_TOKENS        = os.path.join(HERE, "xero_tokens.json")
XERO_REDIRECT      = os.getenv("XERO_REDIRECT_URI", "https://localhost")
XERO_SCOPES        = os.getenv("XERO_SCOPES", "offline_access accounting.reports.profitandloss.read "
                                              "payroll.payruns.read payroll.payslip.read")
TECH_WAGES_IN_COS_FROM = (2026, 10)              # from this month Xero cost of sales includes tech wages
# names exactly as they appear on Xero payslips (Xero spells Hayden "Johnson", Archie "Erchambald")
TECH_PAYROLL_NAMES = ["Sam Dickinson", "Dominic Richardson", "Greg Edwards", "Ethan McDougall",
                      "Hayden Johnson", "Erchambald Organon"]
BNE                = timezone(timedelta(hours=10))

TAB = "Unit Economics"
UE_HEADER = ["Period", "Channel", "Spend", "Leads", "CPL", "Booked", "Throughput", "Reached",
             "Booked (reached)", "Conversion", "CAC", "ASP ex GST", "GM", "GP", "Lifetime retention", "LTGP",
             "LTGP:CAC"]
UE_FMT = [None, None, "$#,##0", "0", "$#,##0", "0", "0.00", "0", "0", "0.00", "$#,##0", "$#,##0",
          "0%", "$#,##0", "0%", "$#,##0", "0.0"]
TECH_HEADER = ["Week", "Tech", "Booked h", "Available h", "Utilisation", "Days worked",
               f"Days > ${DAY_REVENUE_TARGET:,}", f"% days > ${DAY_REVENUE_TARGET:,}"]
TECH_FMT = [None, None, "0.0", "0", "0%", "0", "0", "0%"]


WARNINGS = []


def warn(msg):
    WARNINGS.append(msg)
    print(f"WARNING: {msg}")


# ── Ad spend ──────────────────────────────────────────────────────────────────
def meta_spend(since, until):
    tok, acct = os.getenv("META_ACCESS_TOKEN"), os.getenv("META_AD_ACCOUNT_ID")
    if not tok or not acct:
        warn("META_ACCESS_TOKEN / META_AD_ACCOUNT_ID not set - Facebook spend left blank")
        return None
    acct = acct if acct.startswith("act_") else f"act_{acct}"
    url = f"https://graph.facebook.com/{os.getenv('META_API_VERSION', 'v23.0')}/{acct}/insights"
    params = {"fields": "spend", "level": "account", "time_increment": 1, "limit": 500,
              "time_range": json.dumps({"since": since.isoformat(), "until": until.isoformat()}),
              "access_token": tok}
    out = {}
    print("Fetching Meta spend...")
    while url:
        r = requests.get(url, params=params, timeout=60)
        if r.status_code != 200:
            sys.exit(f"Meta API error {r.status_code}: {r.text[:300]}")
        d = r.json()
        for row in d.get("data", []):
            out[date.fromisoformat(row["date_start"])] = float(row.get("spend") or 0)
        url, params = (d.get("paging") or {}).get("next"), None
    print(f"  {len(out)} days, ${sum(out.values()):,.0f}")
    return out


def google_spend(since, until):
    need = ["GOOGLE_ADS_DEVELOPER_TOKEN", "GOOGLE_ADS_CLIENT_ID", "GOOGLE_ADS_CLIENT_SECRET",
            "GOOGLE_ADS_REFRESH_TOKEN", "GOOGLE_ADS_CUSTOMER_ID"]
    missing = [k for k in need if not os.getenv(k)]
    if missing:
        warn(f"{', '.join(missing)} not set - Google spend left blank")
        return None
    print("Fetching Google Ads spend...")
    t = requests.post("https://oauth2.googleapis.com/token", timeout=30, data={
        "client_id": os.environ["GOOGLE_ADS_CLIENT_ID"], "client_secret": os.environ["GOOGLE_ADS_CLIENT_SECRET"],
        "refresh_token": os.environ["GOOGLE_ADS_REFRESH_TOKEN"], "grant_type": "refresh_token"})
    if t.status_code != 200:
        sys.exit(f"Google OAuth error {t.status_code}: {t.text[:300]}")
    h = {"Authorization": f"Bearer {t.json()['access_token']}",
         "developer-token": os.environ["GOOGLE_ADS_DEVELOPER_TOKEN"], "Content-Type": "application/json"}
    if os.getenv("GOOGLE_ADS_LOGIN_CUSTOMER_ID"):
        h["login-customer-id"] = os.environ["GOOGLE_ADS_LOGIN_CUSTOMER_ID"].replace("-", "")
    cid = os.environ["GOOGLE_ADS_CUSTOMER_ID"].replace("-", "")
    ver = os.getenv("GOOGLE_ADS_API_VERSION", "v21")
    q = ("SELECT segments.date, metrics.cost_micros FROM customer "
         f"WHERE segments.date BETWEEN '{since.isoformat()}' AND '{until.isoformat()}'")
    r = requests.post(f"https://googleads.googleapis.com/{ver}/customers/{cid}/googleAds:searchStream",
                      headers=h, json={"query": q}, timeout=120)
    if r.status_code != 200:
        sys.exit(f"Google Ads API error {r.status_code} (version {ver}): {r.text[:300]}")
    out = defaultdict(float)
    for batch in r.json():
        for row in batch.get("results", []):
            out[date.fromisoformat(row["segments"]["date"])] += int(row["metrics"].get("costMicros", 0)) / 1e6
    print(f"  {len(out)} days, ${sum(out.values()):,.0f}")
    return dict(out)


# ── Xero gross margin ─────────────────────────────────────────────────────────
def xero_auth_url():
    return ("https://login.xero.com/identity/connect/authorize?response_type=code"
            f"&client_id={os.getenv('XERO_CLIENT_ID', '')}&redirect_uri={XERO_REDIRECT}"
            f"&scope={XERO_SCOPES.replace(' ', '%20')}&state=wkt")


def xero_exchange(code):
    r = requests.post("https://identity.xero.com/connect/token", timeout=30,
                      auth=(os.environ["XERO_CLIENT_ID"], os.environ["XERO_CLIENT_SECRET"]),
                      data={"grant_type": "authorization_code", "code": code, "redirect_uri": XERO_REDIRECT})
    if r.status_code != 200:
        sys.exit(f"Xero code exchange failed {r.status_code}: {r.text[:300]}")
    with open(XERO_TOKENS, "w") as f:
        json.dump(r.json(), f)
    print(f"Xero tokens saved to {XERO_TOKENS}")


def xero_access_token():
    if not os.getenv("XERO_CLIENT_ID") or not os.getenv("XERO_CLIENT_SECRET"):
        return None
    if not os.path.exists(XERO_TOKENS):
        warn("No Xero tokens yet. Open this URL, approve, copy the code= value from the address bar, "
             f"then run: unit_economics.py --xero-code CODE\n  {xero_auth_url()}")
        return None
    with open(XERO_TOKENS) as f:
        old = json.load(f)
    r = requests.post("https://identity.xero.com/connect/token", timeout=30,
                      auth=(os.environ["XERO_CLIENT_ID"], os.environ["XERO_CLIENT_SECRET"]),
                      data={"grant_type": "refresh_token", "refresh_token": old["refresh_token"]})
    if r.status_code != 200:
        sys.exit(f"Xero refresh failed {r.status_code}: {r.text[:200]}\n"
                 f"Re-authorise: {xero_auth_url()}\nthen run --xero-code CODE")
    new = r.json()
    with open(XERO_TOKENS, "w") as f:                    # refresh tokens rotate: always save the new one
        json.dump(new, f)
    return new["access_token"]


def xero_tenant(token):
    if os.getenv("XERO_TENANT_ID"):
        return os.environ["XERO_TENANT_ID"]
    r = requests.get("https://api.xero.com/connections", headers={"Authorization": f"Bearer {token}"}, timeout=30)
    r.raise_for_status()
    conns = r.json()
    if len(conns) != 1:
        sys.exit("Xero: set XERO_TENANT_ID in .env, connections are: "
                 + ", ".join(f"{c['tenantName']}={c['tenantId']}" for c in conns))
    return conns[0]["tenantId"]


def _pl_lines(rows, out):
    for row in rows or []:
        if row.get("Rows"):
            _pl_lines(row["Rows"], out)
        cells = row.get("Cells") or []
        if len(cells) >= 2:
            try:
                out[(cells[0].get("Value") or "").strip().lower()] = float(cells[1].get("Value") or 0)
            except ValueError:
                pass
    return out


def gross_margins(months):
    """months: [(first_day, last_day)] -> {(y, m): margin}. Falls back to the weekly report's margin."""
    token = xero_access_token()
    if not token:
        gm = wr.load_inputs().get("gross_margin", wr.DEFAULT_GROSS_MARGIN)
        warn(f"Xero not connected - using the weekly report's gross margin ({gm:.0%}) for every month")
        return {(a.year, a.month): gm for a, _ in months}
    tenant = xero_tenant(token)
    h = {"Authorization": f"Bearer {token}", "xero-tenant-id": tenant, "Accept": "application/json"}
    early = [(a, b) for a, b in months if (a.year, a.month) < TECH_WAGES_IN_COS_FROM]
    tech_cost = tech_wages_by_month(h, early[0][0], early[-1][1]) if early else {}
    out = {}
    print("Fetching Xero P&L...")
    for a, b in months:
        r = requests.get("https://api.xero.com/api.xro/2.0/Reports/ProfitAndLoss", headers=h, timeout=60,
                         params={"fromDate": a.isoformat(), "toDate": b.isoformat()})
        if r.status_code != 200:
            sys.exit(f"Xero P&L error {r.status_code}: {r.text[:300]}")
        lines = _pl_lines(r.json()["Reports"][0].get("Rows"), {})
        income = lines.get("total trading income") or lines.get("total income")
        gp = lines.get("gross profit")
        if income and gp is not None:
            tw = tech_cost.get((a.year, a.month), 0.0) if (a.year, a.month) < TECH_WAGES_IN_COS_FROM else 0.0
            out[(a.year, a.month)] = (gp - tw) / income
            extra = f", less tech wages+super ${tw:,.0f}" if tw else ""
            print(f"  {a:%b %Y}: income ${income:,.0f}, GP ${gp:,.0f}{extra}, GM {(gp - tw) / income:.1%}")
        else:
            warn(f"Xero P&L {a:%b %Y}: no 'Gross Profit' / 'Total Trading Income' line found")
        time.sleep(1)                                   # Xero allows 60 calls a minute
    return out


def tech_wages_by_month(h, frm, to):
    """Tech wages + super from posted Xero pay runs, pro-rated by day into months. {(y, m): $}."""
    want = {"".join(n.lower().split()): n for n in TECH_PAYROLL_NAMES}
    base = "https://api.xero.com/payroll.xro/1.0"
    print("Fetching Xero pay runs (tech wages before cost of sales included them)...")
    runs, page = [], 1
    while True:
        r = requests.get(f"{base}/PayRuns", headers=h, params={"page": page}, timeout=60)
        if r.status_code != 200:
            sys.exit(f"Xero PayRuns error {r.status_code}: {r.text[:300]}\n"
                     f"If 401/403, re-authorise with payroll access: {xero_auth_url()}")
        batch = r.json().get("PayRuns", [])
        runs += batch
        if len(batch) < 100:
            break
        page += 1

    def xdate(v):                                      # Xero sends /Date(1696118400000+0000)/ or ISO
        v = v or ""
        if v.startswith("/Date("):
            return datetime.fromtimestamp(int(v[6:].split("+")[0].split(")")[0]) / 1000, timezone.utc).date()
        return date.fromisoformat(v[:10])

    out, found, seen_names = defaultdict(float), set(), set()
    for run in runs:
        if run.get("PayRunStatus") != "POSTED":
            continue
        ps, pe = xdate(run["PayRunPeriodStartDate"]), xdate(run["PayRunPeriodEndDate"])
        if pe < frm or ps > to:
            continue
        r = requests.get(f"{base}/PayRuns/{run['PayRunID']}", headers=h, timeout=60)
        if r.status_code != 200:
            sys.exit(f"Xero PayRun error {r.status_code}: {r.text[:300]}")
        time.sleep(1)
        cost = 0.0
        for slip in r.json()["PayRuns"][0].get("Payslips", []):
            name = f"{slip.get('FirstName', '')} {slip.get('LastName', '')}".strip()
            seen_names.add(name)
            key = "".join(name.lower().split())
            if key in want:
                found.add(want[key])
                cost += float(slip.get("Wages") or 0) + float(slip.get("Super") or 0)
        days = (pe - ps).days + 1
        d = ps
        while d <= pe:                                  # spread the pay run evenly over its days
            out[(d.year, d.month)] += cost / days
            d += timedelta(days=1)
    missing = [n for n in TECH_PAYROLL_NAMES if n not in found]
    if missing:
        warn(f"Not found in Xero pay runs {frm:%b %Y}-{to:%b %Y}: {', '.join(missing)}. "
             f"Names on payslips: {', '.join(sorted(seen_names))}")
    for k in sorted(out):
        print(f"  {date(k[0], k[1], 1):%b %Y}: tech wages + super ${out[k]:,.0f}")
    return out


# ── RingCentral: who did we get on the phone ─────────────────────────────────
def rc_token():
    r = requests.post(f"{RC_SERVER}/restapi/oauth/token", timeout=30,
                      auth=(os.environ["RC_CLIENT_ID"], os.environ["RC_CLIENT_SECRET"]),
                      data={"grant_type": "urn:ietf:params:oauth:grant-type:jwt-bearer",
                            "assertion": os.environ["RC_JWT"]})
    if r.status_code != 200:
        sys.exit(f"RingCentral auth failed {r.status_code}: {r.text[:300]}")
    return r.json()["access_token"]


def rc_calls(since):
    """Cached account call log. Returns phone (04...) -> [dates of connected calls >= REACHED_MIN_SECS]."""
    if not all(os.getenv(k) for k in ("RC_CLIENT_ID", "RC_CLIENT_SECRET", "RC_JWT")):
        warn("RingCentral keys not found - Reached / Conversion left blank")
        return None
    cache = {"last_fetch": None, "calls": {}}
    if os.path.exists(RC_CACHE):
        with open(RC_CACHE) as f:
            cache = json.load(f)
    frm = (datetime.fromisoformat(cache["last_fetch"]) - timedelta(days=2)) if cache.get("last_fetch") \
        else datetime.combine(since, datetime.min.time())
    print(f"Reading RingCentral call log since {frm:%Y-%m-%d}...")
    h = {"Authorization": f"Bearer {rc_token()}"}
    params = {"type": "Voice", "view": "Simple", "perPage": 1000, "page": 1,
              "dateFrom": frm.strftime("%Y-%m-%dT%H:%M:%S.000Z")}
    oldest, n = None, 0
    while True:
        r = requests.get(f"{RC_SERVER}/restapi/v1.0/account/~/call-log", headers=h, params=params, timeout=120)
        if r.status_code == 429:
            time.sleep(int(r.headers.get("Retry-After", 60)))
            continue
        if r.status_code != 200:
            sys.exit(f"RingCentral call log error {r.status_code}: {r.text[:300]}")
        d = r.json()
        for rec in d.get("records", []):
            other = rec.get("to") if rec.get("direction") == "Outbound" else rec.get("from")
            phones, _ = wr.extract_contacts((other or {}).get("phoneNumber") or "")
            if not phones or not rec.get("startTime"):
                continue
            day = datetime.fromisoformat(rec["startTime"].replace("Z", "+00:00")).astimezone(BNE).date().isoformat()
            cache["calls"][rec["id"]] = [day, sorted(phones)[0], int(rec.get("duration") or 0), rec.get("result")]
            oldest = min(oldest or day, day)
            n += 1
        if not (d.get("navigation") or {}).get("nextPage"):
            break
        params["page"] += 1
        time.sleep(6)                                   # call log is a "heavy" API: 10 requests a minute
    cache["last_fetch"] = datetime.now(timezone.utc).replace(tzinfo=None).isoformat(timespec="seconds")
    with open(RC_CACHE, "w") as f:
        json.dump(cache, f)
    print(f"  {n} calls read, {len(cache['calls'])} cached")
    first = min((c[0] for c in cache["calls"].values()), default=None)
    if first and date.fromisoformat(first) > START + timedelta(days=7):
        warn(f"RingCentral call history only goes back to {first} - Reached/Conversion before then is understated")
    by_phone = defaultdict(list)
    for day, phone, secs, result in cache["calls"].values():
        if result in ("Accepted", "Call connected") and secs >= REACHED_MIN_SECS:
            by_phone[phone].append(date.fromisoformat(day))
    return by_phone


def mark_reached(eps, by_phone):
    for ep in eps:
        if by_phone is None:
            ep["reached"] = None
            continue
        lo = ep["start"] - timedelta(days=REACH_BEFORE_DAYS)
        hi = ep["start"] + timedelta(days=REACH_AFTER_DAYS)
        ep["reached"] = any(lo <= d <= hi for k in ep["keys"] if k.startswith("p:")
                            for d in by_phone.get(k[2:], []))


# ── Unit economics rows ───────────────────────────────────────────────────────
def latest(dct, d):
    """Value for d's month, or the latest earlier month that has one."""
    keys = [k for k in dct if k <= (d.year, d.month)]
    return dct[max(keys)] if keys else None


def ue_row(label, ch, eps, spend, frm, to, gm, ret):
    chans = CHANNELS if ch == "Total" else [ch]
    pool = [e for e in eps if e["channel"] in chans and frm <= e["start"] <= to]
    leads = len(pool)
    booked = sum(1 for e in pool if e["booked"])
    sp = None if any(spend[c] is None for c in chans) else \
        sum(v for c in chans for d, v in spend[c].items() if frm <= d <= to)
    if pool and pool[0]["reached"] is None:
        reached = rb = conv = None
    else:
        rp = [e for e in pool if e["reached"]]
        reached, rb = len(rp), sum(1 for e in rp if e["booked"])
        conv = rb / reached if reached else None
    vals = [e["first_value"] / GST for e in pool if e["booked"] and e["first_value"] is not None]
    asp = sum(vals) / len(vals) if vals else None
    cpl = sp / leads if sp is not None and leads else None
    thru = booked / leads if leads else None
    cac = cpl / thru if cpl is not None and thru else None
    gp = asp * gm if asp is not None and gm is not None else None
    ltgp = gp / (1 - ret) if gp is not None and ret is not None and ret < 1 else None
    ratio = ltgp / cac if ltgp is not None and cac else None
    return [label, ch, sp, leads, cpl, booked, thru, reached, rb, conv, cac, asp, gm, gp, ret, ltgp, ratio]


def periods(today):
    months, m = [], START
    while m <= today:
        end = wr.add_months(m, 1) - timedelta(days=1)
        months.append((f"{m:%b %Y}" + (" (MTD)" if end > today else ""), m, min(end, today)))
        m = wr.add_months(m, 1)
    weeks, ws = [], SPEND_FROM
    while ws <= today:
        we = ws + timedelta(days=6)
        weeks.append((f"Wk {ws:%d %b %y}" + (" (WTD)" if we > today else ""), ws, min(we, today)))
        ws += timedelta(days=7)
    days = [(f"{d:%a %d %b %y}", d, d) for d in (today - timedelta(days=i) for i in range(DAILY_DAYS))]
    return months[::-1], weeks[::-1], days


def ue_blocks(eps, spend, gm_by_month, ret_by_month, today):
    months, weeks, days = periods(today)
    blocks = []
    for title, plist in (("MONTHLY", months), ("WEEKLY (Sat-Fri)", weeks), (f"DAILY (last {DAILY_DAYS} days)", days)):
        rows = []
        for label, a, b in plist:
            gm, ret = latest(gm_by_month, a), latest(ret_by_month, a)
            rows += [ue_row(label, ch, eps, spend, a, b, gm, ret) for ch in CHANNELS + ["Total"]]
        blocks.append((title, UE_HEADER, rows))
    return blocks


# ── Techs ─────────────────────────────────────────────────────────────────────
def tech_blocks(sm8, inp, today):
    techs = wr.resolve_techs(inp.get("techs") or wr.DEFAULT_TECHS, sm8["staff"])      # uuid -> name
    worked = defaultdict(set)                                                           # uuid -> dates
    for a in sm8["jobactivity"]:
        if wr.is_active(a) and a.get("staff_uuid") in techs:
            s = wr.parse_dt(a.get("start_date"))
            if s:
                worked[a["staff_uuid"]].add(s.date())
    rev = defaultdict(float)                                                            # (uuid, date) -> ex GST
    for j in sm8["job"]:
        u = j.get("completion_actioned_by_uuid")
        if u in techs and wr.is_active(j) and (j.get("status") or "").lower() == "completed":
            cd = wr.parse_date(j.get("completion_date"))
            if cd:
                rev[(u, cd)] += float(j.get("total_invoice_amount") or 0) / GST
                worked[u].add(cd)

    rows = []
    last_full = wr.week_start(today) - timedelta(days=7)
    ws = last_full
    while ws >= SPEND_FROM:
        we = ws + timedelta(days=6)
        util = {name: (b, a) for name, b, a in wr.utilisation(sm8["jobactivity"], wr.working_days(ws, end=we), techs)["rows"]}
        tb = ta = td = th = 0
        week_rows = []
        for u, name in techs.items():
            days = [d for d in worked[u] if ws <= d <= we]
            if not days:
                continue                                    # didn't work this week: left out
            hits = sum(1 for d in days if rev[(u, d)] > DAY_REVENUE_TARGET)
            b, a = util[name]
            week_rows.append([f"Wk {ws:%d %b %y}", name, b, a, b / a if a else None, len(days), hits, hits / len(days)])
            tb, ta, td, th = tb + b, ta + a, td + len(days), th + hits
        if week_rows:
            rows += week_rows + [[f"Wk {ws:%d %b %y}", "All techs", tb, ta, tb / ta if ta else None, td, th,
                                  th / td if td else None]]
        ws -= timedelta(days=7)
    return [("TECHS WEEKLY (Sat-Fri, complete weeks)", TECH_HEADER, rows)]


# ── Google Sheet ──────────────────────────────────────────────────────────────
def open_sheet():
    import gspread
    creds = os.getenv("GSHEET_CREDS", "gcp-service-account.json")
    if not os.path.isabs(creds):
        for base in (os.path.join(HERE, "..", "wkt-retention"), HERE):
            if os.path.exists(os.path.join(base, creds)):
                creds = os.path.join(base, creds)
                break
    return gspread.service_account(filename=creds).open_by_key(SHEET_ID)


def fmt_cell(v, f):
    """Plain text values formatted in Python, so the tab needs no sheet formatting."""
    if v is None or v == "":
        return ""
    if not f or not isinstance(v, (int, float)):
        return v
    if f.startswith("$"):
        return f"${v:,.0f}"
    if f.endswith("%"):
        return f"{v:.0%}"
    if f == "0.00":
        return f"{v:.2f}"
    if f == "0.0":
        return f"{v:.1f}"
    return f"{v:,.0f}"


def write_tab(sh, sections, note):
    """sections: [(blocks, fmts)]. Everything goes on one tab, stacked."""
    import gspread
    try:
        ws = sh.worksheet(TAB)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=TAB, rows=100, cols=len(UE_HEADER))
    values = [[note]]
    for blocks, fmts in sections:
        for heading, header, rows in blocks:
            values += [[], [heading], header] + [[fmt_cell(v, f) for v, f in zip(r, fmts)] for r in rows]
    ws.clear()
    ws.resize(rows=len(values) + 5, cols=len(UE_HEADER))
    ws.update(values=values, range_name="A1", value_input_option="USER_ENTERED")
    print(f"Wrote tab '{TAB}' ({len(values)} rows)")


def print_block(heading, header, rows, n):
    print(f"\n{heading}")
    print("  " + " | ".join(header))
    for r in rows[:n]:
        print("  " + " | ".join("" if v is None else (f"{v:,.2f}" if isinstance(v, float) else str(v)) for v in r))


# ── Main ──────────────────────────────────────────────────────────────────────
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--test", action="store_true", help="print, don't write the sheet")
    ap.add_argument("--xero-code", help="one-off: exchange a Xero auth code for tokens")
    args = ap.parse_args()
    if args.xero_code:
        xero_exchange(args.xero_code.strip())
        return
    if not SHEET_ID and not args.test:
        sys.exit("Set UE_SHEET_ID in ~/wkt-reports/.env (the ID from the new sheet's URL).")

    today = date.today()                                                    # server runs on Brisbane time
    sm8 = wr.fetch_sm8()
    leads = wr.fetch_leads(today)
    first_lead = min((L["received"] for L in leads), default=None)
    if first_lead and date.fromisoformat(first_lead) > SPEND_FROM:
        warn(f"Lead emails only go back to {first_lead} - leads before then are missing (set UE_START later)")
    eps = wr.attach_bookings(wr.build_episodes(leads), wr.contact_index(sm8),
                             wr.booked_jobs_by_company(sm8["job"], sm8["jobactivity"]))
    mark_reached(eps, rc_calls(SPEND_FROM - timedelta(days=REACH_BEFORE_DAYS)))

    spend = {"Facebook": meta_spend(SPEND_FROM, today), "Google": google_spend(SPEND_FROM, today)}

    complete, m = [], START
    while wr.add_months(m, 1) <= today.replace(day=1):
        complete.append((m, wr.add_months(m, 1) - timedelta(days=1)))
        m = wr.add_months(m, 1)
    gm_by_month = gross_margins(complete)

    series, _ = wr.retention_series(sm8["job"], sm8["jobactivity"], sm8.get("jobmaterial", []), today)
    if "lifetime_all" not in series:
        sys.exit("weekly_report.py is missing the 'lifetime_all' retention series (see setup step 2).")
    ret_by_month = {}
    for lab, pct in series["lifetime_all"]:
        dt = datetime.strptime(lab, "%b %Y")
        ret_by_month[(dt.year, dt.month)] = pct / 100

    ue = ue_blocks(eps, spend, gm_by_month, ret_by_month, today)
    tech = tech_blocks(sm8, wr.load_inputs(), today)

    stamp = datetime.now(BNE).strftime("%d %b %Y %H:%M")
    note = f"Updated {stamp}. Rewritten every run: don't type in this tab."
    if WARNINGS:
        note += "  WARNINGS: " + " | ".join(w.split("\n")[0] for w in WARNINGS)

    if args.test:
        print_block(*ue[0], 12)
        print_block(*tech[0], 12)
        return
    sh = open_sheet()
    write_tab(sh, [(ue, UE_FMT), (tech, TECH_FMT)], note)


if __name__ == "__main__":
    main()
