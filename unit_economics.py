"""
WKT Unit Economics sheet
========================
Rewrites one tab ("Unit Economics") in the WKT Unit Economics Google Sheet on every run.
Everything is recomputed from scratch, so lifetime retention (and LTGP) for older months keeps
rising as late returns land. Sections, newest first: monthly, weekly (Sat-Fri), daily (last 60
days). Each period has a Facebook, Google and Total row; tech metrics are on the Total row.

A second tab, "GP to Total Cost", shows gross profit per employee and staff group against what
they cost (lifetime, monthly, weekly). The plain-English method is written at the top of that tab.

Run (from ~/wkt-reports):
    ~/venv/bin/python unit_economics.py                   # pull everything, rewrite the sheet
    ~/venv/bin/python unit_economics.py --test            # print, change nothing
    ~/venv/bin/python unit_economics.py --xero-code CODE  # one-off: swap a Xero auth code for tokens

Lead, booking, retention and utilisation rules come from weekly_report.py (one source of truth).

Definitions
  Spend        Facebook: Meta Ads API, excluding "Job Ads" campaigns. Google: the "WKT Google Ads Spend" sheet, written daily by a
               Google Ads script. Both by day, ex GST.
  Leads        lead emails in admin@ (weekly_report rules), repeat enquiries within 30 days merged.
  CPL          spend / leads.
  Booked       job on the calendar (or Completed) within 30 days of the lead.
  Throughput   booked / leads.
  Reached      from 1 day before to 30 days after the lead: a connected RingCentral call (either
               direction, >= 45s) with their number, OR a reply to our ServiceM8 SMS/email (ServiceM8
               notifies admin@ from messaging-service@post.servicem8.com with the customer's name;
               matched by name to a contact on the lead's own ServiceM8 client).
  Reached %    reached / leads.
  Conversion   booked reached leads / reached leads.
  CAC          CPL / throughput.
  ASP (<30d)   earned sales ex GST within 30 days of the lead (1 day grace before), averaged over
               booked leads with a sale.
  GM           Xero P&L gross profit / income for that month (tech wages are in cost of sales from
               May 2026). Months without a figure (e.g. the current month) use the latest one.
  GP           ASP (<30d) x GM.   GP:CAC = GP / CAC.
  Retention    lifetime retention of the cohort due that month, recomputed every run. The current
               month uses last month.
  LTGP         (average spend ex GST in the 12 months from the customer's first job x GM)
               / (1 - lifetime retention). Recent customers rise each run as their year fills in.
  Tech util    booked hours / (8h x working days), booked hours per weekly_report rules (job time
               plus gaps <= 1h). A tech counts as available for every working day of any Sat-Fri
               week they worked. Can exceed 100%.
  Tech $1,500  % of tech-days worked where the jobs that tech completed that day total > $1,500
               ex GST. Each tech-day is one event. Worked = anything on the calendar or a completion.
  12-mo spend  average spend ex GST in the 12 months from the customer's first job (feeds LTGP).
  GP/lead 30d  (sum of ASP (<30d) sales x GM - spend) / leads.
  LTGP/lead    (sum of ASP (per year) sales / (1 - retention) x GM - spend) / leads.
  Revenue      Xero sales invoices dated in the period, ex GST (Total row).
  Net profit   Xero P&L Net Profit for the period, weekly and monthly only (Total row).
  Debt %       Xero sales invoices dated in the period: amount still owing / invoice total.
               Recomputed every run, so it falls as debt is recovered.
"""
import os
import sys
import json
import time
import argparse
import math
from collections import defaultdict
from datetime import date, datetime, timedelta, timezone

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
try:
    from dotenv import load_dotenv
    load_dotenv(os.path.join(HERE, ".env"))                                  # SM8, Microsoft, Meta, Xero
    load_dotenv(os.path.join(HERE, "..", "wkt-retention", ".env"))           # RingCentral, Google key
except ImportError:
    pass

import weekly_report as wr                                                   # noqa: E402

# ── Settings ──────────────────────────────────────────────────────────────────
SHEET_ID           = os.getenv("UE_SHEET_ID")
GOOGLE_SPEND_SHEET = os.getenv("GOOGLE_SPEND_SHEET_ID", "1fpSD_GA49S7PYyzQrDH85pjFBarcBDPrIggqHwA9XV0")
START              = date.fromisoformat(os.getenv("UE_START", "2026-05-01")).replace(day=1)
SPEND_FROM         = wr.week_start(START)        # first week may start before START
DAILY_DAYS         = 60
GST                = 1.10
REACHED_MIN_SECS   = 45                          # shorter connected calls = voicemail / hang-up
REACH_BEFORE_DAYS  = 1
REACH_AFTER_DAYS   = 30
DAY_REVENUE_TARGET = 1500                        # ex GST
CHANNELS           = ["Facebook", "Google"]
META_EXCLUDE_CAMPAIGNS = ("job ad",)              # Meta campaigns whose name contains this aren't customer ads
RC_SERVER          = os.getenv("RC_SERVER_URL", "https://platform.ringcentral.com")
RC_CACHE           = os.path.join(HERE, "rc_calls_cache.json")
XERO_TOKENS        = os.path.join(HERE, "xero_tokens.json")
XERO_REDIRECT      = os.getenv("XERO_REDIRECT_URI", "https://localhost")
XERO_SCOPES        = os.getenv("XERO_SCOPES", "offline_access accounting.reports.profitandloss.read "
                                              "accounting.invoices.read payroll.payruns.read payroll.payslip.read")
PAYROLL_CACHE      = os.path.join(HERE, "payroll_cache.json")
DEMAND_SHEET       = os.getenv("DEMAND_SHEET_ID", "1ZYlZqqL2fNN1--t282adwLe1vnUfaEUIOjsaQDViWjU")
BOOKING_LOG_TAB    = "Sales Dashboard"
REP_FROM           = date(2026, 11, 25)          # booking credit per rep exists from here
WORKERS_COMP       = 0.02563                     # WorkCover Qld 2026-27, WIC 731204 Building Pest Control. Update each July
PAYROLL_TAX        = 0.0                         # under the QLD threshold (Dec 2026)
LABOUR_WORDS       = ("wage", "salar", "super", "payroll", "workcover", "workers comp", "workers' comp")

# Staff in the GP to Total Cost tab. Owners and customer service are left out on purpose.
# (group, name shown, names on Xero payslips, names in ServiceM8 / the Sales Dashboard booking log)
STAFF = [
    ("Tech: termite + general pest", "Sam Dickinson", ["Sam Dickinson"], ["Sam Dickinson"]),
    ("Tech: termite + general pest", "Hayden Johnston", ["Hayden Johnson", "Hayden Johnston"], ["Hayden Johnston", "Hayden Johnson"]),
    ("Tech: termite + general pest", "Lee McCarthy", ["Lee McCarthy"], ["Lee McCarthy"]),
    ("Tech: termite + general pest", "Greg Edwards", ["Greg Edwards"], ["Greg Edwards"]),
    ("Tech: termite + general pest", "Ethan McDougall", ["Ethan McDougall", "Ethan Mcdougall"], ["Ethan McDougall", "Ethan Mcdougall"]),
    ("Tech: termite + general pest", "Dominic Richardson", ["Dominic Richardson"], ["Dominic Richardson"]),
    ("Tech: termite + general pest", "Archie Organon", ["Erchambald Organon", "Archie Organon"], ["Archie Organon", "Erchambald Organon"]),
    ("Tech: general pest", "Lee Steinel", ["Lee Steinel", "Lee Steindl"], ["Lee Steindl", "Lee Steinel"]),
    ("Phone: inbound closer", "Nathan Jensen", ["Nathan Jensen"], ["Nathan Jensen"]),
    ("Phone: senior outbound", "Jesse Lal", ["Jesse Lal", "Jesse Lyle"], ["Jesse Lal", "Jesse Lyle"]),
]
TECH_GROUPS  = ["Tech: termite + general pest", "Tech: general pest", "Tech: unqualified"]
PHONE_GROUPS = ["Phone: inbound closer", "Phone: senior outbound", "Phone: junior outbound"]
OWNER_TECHS        = ["Max Horvath"]             # owner who does jobs: counted as a full-time tech in capacity
TRAINEE_FACTOR     = 0.7                         # a trainee halves job times, but drive time doesn't halve
FULL_FILL          = 0.90                        # fill at or above this = full
HIRE_LEAD_DAYS     = 28                          # time to get a tech hired and started
CURVES_TAB         = "Spend Curves"
CAP_HEADER = ["Period", "Capacity h", "Booked / forecast h", "Fill %", "Techs needed", "Techs now", "Gap",
              "Hire by", "Planned Facebook spend", "Planned Google spend", "Spend used (FB / Google)"]
CAP_FMT = [None, "n", "n", "%", "1", "1", "1", None, "$", "$", None]
REC_HEADER = ["Channel", "Max CPL (type)", "Recommended spend / month", "Leads at that spend", "Average CPL",
              "Cost of the last lead", "Note"]
DEFAULT_MAX_CPL = {"Facebook": 35.0, "Google": None}   # used only until a value is typed into the sheet

NOTES = {
    # Unit Economics columns
    "Spend": "Ad spend in the period, ex GST (Meta Ads API; Google Ads script sheet).",
    "Leads": "Lead emails in admin@ (Facebook / Google). Repeat enquiries within 30 days count once.",
    "CPL": "Spend / Leads.",
    "Booked": "Leads with a job on the calendar (or completed) within 30 days of the lead.",
    "Throughput": "Booked / Leads.",
    "Reached": "Leads with a connected call of 45s+ (RingCentral) or an SMS/email reply (ServiceM8), from 1 day "
               "before to 30 days after the lead.",
    "Reached %": "Reached / Leads.",
    "Booked (reached)": "Reached leads that booked.",
    "Conversion": "Booked (reached) / Reached.",
    "CAC": "CPL / Throughput = ad cost per booked customer.",
    "ASP (<30 days)": "Average sales ex GST within 30 days of the lead, per booked lead with a sale.",
    "ASP (per year)": "Average sales ex GST in the 12 months from the customer's first job.",
    "GM": "Xero gross profit / income for that month. Current month uses the last full month.",
    "GP": "ASP (<30 days) x GM.",
    "GP:CAC": "GP / CAC.",
    "Lifetime retention": "Share of customers due that month (serviced 12 months earlier) who have ever "
                          "rebooked. Recalculated every run, so recent months rise.",
    "LTGP": "ASP (per year) x GM / (1 - Lifetime retention).",
    "LTGP:CAC": "LTGP / CAC.",
    "GP / lead (<30 days)": "(Sales within 30 days of the leads x GM - Spend) / Leads.",
    "LTGP / lead (per year)": "(Sum of yearly sales / (1 - Lifetime retention) x GM - Spend) / Leads.",
    "Revenue ex GST": "Xero sales invoices dated in the period, ex GST.",
    "Net profit": "Xero Profit & Loss net profit for the period (weekly and monthly).",
    "Tech utilisation": "Booked hours (job time + gaps of 1h or less) / (8h x working days), techs who worked "
                        "that week.",
    f"% tech-days > ${DAY_REVENUE_TARGET:,}": f"Share of tech-days where that tech's completed jobs total over "
                                             f"${DAY_REVENUE_TARGET:,} ex GST.",
    "Unrecovered debt %": "Amount still owing / invoice total, Xero invoices dated in the period. Falls as "
                          "debt is paid.",
    "Booking window (days)": "Median business days from booking to job date (Sales Dashboard booking log).",
    # Capacity block
    "Capacity h": "Techs on the team (incl. Max Horvath as full-time, trainees x 0.7) x 8h x working days (Mon-Fri "
                  "minus public holidays) minus their leave entered in ServiceM8.",
    "Booked / forecast h": "Next 2 weeks: hours already booked (job time + gaps of 1h or less for driving). "
                           "Months: forecast = (A returning customers: avg of last 3 months + B new from ads: "
                           "leads from the spend curve x throughput x hours per booked lead + C follow-ups: "
                           "avg of last 3 months + D other: avg of last 3 months) x drive factor. All techs' "
                           "jobs incl. Max Horvath's.",
    "Fill %": f"Booked / forecast h / Capacity h. {FULL_FILL:.0%}+ = full.",
    "Techs needed": "Booked / forecast h / capacity per tech in that period.",
    "Techs now": "Techs on the team now (paid in the last 2 weeks) + Max Horvath as full-time; trainees count 0.7.",
    "Gap": "Techs needed - Techs now. Positive = short.",
    "Hire by": f"{HIRE_LEAD_DAYS} days before the period starts, shown when Fill % is {FULL_FILL:.0%}+.",
    "Planned Facebook spend": "Type your planned Facebook spend for that month (ex GST). Kept between runs. "
                              "Blank = current 28-day pace.",
    "Planned Google spend": "Type your planned Google spend for that month (ex GST). Kept between runs. "
                            "Blank = current 28-day pace.",
    "Spend used (FB / Google)": "Spend the forecast used for that month.",
    # Recommended spend block (information only)
    "Max CPL (type)": "Type the highest AVERAGE cost per lead you'll accept for this channel (ex GST). Kept "
                      "between runs. Blank = no recommendation.",
    "Recommended spend / month": "Monthly spend at which average CPL reaches your Max CPL, read off the spend "
                                 "curve (Spend Curves tab). Never above the highest month actually run. "
                                 "INFORMATION ONLY: not used in the hiring forecast (that uses Planned spend "
                                 "or the current pace). The curve is fitted on few, noisy months (Google is "
                                 "unreliable), so treat it as a starting point: change spend for 3-4 weeks and "
                                 "check the actual CPL and GP:CAC below before committing.",
    "Leads at that spend": "Leads per month the curve predicts at the recommended spend. Real months have "
                           "missed the curve by 30%+.",
    "Average CPL": "Recommended spend / Leads at that spend.",
    "Cost of the last lead": "What the extra leads at the top of that spend cost (marginal CPL = average CPL / "
                             "b). Higher than the average because each extra dollar brings fewer leads.",
    # GP to Total Cost
    "Gross profit": "Techs: revenue ex GST - non-labour costs. Phone team: booked revenue x Xero gross margin.",
    "Total cost": "Wages (incl. commission) + super + workers' comp 2.563% + payroll tax (0).",
    "GP to Total Cost": "Gross profit / Total cost.",
}
GP_TAB = "GP to Total Cost"
GP_HEADER = ["Period", "Group", "Employee", "Paid to", "Revenue ex GST", "Gross profit", "Total cost",
             "GP to Total Cost"]
GP_FMT = [None, None, None, None, "$", "$", "$", "1"]
SM8_REPLY_SENDER   = "messaging-service@post.servicem8.com"
REPLY_CACHE        = os.path.join(HERE, "sm8_replies_cache.json")
BNE                = timezone(timedelta(hours=10))

TAB = "Unit Economics"
HEADER = ["Period", "Channel", "Spend", "Leads", "CPL", "Booked", "Throughput", "Reached", "Reached %",
          "Booked (reached)", "Conversion", "CAC", "ASP (<30 days)", "ASP (per year)", "GM", "GP", "GP:CAC",
          "Lifetime retention", "LTGP", "LTGP:CAC", "GP / lead (<30 days)", "LTGP / lead (per year)", "Revenue ex GST", "Net profit", "Tech utilisation",
          f"% tech-days > ${DAY_REVENUE_TARGET:,}", "Unrecovered debt %", "Booking window (days)"]
FMT = [None, None, "$", "n", "$", "n", "2", "n", "%", "n", "2", "$", "$", "$", "%", "$", "1", "%", "$", "1",
       "$", "$", "$", "$", "%", "%", "%", "1"]

WARNINGS = []


def warn(msg):
    WARNINGS.append(msg)
    print(f"WARNING: {msg}")


# ── Google Sheets access ──────────────────────────────────────────────────────
def gclient():
    import gspread
    creds = os.getenv("GSHEET_CREDS", "gcp-service-account.json")
    if not os.path.isabs(creds):
        for base in (os.path.join(HERE, "..", "wkt-retention"), HERE):
            if os.path.exists(os.path.join(base, creds)):
                creds = os.path.join(base, creds)
                break
    return gspread.service_account(filename=creds)


# ── Ad spend ──────────────────────────────────────────────────────────────────
def meta_spend(since, until):
    tok, acct = os.getenv("META_ACCESS_TOKEN"), os.getenv("META_AD_ACCOUNT_ID")
    if not tok or not acct:
        warn("META_ACCESS_TOKEN / META_AD_ACCOUNT_ID not set - Facebook spend left blank")
        return None
    acct = acct if acct.startswith("act_") else f"act_{acct}"
    url = f"https://graph.facebook.com/{os.getenv('META_API_VERSION', 'v23.0')}/{acct}/insights"
    params = {"fields": "campaign_name,spend", "level": "campaign", "time_increment": 1, "limit": 500,
              "time_range": json.dumps({"since": since.isoformat(), "until": until.isoformat()}),
              "access_token": tok}
    out, skipped = {}, 0.0
    print("Fetching Meta spend...")
    while url:
        r = requests.get(url, params=params, timeout=60)
        if r.status_code != 200:
            sys.exit(f"Meta API error {r.status_code}: {r.text[:300]}")
        d = r.json()
        for row in d.get("data", []):
            v = float(row.get("spend") or 0)
            if any(w in (row.get("campaign_name") or "").lower() for w in META_EXCLUDE_CAMPAIGNS):
                skipped += v                                  # recruitment ads, not customer leads
                continue
            day = date.fromisoformat(row["date_start"])
            out[day] = out.get(day, 0.0) + v
        url, params = (d.get("paging") or {}).get("next"), None
    print(f"  {len(out)} days, ${sum(out.values()):,.0f} (job ads excluded: ${skipped:,.0f})")
    return out


def google_spend(gc, since, until):
    """Daily Google Ads cost from the sheet the Google Ads script rewrites every morning."""
    print("Reading Google Ads spend sheet...")
    try:
        rows = gc.open_by_key(GOOGLE_SPEND_SHEET).sheet1.get_values()
    except Exception as e:                                                       # noqa: BLE001
        warn(f"Can't read the Google Ads spend sheet ({e}) - Google spend left blank. "
             f"Is it shared with the bot email?")
        return None
    out = {}
    for r in rows[1:]:
        try:
            d = date.fromisoformat(r[0][:10])
            out[d] = float(str(r[1]).replace("$", "").replace(",", ""))
        except (ValueError, IndexError):
            continue
    if not out:
        warn("Google Ads spend sheet is empty - has the Google Ads script run?")
        return None
    if max(out) < until - timedelta(days=2):
        warn(f"Google Ads spend sheet last date is {max(out)} - is the daily script still running?")
    out = {d: v for d, v in out.items() if since <= d <= until}
    print(f"  {len(out)} days, ${sum(out.values()):,.0f}")
    return out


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


def xero_get(url, h, params):
    """GET from Xero with retries on timeouts and rate limits. Returns the response, or None."""
    for attempt in range(4):
        try:
            r = requests.get(url, headers=h, params=params, timeout=90)
        except requests.exceptions.RequestException as e:
            print(f"  Xero request failed ({type(e).__name__}), retrying...")
            time.sleep(10 * (attempt + 1))
            continue
        if r.status_code == 429 or r.status_code >= 500:
            time.sleep(int(r.headers.get("Retry-After", 10 * (attempt + 1))))
            continue
        return r
    return None


def xero_headers(token):
    return {"Authorization": f"Bearer {token}", "xero-tenant-id": xero_tenant(token), "Accept": "application/json"}


def _cos_nonlabour(rows):
    """Sum of cost of sales lines that aren't wages, super or other labour."""
    total = 0.0
    for sec in rows or []:
        if "cost of sales" not in (sec.get("Title") or "").lower():
            continue
        for row in sec.get("Rows") or []:
            cells = row.get("Cells") or []
            if row.get("RowType") != "Row" or len(cells) < 2:
                continue
            label = (cells[0].get("Value") or "").lower()
            if any(w in label for w in LABOUR_WORDS):
                continue
            try:
                total += float(cells[1].get("Value") or 0)
            except ValueError:
                pass
    return total


def gross_margins(months, token, nonlabour=None, income_by_month=None):
    """months: [(first_day, last_day)] -> {(y, m): margin}. Falls back to the weekly report's margin.
    If `nonlabour` (a dict) is given, it's filled with {(y, m): non-labour cost of sales / income}."""
    if not token:
        gm = wr.load_inputs().get("gross_margin", wr.DEFAULT_GROSS_MARGIN)
        warn(f"Xero not connected - using the weekly report's gross margin ({gm:.0%}) for every month")
        return {(a.year, a.month): gm for a, _ in months}
    h = xero_headers(token)
    out = {}
    print("Fetching Xero P&L...")
    for a, b in months:
        r = xero_get("https://api.xero.com/api.xro/2.0/Reports/ProfitAndLoss", h,
                     {"fromDate": a.isoformat(), "toDate": b.isoformat()})
        if r is None or r.status_code != 200:
            sys.exit(f"Xero P&L error {getattr(r, 'status_code', 'timeout')}: {getattr(r, 'text', '')[:300]}")
        rows = r.json()["Reports"][0].get("Rows")
        lines = _pl_lines(rows, {})
        income = lines.get("total trading income") or lines.get("total income")
        gp = lines.get("gross profit")
        if income and gp is not None:
            out[(a.year, a.month)] = gp / income
            nl = _cos_nonlabour(rows) / income
            if nonlabour is not None:
                nonlabour[(a.year, a.month)] = nl
            if income_by_month is not None:
                income_by_month[(a.year, a.month)] = income
            print(f"  {a:%b %Y}: income ${income:,.0f}, GP ${gp:,.0f}, GM {gp / income:.1%}, "
                  f"non-labour costs {nl:.1%}")
        else:
            warn(f"Xero P&L {a:%b %Y}: no 'Gross Profit' / 'Total Trading Income' line found")
        time.sleep(1)                                   # Xero allows 60 calls a minute
    return out


def net_profits(token, ranges):
    """{(from, to): Xero P&L Net Profit} for each date range. Empty if Xero isn't connected."""
    if not token:
        warn("Xero not connected - Net profit left blank")
        return {}
    h = xero_headers(token)
    out = {}
    print(f"Fetching Xero net profit for {len(ranges)} weeks/months...")
    for a, b in ranges:
        r = xero_get("https://api.xero.com/api.xro/2.0/Reports/ProfitAndLoss", h,
                     {"fromDate": a.isoformat(), "toDate": b.isoformat()})
        if r is None or r.status_code != 200:
            warn(f"Xero net profit {a} to {b} failed ({getattr(r, 'status_code', 'timeout')}) - left blank")
            continue
        lines = _pl_lines(r.json()["Reports"][0].get("Rows"), {})
        if "net profit" in lines:
            out[(a, b)] = lines["net profit"]
        time.sleep(1.1)                                 # stay under 60 calls a minute
    return out


def xero_invoices(token, since):
    """Sales invoices since `since`: [(date, total, amount_due, subtotal ex GST)]. None if not connected."""
    if not token:
        warn("Xero not connected - Unrecovered debt % left blank")
        return None
    h = xero_headers(token)
    out, page = [], 1
    print("Fetching Xero invoices...")
    while True:
        r = xero_get("https://api.xero.com/api.xro/2.0/Invoices", h, {
            "where": f'Type=="ACCREC" AND Date>=DateTime({since.year},{since.month},{since.day})',
            "Statuses": "AUTHORISED,PAID", "summaryOnly": "true", "page": page})
        if r is None:
            warn("Xero invoices timed out - Revenue / Unrecovered debt % left blank")
            return None
        if r.status_code in (401, 403):
            warn(f"Xero refused invoice access ({r.status_code}) - re-authorise with invoices: {xero_auth_url()}")
            return None
        if r.status_code != 200:
            sys.exit(f"Xero invoices error {r.status_code}: {r.text[:300]}")
        batch = r.json().get("Invoices", [])
        for inv in batch:
            d = (inv.get("DateString") or "")[:10]
            if d:
                out.append((date.fromisoformat(d), float(inv.get("Total") or 0), float(inv.get("AmountDue") or 0),
                            float(inv.get("SubTotal") or 0)))
        if len(batch) < 100:
            break
        page += 1
        time.sleep(1)
    print(f"  {len(out)} invoices, ${sum(x[1] for x in out):,.0f} invoiced, ${sum(x[2] for x in out):,.0f} owing")
    return out


# ── ServiceM8 SMS / email replies (notifications in admin@) ───────────────────
def norm_name(n):
    return " ".join((n or "").lower().replace(".", " ").split())


def sm8_replies(since):
    """Customer replies to ServiceM8 messages, cached. Returns normalised name -> [dates]."""
    cache = {"last_fetch": None, "replies": {}}
    if os.path.exists(REPLY_CACHE):
        with open(REPLY_CACHE) as f:
            cache = json.load(f)
    frm = (datetime.fromisoformat(cache["last_fetch"]) - timedelta(days=2)) if cache.get("last_fetch") \
        else datetime.combine(since, datetime.min.time())
    mailbox = os.getenv("LEADS_MAILBOX", "admin@wekilltermites.com.au")
    print(f"Reading ServiceM8 reply notifications in {mailbox} since {frm:%Y-%m-%d}...")
    h = {"Authorization": f"Bearer {wr.graph_token()}"}
    url = f"{wr.GRAPH_BASE}/users/{mailbox}/messages"
    params = {"$filter": f"receivedDateTime ge {frm:%Y-%m-%dT%H:%M:%SZ} and "
                         f"from/emailAddress/address eq '{SM8_REPLY_SENDER}'",
              "$select": "id,receivedDateTime,from", "$top": "100"}
    n = 0
    while url:
        r = requests.get(url, headers=h, params=params, timeout=60)
        if r.status_code != 200:
            sys.exit(f"Outlook (Graph) error {r.status_code}: {r.text[:300]}")
        d = r.json()
        for m in d.get("value", []):
            name = norm_name(((m.get("from") or {}).get("emailAddress") or {}).get("name"))
            if not name or "we kill termites" in name:
                continue
            day = datetime.fromisoformat(m["receivedDateTime"].replace("Z", "+00:00")).astimezone(BNE).date()
            cache["replies"][m["id"]] = [day.isoformat(), name]
            n += 1
        url, params = d.get("@odata.nextLink"), None
    cache["last_fetch"] = datetime.now(timezone.utc).replace(tzinfo=None).isoformat(timespec="seconds")
    with open(REPLY_CACHE, "w") as f:
        json.dump(cache, f)
    print(f"  {n} replies read, {len(cache['replies'])} cached")
    by_name = defaultdict(list)
    for day, name in cache["replies"].values():
        by_name[name].append(date.fromisoformat(day))
    return by_name


def contact_names(sm8):
    """company_uuid -> set of normalised contact names (client contacts + job contacts)."""
    job_co = {j.get("uuid"): j.get("company_uuid") for j in sm8["job"]}
    out = defaultdict(set)
    for c, cu in [(c, c.get("company_uuid")) for c in sm8["companycontact"]] + \
                 [(c, job_co.get(c.get("job_uuid"))) for c in sm8["jobcontact"]]:
        if cu and wr.is_active(c):
            n = norm_name(f"{c.get('first') or ''} {c.get('last') or ''}")
            if n:
                out[cu].add(n)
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
    n = 0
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


def mark_reached(eps, by_phone, replies, names_by_co):
    for ep in eps:
        if by_phone is None:
            ep["reached"] = None
            continue
        lo = ep["start"] - timedelta(days=REACH_BEFORE_DAYS)
        hi = ep["start"] + timedelta(days=REACH_AFTER_DAYS)
        called = any(lo <= d <= hi for k in ep["keys"] if k.startswith("p:") for d in by_phone.get(k[2:], []))
        names = set().union(*(names_by_co.get(cu, set()) for cu in ep["companies"])) if ep["companies"] else set()
        replied = any(lo <= d <= hi for n in names for d in replies.get(n, []))
        ep["reached"] = called or replied


def add_year_value(eps, jobs_by_co):
    """ep['value30']: earned sales ex GST within 30 days of the lead.
    ep['year_value']: earned sales ex GST in the 12 months from the first earned job."""
    when = {j[2]: j[0] for jobs in jobs_by_co.values() for j in jobs}
    for ep in eps:
        lo = ep["start"] - timedelta(days=wr.BOOK_GRACE_BEFORE_DAYS)
        hi = ep["start"] + timedelta(days=wr.BOOK_WINDOW_DAYS)
        jobs = {uuid: v for cu in ep["companies"] for d, v, uuid, earned in jobs_by_co.get(cu, [])
                if earned and lo <= d <= hi}
        v30 = sum(jobs.values())
        ep["value30"] = v30 / GST if v30 > 0 else None
        fd = when.get(ep.get("first_job"))
        if not fd:
            ep["year_value"] = None
            continue
        end = wr.add_months(fd, 12)
        seen, total = set(), 0.0
        for cu in ep["companies"]:
            for d, v, uuid, earned in jobs_by_co.get(cu, []):
                if earned and fd <= d < end and uuid not in seen:
                    seen.add(uuid)
                    total += v
        ep["year_value"] = total / GST


# ── Techs ─────────────────────────────────────────────────────────────────────
class TechStats:
    """Per tech-day booked hours, availability, worked days and completed revenue."""

    def __init__(self, sm8, names, today):
        self.techs = wr.resolve_techs(names, sm8["staff"])                       # uuid -> name
        self.worked = defaultdict(set)                                          # uuid -> dates
        for a in sm8["jobactivity"]:
            if wr.is_active(a) and a.get("staff_uuid") in self.techs:
                s = wr.parse_dt(a.get("start_date"))
                if s and SPEND_FROM <= s.date() <= today:
                    self.worked[a["staff_uuid"]].add(s.date())
        self.rev = defaultdict(float)                                           # (uuid, date) -> ex GST
        for j in sm8["job"]:
            u = j.get("completion_actioned_by_uuid")
            if u in self.techs and wr.is_active(j) and (j.get("status") or "").lower() == "completed":
                cd = wr.parse_date(j.get("completion_date"))
                if cd and SPEND_FROM <= cd <= today:
                    self.rev[(u, cd)] += float(j.get("total_invoice_amount") or 0) / GST
                    self.worked[u].add(cd)
        # available = every working day of a Sat-Fri week the tech worked in
        self.avail = defaultdict(set)
        for u, days in self.worked.items():
            for ws in {wr.week_start(d) for d in days}:
                self.avail[u] |= set(wr.working_days(ws, end=ws + timedelta(days=6)))
        # booked hours per tech per working day (weekly_report's utilisation, one day at a time)
        self.hours = {}
        name_to_uuid = {n: u for u, n in self.techs.items()}
        for d in wr.working_days(SPEND_FROM, end=today):
            for name, booked, _ in wr.utilisation(sm8["jobactivity"], [d], self.techs)["rows"]:
                self.hours[(name_to_uuid[name], d)] = booked

    def period(self, frm, to):
        booked = avail_days = worked = hits = 0
        for u in self.techs:
            for d in self.avail[u]:
                if frm <= d <= to:
                    avail_days += 1
                    booked += self.hours.get((u, d), 0.0)
            for d in self.worked[u]:
                if frm <= d <= to:
                    worked += 1
                    hits += self.rev[(u, d)] > DAY_REVENUE_TARGET
        util = booked / (avail_days * wr.HOURS_PER_DAY) if avail_days else None
        return util, (hits / worked if worked else None)


# ── Unit economics rows ───────────────────────────────────────────────────────
def latest(dct, d):
    """Value for d's month, or the latest earlier month that has one."""
    keys = [k for k in dct if k <= (d.year, d.month)]
    return dct[max(keys)] if keys else None


def row(label, ch, eps, spend, frm, to, gm, ret, tech, invoices, net, windows=()):
    chans = CHANNELS if ch == "Total" else [ch]
    pool = [e for e in eps if e["channel"] in chans and frm <= e["start"] <= to]
    leads = len(pool)
    booked = sum(1 for e in pool if e["booked"])
    sp = None if any(spend[c] is None for c in chans) else \
        sum(v for c in chans for d, v in spend[c].items() if frm <= d <= to)
    if pool and pool[0]["reached"] is None:
        reached = rpct = rb = conv = None
    else:
        rp = [e for e in pool if e["reached"]]
        reached, rb = len(rp), sum(1 for e in rp if e["booked"])
        conv = rb / reached if reached else None
        rpct = reached / leads if leads else None
    vals = [e["value30"] for e in pool if e["booked"] and e.get("value30") is not None]
    asp = sum(vals) / len(vals) if vals else None
    cpl = sp / leads if sp is not None and leads else None
    thru = booked / leads if leads else None
    cac = cpl / thru if cpl is not None and thru else None
    gp = asp * gm if asp is not None and gm is not None else None
    gp_cac = gp / cac if gp is not None and cac else None
    yv = [e["year_value"] for e in pool if e["booked"] and e.get("year_value") is not None]
    spend12 = sum(yv) / len(yv) if yv else None
    ltgp = spend12 * gm / (1 - ret) if spend12 is not None and gm is not None and ret is not None and ret < 1 else None
    ratio = ltgp / cac if ltgp is not None and cac else None
    gp30_lead = (sum(vals) * gm - sp) / leads if sp is not None and gm is not None and leads else None
    ltgp_lead = (sum(yv) / (1 - ret) * gm - sp) / leads \
        if sp is not None and gm is not None and ret is not None and ret < 1 and leads else None
    util = pct1500 = debt = revenue = profit = bwin = None
    if ch == "Total":
        util, pct1500 = tech.period(frm, to)
        w = sorted(b for d, b in windows if frm <= d <= to)
        bwin = (w[len(w) // 2] if len(w) % 2 else (w[len(w) // 2 - 1] + w[len(w) // 2]) / 2) if w else None
        profit = net.get((frm, to))
        if invoices is not None:
            inv = [x for x in invoices if frm <= x[0] <= to]
            tot = sum(x[1] for x in inv)
            debt = sum(x[2] for x in inv) / tot if tot else None
            revenue = sum(x[3] for x in inv)
    return [label, ch, sp, leads, cpl, booked, thru, reached, rpct, rb, conv, cac, asp, spend12, gm, gp, gp_cac,
            ret, ltgp, ratio, gp30_lead, ltgp_lead, revenue, profit, util, pct1500, debt, bwin]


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


def blocks(eps, spend, gm_by_month, ret_by_month, tech, invoices, net, today, windows=()):
    months, weeks, days = periods(today)
    out = []
    for title, plist in (("MONTHLY", months), ("WEEKLY (Sat-Fri)", weeks), (f"DAILY (last {DAILY_DAYS} days)", days)):
        rows = []
        for label, a, b in plist:
            gm, ret = latest(gm_by_month, a), latest(ret_by_month, a)
            rows += [row(label, ch, eps, spend, a, b, gm, ret, tech, invoices, net, windows)
                     for ch in CHANNELS + ["Total"]]
        out.append((title, rows))
    return out


# ── GP to Total Cost (staff) ─────────────────────────────────────────────────
def payroll_costs(token):
    """Daily total cost per person from posted Xero pay runs (cached; posted runs don't change).
    Returns ({norm_name: {date: $}}, first pay date, last paid date) or (None, None, None)."""
    if not token:
        warn("Xero not connected - GP to Total Cost tab skipped")
        return None, None, None
    h = xero_headers(token)
    base = "https://api.xero.com/payroll.xro/1.0"
    cache = {}
    if os.path.exists(PAYROLL_CACHE):
        with open(PAYROLL_CACHE) as f:
            cache = json.load(f)
    print("Fetching Xero pay runs...")
    runs, page = [], 1
    while True:
        r = xero_get(f"{base}/PayRuns", h, {"page": page})
        if r is None or r.status_code in (401, 403):
            warn(f"Xero refused payroll access ({getattr(r, 'status_code', 'timeout')}) - GP to Total Cost tab "
                 f"skipped. Re-authorise: {xero_auth_url()}")
            return None, None, None
        if r.status_code != 200:
            sys.exit(f"Xero PayRuns error {r.status_code}: {r.text[:300]}")
        batch = r.json().get("PayRuns", [])
        runs += batch
        if len(batch) < 100:
            break
        page += 1

    def xdate(v):                                       # /Date(1696118400000+0000)/ or ISO
        v = v or ""
        if v.startswith("/Date("):
            return datetime.fromtimestamp(int(v[6:].split("+")[0].split(")")[0]) / 1000, timezone.utc).date()
        return date.fromisoformat(v[:10])

    new = 0
    for run in runs:
        rid = run.get("PayRunID")
        if run.get("PayRunStatus") != "POSTED" or rid in cache:
            continue
        r = xero_get(f"{base}/PayRuns/{rid}", h, None)
        if r is None or r.status_code != 200:
            warn(f"Xero pay run {rid} couldn't be read - skipped this run")
            continue
        slips = [[f"{s.get('FirstName', '')} {s.get('LastName', '')}", float(s.get("Wages") or 0),
                  float(s.get("Super") or 0)] for s in r.json()["PayRuns"][0].get("Payslips", [])]
        cache[rid] = [xdate(run["PayRunPeriodStartDate"]).isoformat(),
                      xdate(run["PayRunPeriodEndDate"]).isoformat(), slips]
        new += 1
        time.sleep(1.1)
    with open(PAYROLL_CACHE, "w") as f:
        json.dump(cache, f)
    print(f"  {len(cache)} pay runs ({new} new)")
    daily, first, last = defaultdict(lambda: defaultdict(float)), None, None
    for ps, pe, slips in cache.values():
        ps, pe = date.fromisoformat(ps), date.fromisoformat(pe)
        first = min(first or ps, ps)
        last = max(last or pe, pe)
        days = (pe - ps).days + 1
        for name, wages, sup in slips:
            cost = wages * (1 + WORKERS_COMP + PAYROLL_TAX) + sup
            d = ps
            while d <= pe:                              # spread each pay run evenly over its days
                daily[norm_name(name)][d] += cost / days
                d += timedelta(days=1)
    return daily, first, last


def booking_log(gc, today):
    """Sales Dashboard booking log -> [(booked date, rep name normalised, revenue ex GST, job date or None)],
    cancellations dropped."""
    try:
        rows = gc.open_by_key(DEMAND_SHEET).worksheet(BOOKING_LOG_TAB).get_values("A4:G")
    except Exception as e:                                                       # noqa: BLE001
        warn(f"Can't read the Sales Dashboard booking log ({e}) - phone team GP left blank")
        return []
    out = []
    for r in rows:
        if len(r) < 7 or r[6].strip().lower() != "booked":
            continue
        try:
            d = datetime.strptime(f"{r[0].strip()} {today.year}", "%a %d %b %Y").date()
        except ValueError:
            try:                                        # weekday doesn't match this year: try last year
                d = datetime.strptime(f"{r[0].strip()[4:]} {today.year - 1}", "%d %b %Y").date()
            except ValueError:
                continue
        if d > today:
            d = d.replace(year=d.year - 1)
        try:
            rev = float(r[5].replace("$", "").replace(",", "") or 0) / GST
        except ValueError:
            continue
        job = None
        try:                                            # "Thu 17 Dec, 9:00 am" -> date on/after the booking
            jd = datetime.strptime(f"{r[4].split(',')[0].strip()[4:]} {d.year}", "%d %b %Y").date()
            job = jd if jd >= d else jd.replace(year=d.year + 1)
        except (ValueError, IndexError):
            pass
        out.append((d, norm_name(r[2]), rev, job))
    print(f"  {len(out)} bookings in the Sales Dashboard log")
    return out


def month_val(dct, d):
    """Value for d's month, else the latest earlier month, else the earliest month there is."""
    v = latest(dct, d)
    return v if v is not None else (dct[min(dct)] if dct else None)


def trailing_nonlabour(nl_by_month, income_by_month, months=12):
    """Non-labour cost % over the 12 months to each month (chemicals are bought in bulk, so a single month
    swings wildly; the 12-month figure reflects what jobs actually use)."""
    out = {}
    keys = sorted(nl_by_month)
    for i, k in enumerate(keys):
        win = keys[max(0, i - months + 1): i + 1]
        inc = sum(income_by_month.get(w, 0) for w in win)
        cost = sum(nl_by_month[w] * income_by_month.get(w, 0) for w in win)
        if inc:
            out[k] = cost / inc
    return out


def gp_blocks(sm8, daily_cost, first_pay, paid_to, bookings, gm_by_month, nl_by_month, today):
    """Rows for the GP to Total Cost tab: lifetime, monthly, weekly. Every period stops at the last day
    covered by a posted pay run, so cost and gross profit always cover the same days."""
    staff_uuid = {}
    for st in sm8["staff"]:                             # active and past staff
        staff_uuid.setdefault(norm_name(wr.staff_name(st)), st.get("uuid"))
    people = []
    for group, shown, xero_names, sm8_names in STAFF:
        uuids = {staff_uuid[norm_name(n)] for n in sm8_names if norm_name(n) in staff_uuid}
        keys = {norm_name(n) for n in xero_names}
        if group.startswith("Tech") and not uuids:
            warn(f"GP to Total Cost: {shown} not found in ServiceM8 staff")
        if not any(k in daily_cost for k in keys):
            warn(f"GP to Total Cost: {shown} not found on any Xero payslip")
        people.append({"group": group, "name": shown, "uuids": uuids, "cost_keys": keys,
                       "log_keys": {norm_name(n) for n in sm8_names}})

    tech_rev = defaultdict(lambda: defaultdict(float))  # uuid -> date -> revenue ex GST
    for j in sm8["job"]:
        u = j.get("completion_actioned_by_uuid")
        if u and wr.is_active(j) and (j.get("status") or "").lower() == "completed":
            cd = wr.parse_date(j.get("completion_date"))
            if cd:
                tech_rev[u][cd] += float(j.get("total_invoice_amount") or 0) / GST
    rep_rev = defaultdict(lambda: defaultdict(float))   # log name -> date -> revenue ex GST
    for d, rep, rev, *_ in bookings:
        rep_rev[rep][d] += rev

    last_paid = {}
    for p in people:
        days = [d for k in p["cost_keys"] for d in daily_cost.get(k, {})]
        last_paid[p["name"]] = min(max(days), paid_to) if days else paid_to

    def person(p, frm, to):
        """(revenue, GP, cost, paid to) for one person over [frm, to], stopping at their own last paid day."""
        to = min(to, last_paid[p["name"]])
        if frm > to:
            return None
        is_tech = p["group"].startswith("Tech")
        if not is_tech:
            frm = max(frm, REP_FROM)
            if frm > to:
                return None
        cost = sum(v for k in p["cost_keys"] for d, v in daily_cost.get(k, {}).items() if frm <= d <= to)
        rev = gp = 0.0
        if is_tech:
            for u in p["uuids"]:
                for d, v in tech_rev[u].items():
                    if frm <= d <= to:
                        rev += v
                        nl = month_val(nl_by_month, d)
                        gp += v * (1 - (nl or 0))
        else:
            for k in p["log_keys"]:
                for d, v in rep_rev[k].items():
                    if frm <= d <= to:
                        rev += v
                        gp += v * (month_val(gm_by_month, d) or 0)
        if not cost and not rev:
            return None
        return rev, gp, cost, to

    def rows_for(label, frm, to):
        out = []
        for top, groups in (("Technicians (all)", TECH_GROUPS), ("Phone team (all)", PHONE_GROUPS)):
            block, tot = [], [0.0, 0.0, 0.0]
            for g in groups:
                members = [(p, person(p, frm, to)) for p in people if p["group"] == g]
                members = [(p, v) for p, v in members if v]
                if not members:
                    continue
                gs = [sum(v[i] for _, v in members) for i in range(3)]
                tot = [a + b for a, b in zip(tot, gs)]
                block.append([label, g, "", "", gs[0], gs[1], gs[2], gs[1] / gs[2] if gs[2] else None])
                block += [[label, "", p["name"], f"{v[3]:%d %b}", v[0], v[1], v[2], v[1] / v[2] if v[2] else None]
                          for p, v in members]
            if block:
                out.append([label, top, "", "", tot[0], tot[1], tot[2], tot[1] / tot[2] if tot[2] else None])
                out += block
        return out

    months, weeks, _ = periods(today)
    months = [(lab, a, b) for lab, a, b in months if a <= paid_to]
    weeks = [(lab, a, b) for lab, a, b in weeks if a <= paid_to]
    life_from = first_pay or START
    life = rows_for(f"Lifetime (since {life_from:%b %Y})", life_from, paid_to)
    return [("LIFETIME (each person from their first pay run; phone team from 25 Nov 2026)", life),
            ("MONTHLY", [r for lab, a, b in months for r in rows_for(lab, a, b)]),
            ("WEEKLY (Sat-Fri)", [r for lab, a, b in weeks for r in rows_for(lab, a, b)])]


GP_NOTES = [
    "GP to Total Cost = gross profit an employee generated / what they cost. 4.0 means $4 of gross profit for "
    "every $1 they cost. Rewritten every morning: don't type in this tab.",
    "Total cost = wages (incl. commission) + super from Xero payslips + workers' comp at 2.563% of wages "
    "(WorkCover Qld industry rate for pest control, 2026-27). Payroll tax $0 (under the QLD threshold). Each pay "
    "run is spread evenly over its days.",
    "Technicians: gross profit = revenue (ex GST) of jobs they marked complete, minus non-labour costs (Xero cost "
    "of sales excluding wages and super, as a % of revenue over the 12 months to that month, because chemicals "
    "are bought in bulk). Their own wage is only in Total cost. Guide: 3.5-4.5.",
    "Phone team: gross profit = revenue (ex GST) of jobs they booked (Sales Dashboard booking log, cancellations "
    "removed) x Xero gross margin % that month, which already takes out materials and tech wages. Counted from "
    "25 Nov 2026. Guide: 5-10.",
    "Techs and phone team use different gross profit, so compare techs with techs and reps with reps. A job counts "
    "for both the tech who did it and the rep who booked it. Owners and customer service are not included.",
    "Each person's figures stop at the last day they've been paid in Xero payroll ('Paid to'), so cost and gross "
    "profit cover the same days. "
    "Commission paid in one pay run lands in that week, so monthly figures are steadier than weekly.",
]


# ── Tech hiring signal ───────────────────────────────────────────────────────
def qld_holidays(years):
    try:
        import holidays
        return set(holidays.Australia(subdiv="QLD", years=list(years)).keys())
    except ImportError:
        warn("Python package 'holidays' not installed - public holidays not removed from working days "
             "(run: ~/venv/bin/pip install holidays)")
        return set()


def business_days(a, b, hols):
    """Working days after a, up to and including b (0 if same day or b before a)."""
    n, d = 0, a
    while d < b:
        d += timedelta(days=1)
        if d.weekday() < 5 and d not in hols:
            n += 1
    return n


def booking_windows(bookings, hols):
    """[(booked date, business days until the job)] for each booking with a job date."""
    return [(d, business_days(d, job, hols)) for d, _, _, job in bookings if job]


# ── Output ────────────────────────────────────────────────────────────────────
def fmt_cell(v, f):
    if v is None or v == "":
        return ""
    if not f or not isinstance(v, (int, float)):
        return v
    money = f"-${-v:,.0f}" if v < 0 else f"${v:,.0f}"
    return {"$": money, "%": f"{v:.0%}", "2": f"{v:.2f}", "1": f"{v:.1f}"}.get(f, f"{v:,.0f}")


def write_tab(sh, blks, note, tab=TAB, header=HEADER, fmt=FMT, extra_headers=()):
    """note: a line of text, or a list of rows (a row is a string or a list of cells).
    Header cells listed in NOTES get a hover note explaining the calculation."""
    import gspread
    try:
        ws = sh.worksheet(tab)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=tab, rows=100, cols=len(header))
    values = [list(n) if isinstance(n, (list, tuple)) else [n] for n in ([note] if isinstance(note, str) else note)]
    for heading, rows in blks:
        values += [[], [heading], header] + [[fmt_cell(v, f) for v, f in zip(r, fmt)] for r in rows]
    width = max(len(header), max(len(v) for v in values))
    ws.clear()
    ws.resize(rows=len(values) + 5, cols=width)
    ws.update(values=values, range_name="A1", value_input_option="USER_ENTERED")
    headers = [list(header)] + [list(h) for h in extra_headers]
    reqs = [{"updateCells": {"range": {"sheetId": ws.id}, "fields": "note"}}]       # clear old notes
    for ri, row in enumerate(values):
        if row in headers:
            for ci, cell in enumerate(row):
                if cell in NOTES:
                    reqs.append({"updateCells": {
                        "range": {"sheetId": ws.id, "startRowIndex": ri, "endRowIndex": ri + 1,
                                  "startColumnIndex": ci, "endColumnIndex": ci + 1},
                        "rows": [{"values": [{"note": NOTES[cell]}]}], "fields": "note"}})
    sh.batch_update({"requests": reqs})
    print(f"Wrote tab '{tab}' ({len(values)} rows)")


def read_planned(sh):
    """Planned spend typed into the capacity block: {month label: {channel: $}}."""
    try:
        rows = sh.worksheet(TAB).get_values("A1:K15")
    except Exception:                                                            # noqa: BLE001
        return {}
    out, on = {}, False
    for r in rows:
        r = r + [""] * (11 - len(r))
        if r[0] == "Period" and r[8] == "Planned Facebook spend":
            on = True
            continue
        if on:
            if not r[0]:
                break
            vals = {}
            for ch, i in (("Facebook", 8), ("Google", 9)):
                try:
                    vals[ch] = float(r[i].replace("$", "").replace(",", "")) if r[i].strip() else None
                except ValueError:
                    vals[ch] = None
            out[r[0]] = {k: v for k, v in vals.items() if v is not None}
    return out


def read_max_cpl(sh):
    """Max CPL typed into the recommended spend block: {channel: $ or None}."""
    out = dict(DEFAULT_MAX_CPL)
    if sh is None:
        return out
    try:
        rows = sh.worksheet(TAB).get_values("A1:G25")
    except Exception:                                                            # noqa: BLE001
        return out
    on = False
    for r in rows:
        r = r + [""] * (2 - len(r))
        if r[0] == REC_HEADER[0] and r[1] == REC_HEADER[1]:
            on = True
            continue
        if on:
            if r[0] not in CHANNELS:
                break
            try:
                out[r[0]] = float(r[1].replace("$", "").replace(",", "")) if r[1].strip() else None
            except ValueError:
                pass
    return out


def recommended_spend(model, max_cpl, today):
    """Rows for the recommended spend block (information only, not used in the hiring forecast)."""
    import capacity_forecast as cf
    rows = []
    for ch in CHANNELS:
        cap = max_cpl.get(ch)
        curve = model.spend_curve(ch, cf.mstart(today))
        top = max((sp for _, sp, _ in model.monthly_points(ch, cf.mstart(today))), default=0)
        if cap is None:
            rows.append([ch, "", "", "", "", "", "Type a Max CPL to get a recommendation."])
            continue
        if not curve:
            rows.append([ch, fmt_cell(cap, "$"), "", "", "", "", "Not enough months to fit a curve."])
            continue
        a, b = curve
        spend = top if b >= 1 else (cap * a) ** (1 / (1 - b))
        note = ""
        if spend > top:
            spend, note = top, "Capped at the highest month run (curve untested above it)."
        leads = a * spend ** b if spend > 0 else 0
        avg = spend / leads if leads else None
        rows.append([ch] + [fmt_cell(v, f) for v, f in
                            ((cap, "$"), (spend, "$"), (leads, "n"), (avg, "$"), (avg / b if avg else None, "$"))]
                    + [note])
    return rows


def capacity_block(model, sm8, daily_cost, avail, planned, today):
    """Returns (signal line, rows) for the top of the Unit Economics tab."""
    import capacity_forecast as cf
    hols = cf.holidays_from(avail, range(today.year - 1, today.year + 2))
    techs = cf.current_techs(sm8, daily_cost, today)
    fte = sum(techs.values())
    leave = cf.leave_hours(avail, sm8, set(techs))
    drive = model.drive_factor(today, set(techs))
    rows, high = [], []

    # next 2 weeks: hours already booked
    days, d = [], today
    while len(days) < 10:
        d += timedelta(days=1)
        if d.weekday() < 5 and d not in hols:
            days.append(d)
    acts = [a for a in sm8["jobactivity"] if not cf.is_leave_job(model.jobs.get(a.get("job_uuid"), {}))
            and a.get("staff_uuid") in techs]
    booked = wr.utilisation(acts, days, {u: u for u in techs})["booked"]
    cap = cf.capacity(techs, days, hols, leave)
    rows.append(_cap_row(f"Next 2 weeks (booked, to {days[-1]:%d %b})", cap, booked, fte, days[0], today, high,
                         None, None, ""))

    # next 3 calendar months: forecast
    M = wr.add_months(cf.mstart(today), 1)
    for _ in range(3):
        label = f"{M:%b %Y}"
        pl = planned.get(label, {})
        f = model.forecast(M, today, planned=pl)
        hours = f["total"] * drive if f.get("B") is not None else None
        cap = cf.capacity(techs, cf.working_days(M, cf.mend(M), hols), hols, leave)
        used = (f"${f.get('spend_Facebook', 0):,.0f} / ${f.get('spend_Google', 0):,.0f}"
                if f.get("B") is not None else (f["note"] or ""))
        rows.append(_cap_row(label, cap, hours, fte, M, today, high, pl.get("Facebook"), pl.get("Google"), used))
        M = wr.add_months(M, 1)

    if len(high) >= 2:
        n = math.ceil(max(g for _, g, _ in high))
        when = min(h for _, _, h in high)
        signal = (f"TECH HIRING: HIRE about {n} tech{'s' if n > 1 else ''}. Fill is {FULL_FILL:.0%}+ in "
                  f"{len(high)} periods; start hiring {'now' if when <= today else 'by ' + f'{when:%d %b %Y}'}.")
    elif high:
        signal = f"TECH HIRING: WATCH. Fill is {FULL_FILL:.0%}+ in {high[0][0]} only."
    else:
        signal = f"TECH HIRING: HOLD. Fill is under {FULL_FILL:.0%} for the next 2 weeks and next 3 months."
    print(f"  {signal}")
    return signal, rows


def _cap_row(label, cap, hours, fte, start, today, high, pl_fb, pl_g, used):
    fill = hours / cap if hours is not None and cap else None
    per_tech = cap / fte if fte else 0
    needed = hours / per_tech if hours is not None and per_tech else None
    gap = needed - fte if needed is not None else None
    hire_by = ""
    if fill is not None and fill >= FULL_FILL:
        when = start - timedelta(days=HIRE_LEAD_DAYS)
        high.append((label, max(gap or 0, 0.5), when))
        hire_by = "now" if when <= today else f"{when:%d %b %Y}"
    return [fmt_cell(v, f) for v, f in zip(
        [label, cap, hours, fill, needed, fte, gap, hire_by, pl_fb, pl_g, used], CAP_FMT)]


def write_curves(sh, model, today):
    """Spend Curves tab: monthly spend vs leads per channel with the fitted curve, plus a chart each."""
    import gspread
    import capacity_forecast as cf
    try:
        ws = sh.worksheet(CURVES_TAB)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=CURVES_TAB, rows=200, cols=12)
    before = cf.mstart(today)
    values = [[f"Updated {datetime.now(BNE):%d %b %Y %H:%M}. Leads per month = a x spend^b, fitted on full "
               f"months (spend ${cf.CURVE_MIN_SPEND:,}+). b = 1 means no saturation; lower b = each extra "
               f"dollar brings fewer leads (diminishing returns / ad saturation)."], []]
    blocks_ = {}
    cols = {"Facebook": 0, "Google": 4}
    summary = []
    for ch in ue_channels():
        curve = model.spend_curve(ch, before)
        pts = [(sp, n) for _, sp, n in model.monthly_points(ch, before) if sp >= cf.CURVE_MIN_SPEND and n > 0]
        rows = [[f"{ch} spend / month", "Actual leads", "Fitted curve"]]
        rows += [[round(sp), n, ""] for sp, n in pts]
        if curve:
            a, b = curve
            top = max([sp for sp, _ in pts] + [10000]) * 1.3
            step = top / 30
            rows += [[round(step * i), "", round(a * (step * i) ** b, 1)] for i in range(1, 31)]
            pretty = ", ".join(f"${x / 1000:.0f}k = {a * x ** b:.0f}" for x in (5000, 10000, 20000, 30000))
            summary.append(f"{ch}: b = {b:.2f}. Leads per month at {pretty}.")
        else:
            summary.append(f"{ch}: not enough months yet to fit a curve.")
        blocks_[ch] = rows
    values.append([" | ".join(summary)])
    values.append([])
    start_row = len(values)
    height = max(len(r) for r in blocks_.values())
    for i in range(height):
        row = [""] * 7
        for ch, c in cols.items():
            if i < len(blocks_.get(ch, [])):
                row[c:c + 3] = blocks_[ch][i]
        values.append(row)
    ws.clear()
    ws.resize(rows=len(values) + 40, cols=20)
    ws.update(values=values, range_name="A1", value_input_option="RAW")
    meta = sh.fetch_sheet_metadata()
    reqs = []
    for sheet in meta.get("sheets", []):
        if sheet["properties"]["sheetId"] == ws.id:
            reqs += [{"deleteEmbeddedObject": {"objectId": ch["chartId"]}} for ch in sheet.get("charts", [])]
    for k, (ch, c) in enumerate(cols.items()):
        n = len(blocks_.get(ch, []))
        if n < 3:
            continue
        rng = lambda col: {"sheetId": ws.id, "startRowIndex": start_row, "endRowIndex": start_row + n,
                           "startColumnIndex": col, "endColumnIndex": col + 1}
        reqs.append({"addChart": {"chart": {
            "spec": {"title": f"{ch}: monthly spend vs leads",
                     "basicChart": {"chartType": "SCATTER", "legendPosition": "BOTTOM_LEGEND", "headerCount": 1,
                                    "axis": [{"position": "BOTTOM_AXIS", "title": "Spend per month ($)"},
                                             {"position": "LEFT_AXIS", "title": "Leads per month"}],
                                    "domains": [{"domain": {"sourceRange": {"sources": [rng(c)]}}}],
                                    "series": [{"series": {"sourceRange": {"sources": [rng(c + 1)]}},
                                                "targetAxis": "LEFT_AXIS"},
                                               {"series": {"sourceRange": {"sources": [rng(c + 2)]}},
                                                "targetAxis": "LEFT_AXIS"}]}},
            "position": {"overlayPosition": {"anchorCell": {"sheetId": ws.id, "rowIndex": 3 + 22 * k,
                                                            "columnIndex": 8}}}}}})
    if reqs:
        sh.batch_update({"requests": reqs})
    print(f"Wrote tab '{CURVES_TAB}'")


def ue_channels():
    return CHANNELS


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
    gc = gclient()
    sm8 = wr.fetch_sm8()
    leads = wr.fetch_leads(today)
    first_lead = min((L["received"] for L in leads), default=None)
    if first_lead and date.fromisoformat(first_lead) > SPEND_FROM:
        warn(f"Lead emails only go back to {first_lead} - leads before then are missing (set UE_START later)")
    jobs_by_co = wr.booked_jobs_by_company(sm8["job"], sm8["jobactivity"])
    eps = wr.attach_bookings(wr.build_episodes(leads), wr.contact_index(sm8), jobs_by_co)
    add_year_value(eps, jobs_by_co)
    since = SPEND_FROM - timedelta(days=REACH_BEFORE_DAYS)
    mark_reached(eps, rc_calls(since), sm8_replies(since), contact_names(sm8))

    spend_from = min(SPEND_FROM, date(2026, 1, 1))                         # spend curve needs history
    spend = {"Facebook": meta_spend(spend_from, today), "Google": google_spend(gc, spend_from, today)}

    xtoken = xero_access_token()
    daily_cost, first_pay, paid_to = payroll_costs(xtoken)
    complete, m = [], min(START, (first_pay or START).replace(day=1))   # back to the first pay run
    while wr.add_months(m, 1) <= today.replace(day=1):
        complete.append((m, wr.add_months(m, 1) - timedelta(days=1)))
        m = wr.add_months(m, 1)
    nl_by_month, income_by_month = {}, {}
    gm_by_month = gross_margins(complete, xtoken, nl_by_month, income_by_month)
    invoices = xero_invoices(xtoken, SPEND_FROM)
    months_p, weeks_p, _ = periods(today)
    net = net_profits(xtoken, [(a, b) for _, a, b in months_p + weeks_p])

    series, _ = wr.retention_series(sm8["job"], sm8["jobactivity"], sm8.get("jobmaterial", []), today)
    if "lifetime_all" not in series:
        sys.exit("weekly_report.py is missing the 'lifetime_all' retention series.")
    ret_by_month = {}
    for lab, pct in series["lifetime_all"]:
        dt = datetime.strptime(lab, "%b %Y")
        ret_by_month[(dt.year, dt.month)] = pct / 100

    print("Working out tech metrics...")
    tech = TechStats(sm8, wr.load_inputs().get("techs") or wr.DEFAULT_TECHS, today)
    bookings = booking_log(gc, today)
    windows = booking_windows(bookings, qld_holidays(range(today.year - 1, today.year + 2)))
    blks = blocks(eps, spend, gm_by_month, ret_by_month, tech, invoices, net, today, windows)
    print("Working out tech capacity forecast...")
    import capacity_forecast as cf
    model = cf.Model(sm8, eps, jobs_by_co, {k: v or {} for k, v in spend.items()})
    avail = cf.availability(wr.sm8_session())
    sh = None if args.test else gc.open_by_key(SHEET_ID)
    planned = read_planned(sh) if sh else {}
    rec_rows = recommended_spend(model, read_max_cpl(sh), today)
    signal, cap_rows = capacity_block(model, sm8, daily_cost, avail, planned, today)
    gp_blks = None
    if daily_cost is not None:
        print("Working out GP to Total Cost...")
        gp_blks = gp_blocks(sm8, daily_cost, first_pay, min(paid_to, today), bookings, gm_by_month,
                            trailing_nonlabour(nl_by_month, income_by_month), today)

    note = f"Updated {datetime.now(BNE):%d %b %Y %H:%M}. Rewritten every run: don't type in this tab."
    if WARNINGS:
        note += "  WARNINGS: " + " | ".join(w.split("\n")[0] for w in WARNINGS)

    if args.test:
        print("\n" + signal)
        print("  " + " | ".join(CAP_HEADER))
        for r in cap_rows:
            print("  " + " | ".join(str(x) for x in r))
        print("\n  " + " | ".join(REC_HEADER))
        for r in rec_rows:
            print("  " + " | ".join(str(x) for x in r))
        for heading, rows in blks[:2]:
            print(f"\n{heading}\n  " + " | ".join(HEADER))
            for r in rows[:9]:
                print("  " + " | ".join(str(fmt_cell(v, f)) for v, f in zip(r, FMT)))
        for heading, rows in (gp_blks or [])[:2]:
            print(f"\n{GP_TAB}: {heading}\n  " + " | ".join(GP_HEADER))
            for r in rows[:16]:
                print("  " + " | ".join(str(fmt_cell(v, f)) for v, f in zip(r, GP_FMT)))
        return
    write_tab(sh, blks, [note, signal, CAP_HEADER] + cap_rows + [[], REC_HEADER] + rec_rows,
              extra_headers=[CAP_HEADER, REC_HEADER])
    write_curves(sh, model, today)
    if gp_blks is not None:
        stamp = f"Updated {datetime.now(BNE):%d %b %Y %H:%M}."
        gp_warn = [w.split("\n")[0] for w in WARNINGS if "GP to Total Cost" in w or "payroll" in w.lower()]
        if gp_warn:
            stamp += "  WARNINGS: " + " | ".join(gp_warn)
        write_tab(sh, gp_blks, [stamp] + GP_NOTES, GP_TAB, GP_HEADER, GP_FMT)


if __name__ == "__main__":
    main()
