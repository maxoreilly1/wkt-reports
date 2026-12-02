"""
WKT Unit Economics sheet
========================
Rewrites one tab ("Unit Economics") in the WKT Unit Economics Google Sheet on every run.
Everything is recomputed from scratch, so lifetime retention (and LTGP) for older months keeps
rising as late returns land. Sections, newest first: monthly, weekly (Sat-Fri), daily (last 60
days). Each period has a Facebook, Google and Total row; tech metrics are on the Total row.

Run (from ~/wkt-reports):
    ~/venv/bin/python unit_economics.py                   # pull everything, rewrite the sheet
    ~/venv/bin/python unit_economics.py --test            # print, change nothing
    ~/venv/bin/python unit_economics.py --xero-code CODE  # one-off: swap a Xero auth code for tokens

Lead, booking, retention and utilisation rules come from weekly_report.py (one source of truth).

Definitions
  Spend        Facebook: Meta Ads API. Google: the "WKT Google Ads Spend" sheet, written daily by a
               Google Ads script. Both by day, ex GST.
  Leads        lead emails in admin@ (weekly_report rules), repeat enquiries within 30 days merged.
  CPL          spend / leads.
  Booked       job on the calendar (or Completed) within 30 days of the lead.
  Throughput   booked / leads.
  Reached      lead had a connected RingCentral call (either direction, >= 45s) with their number,
               from 1 day before to 30 days after the lead.
  Conversion   booked reached leads / reached leads.
  CAC          CPL / throughput.
  ASP          first earned sale per booked lead, ex GST.
  GM           Xero P&L gross profit / income for that month (tech wages are in cost of sales from
               May 2026). Months without a figure (e.g. the current month) use the latest one.
  GP           ASP x GM.
  Retention    lifetime retention of the cohort due that month, recomputed every run. The current
               month uses last month.
  LTGP         GP / (1 - lifetime retention).
  Tech util    booked hours / (8h x working days), booked hours per weekly_report rules (job time
               plus gaps <= 1h). A tech counts as available for every working day of any Sat-Fri
               week they worked. Can exceed 100%.
  Tech $1,500  % of tech-days worked where the jobs that tech completed that day total > $1,500
               ex GST. Each tech-day is one event. Worked = anything on the calendar or a completion.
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
RC_SERVER          = os.getenv("RC_SERVER_URL", "https://platform.ringcentral.com")
RC_CACHE           = os.path.join(HERE, "rc_calls_cache.json")
XERO_TOKENS        = os.path.join(HERE, "xero_tokens.json")
XERO_REDIRECT      = os.getenv("XERO_REDIRECT_URI", "https://localhost")
XERO_SCOPES        = os.getenv("XERO_SCOPES", "offline_access accounting.reports.profitandloss.read")
BNE                = timezone(timedelta(hours=10))

TAB = "Unit Economics"
HEADER = ["Period", "Channel", "Spend", "Leads", "CPL", "Booked", "Throughput", "Reached",
          "Booked (reached)", "Conversion", "CAC", "ASP ex GST", "GM", "GP", "Lifetime retention", "LTGP",
          "LTGP:CAC", "Tech utilisation", f"% tech-days > ${DAY_REVENUE_TARGET:,}"]
FMT = [None, None, "$", "n", "$", "n", "2", "n", "n", "2", "$", "$", "%", "$", "%", "$", "1", "%", "%"]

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


def gross_margins(months):
    """months: [(first_day, last_day)] -> {(y, m): margin}. Falls back to the weekly report's margin."""
    token = xero_access_token()
    if not token:
        gm = wr.load_inputs().get("gross_margin", wr.DEFAULT_GROSS_MARGIN)
        warn(f"Xero not connected - using the weekly report's gross margin ({gm:.0%}) for every month")
        return {(a.year, a.month): gm for a, _ in months}
    h = {"Authorization": f"Bearer {token}", "xero-tenant-id": xero_tenant(token), "Accept": "application/json"}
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
            out[(a.year, a.month)] = gp / income
            print(f"  {a:%b %Y}: income ${income:,.0f}, GP ${gp:,.0f}, GM {gp / income:.1%}")
        else:
            warn(f"Xero P&L {a:%b %Y}: no 'Gross Profit' / 'Total Trading Income' line found")
        time.sleep(1)                                   # Xero allows 60 calls a minute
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


def mark_reached(eps, by_phone):
    for ep in eps:
        if by_phone is None:
            ep["reached"] = None
            continue
        lo = ep["start"] - timedelta(days=REACH_BEFORE_DAYS)
        hi = ep["start"] + timedelta(days=REACH_AFTER_DAYS)
        ep["reached"] = any(lo <= d <= hi for k in ep["keys"] if k.startswith("p:")
                            for d in by_phone.get(k[2:], []))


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


def row(label, ch, eps, spend, frm, to, gm, ret, tech):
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
    util, pct1500 = tech.period(frm, to) if ch == "Total" else (None, None)
    return [label, ch, sp, leads, cpl, booked, thru, reached, rb, conv, cac, asp, gm, gp, ret, ltgp, ratio,
            util, pct1500]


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


def blocks(eps, spend, gm_by_month, ret_by_month, tech, today):
    months, weeks, days = periods(today)
    out = []
    for title, plist in (("MONTHLY", months), ("WEEKLY (Sat-Fri)", weeks), (f"DAILY (last {DAILY_DAYS} days)", days)):
        rows = []
        for label, a, b in plist:
            gm, ret = latest(gm_by_month, a), latest(ret_by_month, a)
            rows += [row(label, ch, eps, spend, a, b, gm, ret, tech) for ch in CHANNELS + ["Total"]]
        out.append((title, rows))
    return out


# ── Output ────────────────────────────────────────────────────────────────────
def fmt_cell(v, f):
    if v is None or v == "":
        return ""
    if not f or not isinstance(v, (int, float)):
        return v
    return {"$": f"${v:,.0f}", "%": f"{v:.0%}", "2": f"{v:.2f}", "1": f"{v:.1f}"}.get(f, f"{v:,.0f}")


def write_tab(sh, blks, note):
    import gspread
    try:
        ws = sh.worksheet(TAB)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=TAB, rows=100, cols=len(HEADER))
    values = [[note]]
    for heading, rows in blks:
        values += [[], [heading], HEADER] + [[fmt_cell(v, f) for v, f in zip(r, FMT)] for r in rows]
    ws.clear()
    ws.resize(rows=len(values) + 5, cols=len(HEADER))
    ws.update(values=values, range_name="A1", value_input_option="USER_ENTERED")
    print(f"Wrote tab '{TAB}' ({len(values)} rows)")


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
    eps = wr.attach_bookings(wr.build_episodes(leads), wr.contact_index(sm8),
                             wr.booked_jobs_by_company(sm8["job"], sm8["jobactivity"]))
    mark_reached(eps, rc_calls(SPEND_FROM - timedelta(days=REACH_BEFORE_DAYS)))

    spend = {"Facebook": meta_spend(SPEND_FROM, today), "Google": google_spend(gc, SPEND_FROM, today)}

    complete, m = [], START
    while wr.add_months(m, 1) <= today.replace(day=1):
        complete.append((m, wr.add_months(m, 1) - timedelta(days=1)))
        m = wr.add_months(m, 1)
    gm_by_month = gross_margins(complete)

    series, _ = wr.retention_series(sm8["job"], sm8["jobactivity"], sm8.get("jobmaterial", []), today)
    if "lifetime_all" not in series:
        sys.exit("weekly_report.py is missing the 'lifetime_all' retention series.")
    ret_by_month = {}
    for lab, pct in series["lifetime_all"]:
        dt = datetime.strptime(lab, "%b %Y")
        ret_by_month[(dt.year, dt.month)] = pct / 100

    print("Working out tech metrics...")
    tech = TechStats(sm8, wr.load_inputs().get("techs") or wr.DEFAULT_TECHS, today)
    blks = blocks(eps, spend, gm_by_month, ret_by_month, tech, today)

    note = f"Updated {datetime.now(BNE):%d %b %Y %H:%M}. Rewritten every run: don't type in this tab."
    if WARNINGS:
        note += "  WARNINGS: " + " | ".join(w.split("\n")[0] for w in WARNINGS)

    if args.test:
        for heading, rows in blks[:2]:
            print(f"\n{heading}\n  " + " | ".join(HEADER))
            for r in rows[:9]:
                print("  " + " | ".join(str(fmt_cell(v, f)) for v, f in zip(r, FMT)))
        return
    write_tab(gc.open_by_key(SHEET_ID), blks, note)


if __name__ == "__main__":
    main()
