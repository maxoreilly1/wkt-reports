"""
Spend curve history check (read-only: changes no sheet and no cache the other scripts use).

Reads lead emails and ad spend back to HISTORY_FROM, then for each channel:
  - prints spend and leads per month,
  - fits leads = a x spend^b on 2026 months only (what the sheet uses now) and on all months,
  - shows how far each older month sits from the 2026 curve, to judge whether older months
    behave the same and can be added to the fit.

Run (from ~/wkt-reports):
    ~/venv/bin/python check_curve_history.py
The first run reads the inbox back to HISTORY_FROM (can take several minutes); later runs reuse
curve_history_leads.json.
"""
import json
import math
import os
from datetime import date, datetime, timedelta, timezone

import requests

import unit_economics as ue

wr = ue.wr
HISTORY_FROM = date(2025, 1, 1)
SPLIT = date(2026, 1, 1)                    # the sheet's curve currently fits from here
MIN_SPEND = 1000
CACHE = os.path.join(ue.HERE, "curve_history_leads.json")


def read_leads(today):
    """All lead emails since HISTORY_FROM, cached in our own file."""
    cache = {"from": HISTORY_FROM.isoformat(), "last_fetch": None, "leads": {}}
    if os.path.exists(CACHE):
        with open(CACHE) as f:
            old = json.load(f)
        if old.get("from") == cache["from"]:
            cache = old
    since = (datetime.fromisoformat(cache["last_fetch"]) - timedelta(days=1)) if cache["last_fetch"] \
        else datetime.combine(HISTORY_FROM, datetime.min.time())
    mailbox = os.getenv("LEADS_MAILBOX", "admin@wekilltermites.com.au")
    print(f"Reading lead emails in {mailbox} since {since:%Y-%m-%d} (first run takes a while)...")
    headers = {"Authorization": f"Bearer {wr.graph_token()}", "Prefer": 'outlook.body-content-type="text"'}
    url = f"{wr.GRAPH_BASE}/users/{mailbox}/messages"
    params = {"$filter": f"receivedDateTime ge {since:%Y-%m-%dT%H:%M:%SZ}",
              "$select": "id,subject,receivedDateTime,body", "$orderby": "receivedDateTime asc", "$top": "100"}
    scanned = 0
    while url:
        r = requests.get(url, headers=headers, params=params, timeout=120)
        r.raise_for_status()
        d = r.json()
        for m in d.get("value", []):
            scanned += 1
            subj = m.get("subject") or ""
            if wr.re.match(r"\s*(re|fw|fwd)\s*:", subj, wr.re.I):
                continue
            lead = wr.parse_lead_email(subj, (m.get("body") or {}).get("content") or "", m["receivedDateTime"])
            if lead:
                cache["leads"][m["id"]] = lead
        if scanned and scanned % 5000 < 100:
            print(f"  ...{scanned} emails scanned")
        url, params = d.get("@odata.nextLink"), None
    cache["last_fetch"] = datetime.now(timezone.utc).replace(tzinfo=None).isoformat(timespec="seconds")
    with open(CACHE, "w") as f:
        json.dump(cache, f)
    leads = list(cache["leads"].values())
    print(f"  {scanned} emails scanned, {len(leads)} lead emails in total")
    return leads


def fit(pts):
    pts = [(math.log(s), math.log(n)) for _, s, n in pts if s >= MIN_SPEND and n > 0]
    if len(pts) < 3:
        return None
    mx = sum(x for x, _ in pts) / len(pts)
    my = sum(y for _, y in pts) / len(pts)
    sxx = sum((x - mx) ** 2 for x, _ in pts)
    b = sum((x - mx) * (y - my) for x, y in pts) / sxx if sxx else 1.0
    a = math.exp(my - b * mx)
    miss = sum(abs(math.exp(y) / (a * math.exp(x) ** b) - 1) for x, y in pts) / len(pts)
    return a, b, len(pts), miss


def show(label, f):
    if not f:
        print(f"  {label}: not enough months")
        return
    a, b, n, miss = f
    at = ", ".join(f"${s // 1000}k -> {a * s ** b:.0f}" for s in (5000, 10000, 20000, 30000))
    print(f"  {label}: b = {b:.2f} from {n} months, average miss {miss:.0%}.  {at}")


def main():
    today = date.today()
    first_month = HISTORY_FROM
    last_month = wr.add_months(today.replace(day=1), -1)          # last full month
    eps = wr.build_episodes(read_leads(today))
    spend = {"Facebook": ue.meta_spend(HISTORY_FROM, today) or {},
             "Google": ue.google_spend(ue.gclient(), HISTORY_FROM, today) or {}}
    for ch in ue.CHANNELS:
        sp = spend[ch]
        print(f"\n=== {ch} ===")
        print(f"  spend data from {min(sp) if sp else 'none'}; "
              f"leads from {min((e['start'] for e in eps if e['channel'] == ch), default='none')}")
        pts, m = [], first_month
        while m <= last_month:
            me = wr.add_months(m, 1) - timedelta(days=1)
            s = sum(v for d, v in sp.items() if m <= d <= me)
            n = sum(1 for e in eps if e["channel"] == ch and m <= e["start"] <= me)
            has_spend = any(m <= d <= me for d in sp)
            pts.append((m, s if has_spend else None, n))
            m = wr.add_months(m, 1)
        new = [(m, s, n) for m, s, n in pts if m >= SPLIT and s is not None]
        old = [(m, s, n) for m, s, n in pts if m < SPLIT and s is not None]
        cur = fit(new)
        print(f"  {'Month':10}{'Spend':>10}{'Leads':>7}{'2026 curve':>12}{'Miss':>7}")
        for m, s, n in pts:
            if s is None:
                print(f"  {m:%b %Y}   {'no spend data':>16}")
                continue
            exp = cur[0] * s ** cur[1] if cur and s >= MIN_SPEND else None
            miss = f"{n / exp - 1:+.0%}" if exp else ""
            print(f"  {m:%b %Y}  {s:>10,.0f}{n:>7}{(f'{exp:.0f}' if exp else ''):>12}{miss:>7}")
        print()
        show("2026 only (sheet now)", cur)
        show("2025 only", fit(old))
        show("All months", fit(old + new))
        if cur and old:
            o = [(s, n) for _, s, n in old if s >= MIN_SPEND and n > 0]
            if o:
                avg = sum(n / (cur[0] * s ** cur[1]) - 1 for s, n in o) / len(o)
                print(f"  Older months vs 2026 curve: on average {avg:+.0%} "
                      f"({'similar' if abs(avg) < 0.2 else 'different'} behaviour)")


if __name__ == "__main__":
    main()
