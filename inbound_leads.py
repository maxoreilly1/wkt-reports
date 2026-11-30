"""
Copy unanswered inbound leads from Outlook into the Google Sheet, every morning.

    ~/venv/bin/python inbound_leads.py            # update the sheet
    ~/venv/bin/python inbound_leads.py --daily    # 6:10am: also clears finished leads and No answer
    ~/venv/bin/python inbound_leads.py            # hourly: adds new leads only, keeps every Outcome
    ~/venv/bin/python inbound_leads.py --test     # print what it would write, change nothing (add --daily to preview the morning run)

Reads the admin@ folder "New Leads - No Answer to Call" (wherever it sits in the mailbox), keeps
emails received since START (ignores anything older), and rewrites columns A:J of the tab
"Inbound Leads (last 5 days, no contact)":
    Days Since Received | Client Name | Phone | Email | Address | Service Requested | Enquiry Notes |
    Outcome | Quote Sent? | Lead ID (hidden)
Columns K onwards (the call guide) are never touched.
Newest leads at the top. One row per person (repeat enquiries are merged into the newest).

Outcome (dropdown): Booked | Callback requested | No answer | Not interested | Do not contact
Quote Sent? (Yes/No dropdown): only on leads that have reached day 4 (pre-filled "No").
  - Both are remembered between runs (by the hidden Lead ID column).
  - Booked / Not interested / Do not contact / Quote Sent? = Yes: next morning the lead drops off the
    tab AND its email(s) are moved to Deleted Items in Outlook (needs Mail.ReadWrite permission;
    without it the row still drops off and a warning is printed).
  - No answer: the lead stays, but the Outcome is cleared every morning so it gets called again.
  - Callback requested: stays, and the Outcome is kept.
  - From day 4 a lead stays on the tab (however old) until it is finished as above.
  - Moving the email out of the Outlook folder by hand also removes the lead next morning.
"""
import os
import re
import sys
import json
import argparse
from datetime import datetime, timedelta, timezone

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
try:
    from dotenv import load_dotenv
    load_dotenv(os.path.join(HERE, ".env"))                                  # Microsoft keys
    load_dotenv(os.path.join(HERE, "..", "wkt-retention", ".env"))           # Google sheet key
except ImportError:
    pass

MAILBOX = os.getenv("LEADS_MAILBOX", "admin@wekilltermites.com.au")
FOLDER = os.getenv("NO_ANSWER_FOLDER", "New Leads - No Answer to Call")
SHEET_ID = os.getenv("SHEET_ID", "1ZYlZqqL2fNN1--t282adwLe1vnUfaEUIOjsaQDViWjU")
TAB = "Inbound Leads (last 5 days, no contact)"
OLD_TABS = ["Inbound Leads (last 7 days, no contact)"]                       # renamed to TAB on first run
DAYS = 4                                                                     # Quote Sent? appears on day 4
LOOKBACK = 60                                                                # never look further back than this
START = datetime(2026, 11, 20).date()                                        # ignore older emails in the folder
STATE = os.path.join(HERE, "inbound_outcomes.json")
GRAPH = "https://graph.microsoft.com/v1.0"
BNE = timezone(timedelta(hours=10))                                          # Brisbane, no DST

HEADERS = ["Days Since Received", "Client Name", "Phone", "Email", "Address", "Service Requested",
           "Enquiry Notes", "Outcome", "Quote Sent?", "Lead ID"]
C_OUT, C_QUOTE, C_ID = 7, 8, 9                                               # 0-based column numbers
OUTCOMES = ["Booked", "Callback requested", "No answer", "Not interested", "Do not contact"]
DONE = {"booked", "not interested", "do not contact"}

PHONE_RE = re.compile(r"(?<![\w+])(?:\+?61[\s-]?|0)([2-478](?:[\s-]?\d){8})(?!\w)")
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
LINE_RE = re.compile(r"^\s*([A-Za-z][A-Za-z0-9 _/()'?-]{0,45}?)\s*(?::|\t+| {2,})\s*(\S.*)$")

# form field name (lower case, _ -> space) -> column
FIELD = {
    "name": "name", "full name": "name", "your name": "name", "first name": "first", "last name": "last",
    "phone": "phone", "phone number": "phone", "mobile": "phone", "mobile number": "phone", "contact number": "phone",
    "email": "email", "email address": "email", "your email": "email",
    "address": "address", "location": "address", "suburb": "address", "street address": "address",
    "property address": "address", "postcode": "address",
    "service requested": "service", "service needed": "service", "service": "service",
    "services": "service", "service type": "service", "what service do you need": "service",
}
# lines that are lead-source / tracking info, not useful for the call
SKIP = ("page", "page name", "campaign", "ad set", "ad", "created", "form", "url", "variant", "gclid",
        "visit this link", "lead source", "landing page", "date", "time", "ip address", "fbclid",
        "utm", "submitted", "page url", "referrer")


def graph_get(url, token, params=None, text_body=False):
    h = {"Authorization": f"Bearer {token}"}
    if text_body:
        h["Prefer"] = 'outlook.body-content-type="text"'
    r = requests.get(url, headers=h, params=params, timeout=60)
    r.raise_for_status()
    return r.json()


def move_to_deleted(token, msg_id):
    r = requests.post(f"{GRAPH}/users/{MAILBOX}/messages/{msg_id}/move",
                      headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json"},
                      json={"destinationId": "deleteditems"}, timeout=30)
    return r.status_code


def graph_token():
    r = requests.post(
        f"https://login.microsoftonline.com/{os.environ['MS_TENANT_ID']}/oauth2/v2.0/token",
        data={"client_id": os.environ["MS_CLIENT_ID"], "client_secret": os.environ["MS_CLIENT_SECRET"],
              "scope": "https://graph.microsoft.com/.default", "grant_type": "client_credentials"},
        timeout=30)
    r.raise_for_status()
    return r.json()["access_token"]


def find_folder(token):
    """Search the whole mailbox (top level, then sub-folders) for the folder by name."""
    want = FOLDER.strip().lower()
    queue = [f"{GRAPH}/users/{MAILBOX}/mailFolders"]
    while queue:
        url = queue.pop(0)
        params = {"$top": "100", "$select": "id,displayName,childFolderCount"}
        while url:
            d = graph_get(url, token, params)
            for f in d.get("value", []):
                if (f.get("displayName") or "").strip().lower() == want:
                    return f["id"]
                if f.get("childFolderCount"):
                    queue.append(f"{GRAPH}/users/{MAILBOX}/mailFolders/{f['id']}/childFolders")
            url, params = d.get("@odata.nextLink"), None
    sys.exit(f"Folder '{FOLDER}' not found in {MAILBOX}.")


def norm_phone(text):
    m = PHONE_RE.search(text or "")
    return "0" + re.sub(r"\D", "", m.group(1)) if m else ""


def parse(body):
    f, notes = {}, []
    for line in (body or "").splitlines():
        m = LINE_RE.match(line)
        if not m:
            continue
        key, val = m.group(1).strip(), m.group(2).strip()
        k = key.lower().replace("_", " ").strip()
        if k == "page name" and "page" not in f:
            f["page"] = val
        if k.startswith("visit this link") or k in SKIP or k.startswith("utm") or val.lower().startswith("http"):
            continue
        col = FIELD.get(k)
        if col and col not in f:
            f[col] = val
        elif not col:
            notes.append(f"{key.replace('_', ' ').capitalize()}: {val}")
    name = f.get("name") or " ".join(x for x in (f.get("first"), f.get("last")) if x)
    phone = norm_phone(f.get("phone", "")) or norm_phone(body)
    email = (f.get("email") or "").strip()
    if not EMAIL_RE.fullmatch(email):
        em = [e for e in EMAIL_RE.findall(body or "") if "wekilltermite" not in e.lower()]
        email = em[0] if em else ""
    return {"name": name.title() if name.islower() else name, "phone": phone, "email": email.lower(),
            "address": f.get("address", ""), "service": f.get("service") or f.get("page", ""), "notes": "; ".join(notes)}


def fetch(token):
    fid = find_folder(token)
    first_day = max(START, datetime.now(BNE).date() - timedelta(days=LOOKBACK))
    since = datetime(first_day.year, first_day.month, first_day.day, tzinfo=BNE).astimezone(
        timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    url = f"{GRAPH}/users/{MAILBOX}/mailFolders/{fid}/messages"
    params = {"$filter": f"receivedDateTime ge {since}", "$select": "id,subject,receivedDateTime,body",
              "$orderby": "receivedDateTime desc", "$top": "100"}
    leads = []
    while url:
        d = graph_get(url, token, params, text_body=True)
        for m in d.get("value", []):
            if re.match(r"\s*(re|fw|fwd)\s*:", m.get("subject") or "", re.I):
                continue
            p = parse((m.get("body") or {}).get("content") or "")
            if not p["phone"] and not p["email"]:
                continue
            p["received"] = datetime.fromisoformat(m["receivedDateTime"].replace("Z", "+00:00")).astimezone(BNE)
            p["id"] = m["id"][-24:]                       # short stable id for the hidden column
            p["full_ids"] = [m["id"]]
            leads.append(p)
        url, params = d.get("@odata.nextLink"), None
    # one row per person: newest email wins, blanks filled from older ones
    out, seen = [], {}
    for p in sorted(leads, key=lambda x: x["received"], reverse=True):
        key = p["phone"] or p["email"]
        if key in seen:
            keep = seen[key]
            for c in ("name", "email", "address", "service", "notes"):
                keep[c] = keep[c] or p[c]
            keep["ids"].append(p["id"])
            keep["full_ids"] += p["full_ids"]
            continue
        p["ids"] = [p["id"]]
        seen[key] = p
        out.append(p)
    return out


def load_state():
    try:
        with open(STATE) as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def open_tab():
    import gspread
    creds = os.getenv("GSHEET_CREDS", "gcp-service-account.json")
    if not os.path.isabs(creds):
        for base in (os.path.join(HERE, "..", "wkt-retention"), HERE):
            if os.path.exists(os.path.join(base, creds)):
                creds = os.path.join(base, creds)
                break
    sh = gspread.service_account(filename=creds).open_by_key(SHEET_ID)
    titles = [w.title for w in sh.worksheets()]
    if TAB not in titles:
        for old in OLD_TABS:
            if old in titles:
                sh.worksheet(old).update_title(TAB)
                print(f"Renamed tab '{old}' to '{TAB}'")
                break
    return sh, sh.worksheet(TAB)


def finished(st):
    return (st.get("outcome", "").lower() in DONE) or st.get("quote", "").lower() == "yes"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--test", action="store_true")
    ap.add_argument("--daily", action="store_true", help="morning run: remove finished leads, clear No answer")
    args = ap.parse_args()
    test, daily = args.test, args.daily

    token = graph_token()
    leads = fetch(token)
    state = load_state()
    now = datetime.now(BNE)

    sh, ws = open_tab()
    if ws:
        # remember outcomes / quote answers typed into the sheet since the last run (found by header name)
        rows = ws.get_values("A:J")
        if rows:
            h = [c.strip() for c in rows[0]]
            if "Lead ID" in h:
                ii = h.index("Lead ID")
                io = h.index("Outcome") if "Outcome" in h else None
                iq = h.index("Quote Sent?") if "Quote Sent?" in h else None
                cell = lambda r, i: r[i].strip() if i is not None and len(r) > i else ""
                for r in rows[1:]:
                    lid, out, q = cell(r, ii), cell(r, io), cell(r, iq)
                    for one in filter(None, (x.strip() for x in lid.split(","))):
                        st = state.get(one, {})
                        st.update({"outcome": out, "quote": q, "at": now.isoformat()})
                        state[one] = st

    cutoff = (now - timedelta(days=14)).isoformat()
    state = {k: v for k, v in state.items() if v.get("at", "") >= cutoff}

    table, done = [], []
    for p in leads:
        st = next((state[i] for i in p["ids"] if i in state), {})
        if daily and finished(st):
            done.append(p)
            continue
        days = (now.date() - p["received"].date()).days
        quote = (st.get("quote") or "No") if days >= DAYS else ""
        outcome = st.get("outcome", "")
        if daily and outcome.lower() == "no answer":
            outcome = ""                                  # cleared each run so the lead gets called again today
        table.append([days, p["name"], p["phone"], p["email"], p["address"], p["service"], p["notes"],
                      outcome, quote, ",".join(p["ids"])])

    print(f"[{'daily' if daily else 'hourly'}] {len(leads)} unanswered lead(s) since {START}, {len(done)} removed, "
          f"{len(table)} on the tab")
    if test:
        for r in table:
            print("  " + " | ".join(str(x) for x in r[:9]))
        for p in done:
            print(f"  would remove from Outlook: {p['name']} ({p['phone'] or p['email']})")
        return

    # clean up Outlook: move finished leads' emails to Deleted Items
    moved = denied = 0
    for p in done:
        for mid in p["full_ids"]:
            code = move_to_deleted(token, mid)
            if code in (200, 201):
                moved += 1
            elif code == 403:
                denied += 1
    if moved:
        print(f"Moved {moved} email(s) to Deleted Items")
    if denied:
        print(f"WARNING: no permission to move {denied} email(s). Add Mail.ReadWrite (Application) "
              f"to the Microsoft app and grant admin consent.")

    ws.batch_clear(["A:J"])                       # only the lead columns; the call guide in K onwards stays
    if ws.row_count < len(table) + 2:
        ws.add_rows(len(table) + 2 - ws.row_count)
    ws.update(values=[HEADERS] + table, range_name="A1", value_input_option="RAW")
    n = max(ws.row_count, len(table) + 1)
    rng = lambda r0, r1, c: {"sheetId": ws.id, "startRowIndex": r0, "endRowIndex": r1,
                             "startColumnIndex": c, "endColumnIndex": c + 1}
    dropdown = lambda vals: {"condition": {"type": "ONE_OF_LIST",
                                           "values": [{"userEnteredValue": v} for v in vals]},
                             "showCustomUi": True, "strict": False}
    reqs = [
        {"setDataValidation": {"range": rng(1, n, C_OUT), "rule": dropdown(OUTCOMES)}},
        {"setDataValidation": {"range": rng(1, n, C_QUOTE)}},                  # clear, then day-4 rows only
        {"updateDimensionProperties": {
            "range": {"sheetId": ws.id, "dimension": "COLUMNS", "startIndex": 0, "endIndex": C_ID},
            "properties": {"hiddenByUser": False}, "fields": "hiddenByUser"}},
        {"updateDimensionProperties": {
            "range": {"sheetId": ws.id, "dimension": "COLUMNS", "startIndex": C_ID, "endIndex": C_ID + 1},
            "properties": {"hiddenByUser": True}, "fields": "hiddenByUser"}},
        {"updateSheetProperties": {"properties": {"sheetId": ws.id, "gridProperties": {"frozenRowCount": 1}},
                                   "fields": "gridProperties.frozenRowCount"}},
    ]
    for i, r in enumerate(table, start=1):
        if r[C_QUOTE]:
            reqs.append({"setDataValidation": {"range": rng(i, i + 1, C_QUOTE), "rule": dropdown(["Yes", "No"])}})
    sh.batch_update({"requests": reqs})
    with open(STATE, "w") as f:
        json.dump(state, f)


if __name__ == "__main__":
    main()
