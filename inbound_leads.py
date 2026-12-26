"""
Copy unanswered inbound leads from Outlook into the Google Sheet and run the 5-call process.

    ~/venv/bin/python inbound_leads.py            # hourly: adds new leads only, keeps every Outcome
    ~/venv/bin/python inbound_leads.py --daily    # 6:10am: also counts calls and clears finished leads
    ~/venv/bin/python inbound_leads.py --test     # print what it would write, change nothing (add --daily to preview the morning run)

Reads the admin@ folder "New Leads - No Answer to Call" (wherever it sits in the mailbox), keeps
emails received since START (ignores anything older), and rewrites columns A:K of the tab
"Inbound Leads (last 5 days, no contact)":
    Days Since Received | Client Name | Phone | Email | Address | Service Requested | Enquiry Notes |
    Call Count | Do This Now | Outcome | Lead ID (hidden)
Column L is a spacer. Columns M onwards (the call guide) are only touched once, by setup_layout.
One row per person (repeat enquiries are merged into the newest).

Also takes leads marked No answer on the "Inbound Leads (new)" tab (new_leads.py puts them
in no_answer_queue.json), so nobody has to move the email into the Outlook folder any more.

Calling process the tab enforces (Dec 2026):
  - every lead is called 5 times (MAX_CALLS), once a day. Each No answer adds 1 to Call Count overnight.
  - order: lowest Call Count, then newest. Reps always call the first row without an Outcome (green).
  - "Do This Now" and the Outcome dropdown only show the follow-up for that call (see STEPS).
  - Booked / Callback requested / Not interested / Do not contact / quote sent: off the tab next morning.
  - only Outcome can be edited by reps.

What happens when a lead comes off (morning run):
  - its email(s) move to Deleted Items in Outlook (needs Mail.ReadWrite permission; without it the row
    still drops off and a warning is printed). Moving the email out of the folder by hand also removes it.
  - Callback requested: the email is left where it is and the lead is just hidden from the tab, because
    the admin team track callbacks on their own list.

First run: leads already on the tab had no call count, so it's set from the old day-based rule
(day 0 = no calls yet, day 4 or later = 4 calls). From then on it counts real calls.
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
LOOKBACK = 60                                                                # never look further back than this
START = datetime(2026, 11, 20).date()                                        # ignore older emails in the folder
STATE = os.path.join(HERE, "inbound_outcomes.json")
QUEUE = os.path.join(HERE, "no_answer_queue.json")                           # filled by new_leads.py
GRAPH = "https://graph.microsoft.com/v1.0"
BNE = timezone(timedelta(hours=10))                                          # Brisbane, no DST

HEADERS = ["Days Since Received", "Client Name", "Phone", "Email", "Address", "Service Requested",
           "Enquiry Notes", "Call Count", "Do This Now", "Outcome", "Lead ID"]
C_CALLS, C_DO, C_OUT, C_ID = 7, 8, 9, 10                                     # 0-based column numbers
C_GUIDE = 12                                                                 # call guide (column M)
OUTCOMES = ["Booked", "Callback requested", "No answer", "Not interested", "Do not contact"]   # New Leads tab
DONE = {"booked", "not interested", "do not contact"}

# call number -> (what to send if they don't answer, the no-answer option in the Outcome dropdown)
STEPS = {
    1: ("Inbound FU1 via SMS and email", "No answer, FU1 sent"),
    2: ("Inbound FU2 via SMS", "No answer, FU2 sent"),
    3: ("Inbound FU3 via SMS and Inbound FU2 via email", "No answer, FU3 sent"),
    4: ("Inbound FU4 via SMS", "No answer, FU4 sent"),
    5: ("the automated quote sequence via SMS and email", "No answer, quote sent"),
}
MAX_CALLS = len(STEPS)
QUOTE_SENT = "Quote sent"
CALLBACK = "Callback requested"
LAYOUT_DONE = "Only Outcome can be edited"                                   # marks the tab's layout as set up
# who can edit locked cells: Max O'Reilly, Max Horvath and this bot (it must stay on the list)
LOCK_EDITORS = ["maxxoreilly@gmail.com", "maxhorvath187@gmail.com",
                "wkt-retention-bot@we-kill-termites-471100.iam.gserviceaccount.com"]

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
    "service required": "service",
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


KEY_ONLY_RE = re.compile(r"^\s*([A-Za-z][A-Za-z0-9 _/()'?-]{0,45}?)\s*:\s*$")


def _pairs(body):
    """'key: value' lines, plus website (FormSubmit) style: 'key:' then the value on a later line."""
    pending = None
    for line in (body or "").splitlines():
        t = line.strip().strip("`").strip()
        if not t or re.fullmatch(r"[=\-_*#~. ]+", t):  # blank lines and ===== dividers
            continue
        k = KEY_ONLY_RE.match(t)
        if k:
            pending = k.group(1).strip()
            continue
        m = LINE_RE.match(line)
        if pending and not (m and ":" in line):          # value on its own line (website form)
            yield pending, t
            pending = None
            continue
        pending = None
        if m:
            yield m.group(1).strip(), m.group(2).strip()


def parse(body):
    f, notes = {}, []
    for key, val in _pairs(body):
        if val.startswith("//") or key.lower().startswith(("someone just submitted", "new submission", "here's what")):
            continue
        if re.fullmatch(r"[a-z0-9]+([_-][a-z0-9]+)+", val):  # form codes: internal_pest_control, general-pest
            val = re.sub(r"[_-]", " ", val).capitalize()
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


def load_json(path):
    try:
        with open(path) as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def save_json(path, data):
    tmp = path + ".tmp"
    with open(tmp, "w") as f:
        json.dump(data, f)
    os.replace(tmp, path)


def queued_leads():
    """Leads marked No answer on the New Leads tab."""
    out = []
    for lid, q in load_json(QUEUE).items():
        p = {k: q.get(k, "") for k in ("name", "phone", "email", "address", "service", "notes")}
        p["received"] = datetime.fromisoformat(q["received"]).astimezone(BNE)
        p["id"], p["full_ids"] = lid, []                  # no email to tidy up: it stays in the inbox
        p["q_outcome"] = q.get("outcome", "")             # what was picked on New Leads
        out.append(p)
    return out


def fetch(token):
    return merge_people(fetch_folder(token) + queued_leads())


def fetch_folder(token):
    """Every lead email in the no-answer folder."""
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
    return leads


def merge_people(leads):
    """One row per person: newest enquiry wins, blanks filled from older ones."""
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
    return load_json(STATE)


def open_sheet():
    import gspread
    creds = os.getenv("GSHEET_CREDS", "gcp-service-account.json")
    if not os.path.isabs(creds):
        for base in (os.path.join(HERE, "..", "wkt-retention"), HERE):
            if os.path.exists(os.path.join(base, creds)):
                creds = os.path.join(base, creds)
                break
    return gspread.service_account(filename=creds).open_by_key(SHEET_ID)


def open_tab():
    sh = open_sheet()
    titles = [w.title for w in sh.worksheets()]
    if TAB not in titles:
        for old in OLD_TABS:
            if old in titles:
                sh.worksheet(old).update_title(TAB)
                print(f"Renamed tab '{old}' to '{TAB}'")
                break
    return sh, sh.worksheet(TAB)


def reset_checklist(sh):
    """Morning run: untick every box on the Daily Checklist tab (greyed, empty cells are left alone)."""
    try:
        ws = sh.worksheet("Daily Checklist")
    except Exception:
        return
    rows = ws.get_values("C4:Z60")
    if rows:
        ws.update(values=[["FALSE" if v.strip().upper() == "TRUE" else v for v in r] for r in rows],
                  range_name="C4", value_input_option="USER_ENTERED")
        print("Daily Checklist reset")


# ── the 5-call process ───────────────────────────────────────────────────────
def finished(st):
    """Done for good: the row goes and the email is deleted."""
    out = st.get("outcome", "").lower()
    return out in DONE or "quote sent" in out or st.get("quote", "").lower() == "yes"


def called_back(st):
    """Callback: the row goes, the email stays. No quote needed, whichever call it is."""
    return st.get("outcome", "").lower() == CALLBACK.lower()


def step(calls):
    """What to do on this row -> (Do This Now, no-answer option)."""
    if calls >= MAX_CALLS:
        return f"Don't call. Send {STEPS[MAX_CALLS][0]}", QUOTE_SENT
    send, option = STEPS[calls + 1]
    return f"If customer doesn't answer, send {send}", option


def read_outcomes(rows, state, now):
    """Remember the outcomes typed into the sheet since the last run (columns found by header name)."""
    if not rows:
        return
    h = [c.strip() for c in rows[0]]
    if "Lead ID" not in h:
        return
    ii = h.index("Lead ID")
    io = h.index("Outcome") if "Outcome" in h else None
    iq = h.index("Quote Sent?") if "Quote Sent?" in h else None              # old layout only
    cell = lambda r, i: r[i].strip() if i is not None and len(r) > i else ""
    for r in rows[1:]:
        for one in filter(None, (x.strip() for x in cell(r, ii).split(","))):
            st = state.setdefault(one, {})
            st.update({"outcome": cell(r, io), "at": now.isoformat()})
            if iq is not None:
                st["quote"] = cell(r, iq)


def build(leads, state, now, daily):
    """-> (rows to write, finished leads, callback leads). Updates `state`."""
    first_run = "_calls_from" not in state
    rows, done, callbacks = [], [], []
    for p in leads:
        if state.get(p["ids"][0], {}).get("gone"):        # callback already taken off (a new enquiry shows again)
            continue
        st = next((state[i] for i in p["ids"] if i in state and not state[i].get("gone")), None)
        known = st is not None
        st = dict(st) if known else {"outcome": p.get("q_outcome", "")}      # carry the New Leads outcome
        days = (now.date() - p["received"].date()).days
        if "calls" not in st:
            st["calls"] = min(max(days, 0), MAX_CALLS - 1) if first_run and known else 0
        st["at"] = now.isoformat()
        if called_back(st) and daily:
            callbacks.append(p)
            for i in p["ids"]:
                state[i] = {"gone": True, "at": now.isoformat()}
            continue
        if daily:
            if finished(st):
                done.append(p)
                continue
            if st.get("outcome", "").lower().startswith("no answer"):
                st["calls"] += 1                          # one call logged; cleared so they get called again
                st["outcome"] = ""
        for i in p["ids"]:
            state[i] = dict(st)
        text, option = step(st["calls"])
        rows.append({"sort": (st["calls"], -p["received"].timestamp()), "option": option,
                     "cells": [days, p["name"], p["phone"], p["email"], " ".join(p["address"].split()), p["service"],
                               p["notes"], st["calls"], text, st.get("outcome", ""), ",".join(p["ids"])]})
    state.setdefault("_calls_from", {"at": now.isoformat()})
    rows.sort(key=lambda r: r["sort"])
    return rows, done, callbacks


def trim_state(state, queue, now):
    """Forget leads not seen for 14 days (90 for callbacks, whose email may still be in the folder)."""
    keep = lambda v, days: v.get("at", "") >= (now - timedelta(days=days)).isoformat()
    return {k: v for k, v in state.items()
            if k.startswith("_") or k in queue or keep(v, 90 if v.get("gone") else 14)}


# ── layout ───────────────────────────────────────────────────────────────────
GUIDE = {
    "1. Who to call next: start at the top of the list (newest first).":
        "1. Who to call next: always the GREEN row. Work from the top down. Don't skip anyone.",
    "2. Call every lead once a day for 5 days: day 0 to day 4. Day 0 is the day the enquiry came in.":
        "2. Call every lead 5 times, once a day.",
    "Day 0 → Inbound FU1 (SMS and Email)": "      Call 1 → Inbound FU1 (SMS and Email)",
    "Day 1 → Inbound FU2 (SMS)": "      Call 2 → Inbound FU2 (SMS)",
    "Day 2 → Inbound FU3 (SMS) and Inbound FU2 (Email)": "      Call 3 → Inbound FU3 (SMS) and Inbound FU2 (Email)",
    "Day 3 → Inbound FU4 (SMS)": "      Call 4 → Inbound FU4 (SMS)",
    "Day 4 → send the automated quote sequence (SMS and Email). Then set Quote Sent? to Yes.":
        "      Call 5 → send the automated quote sequence (SMS and Email)",
    "5. After every call, pick an Outcome.":
        "5. After every call, pick an Outcome. Only pick \"sent\" once you have actually sent it.",
    "• No answer → Outcome clears overnight. Call again, mark it again.":
        "• No answer → stays, Call Count goes up by 1 overnight. Call again the next day.",
    "• Quote Sent? shows up on day 4.":
        "• Callback requested: put it on your callback list first. They won't come back to this list.",
    "• Booked / Not interested / Do not contact / Quote Sent? = Yes → gone tomorrow.":
        "• Booked / Callback requested / Not interested / Do not contact / quote sent → gone tomorrow.",
    "• Only change Outcome and Quote Sent?. Never touch anything else.":
        "• Only change Outcome. Never touch anything else.",
}


def setup_layout(sh, ws):
    """One-off: new columns, widths, colours, lock and call guide wording. One request, so all or nothing.
    The lock's description (LAYOUT_DONE) marks it as done, so later changes by hand are left alone."""
    meta = next(s for s in sh.fetch_sheet_metadata()["sheets"] if s["properties"]["sheetId"] == ws.id)
    locks = meta.get("protectedRanges", [])
    if any(p.get("description") == LAYOUT_DONE for p in locks):
        return
    n = ws.row_count
    guide = ws.col_values(12)                              # column L, before the new column pushes it to M
    rng = lambda r0, r1, c0, c1: {k: v for k, v in {
        "sheetId": ws.id, "startRowIndex": r0, "endRowIndex": r1,
        "startColumnIndex": c0, "endColumnIndex": c1}.items() if v is not None}
    size = lambda dim, a, b, props: {"updateDimensionProperties": {
        "range": {"sheetId": ws.id, "dimension": dim, "startIndex": a, "endIndex": b},
        "properties": props, "fields": ",".join(props)}}
    fmt = lambda r, f: {"repeatCell": {"range": r, "cell": {"userEnteredFormat": f},
                                       "fields": ",".join(f"userEnteredFormat.{k}" for k in f)}}
    colour = lambda i, ranges, formula, f: {"addConditionalFormatRule": {"index": i, "rule": {
        "ranges": ranges, "booleanRule": {"condition": {
            "type": "CUSTOM_FORMULA", "values": [{"userEnteredValue": formula}]}, "format": f}}}}
    rgb = lambda r, g, b: {"red": r, "green": g, "blue": b}

    reqs = [
        {"insertDimension": {"range": {"sheetId": ws.id, "dimension": "COLUMNS", "startIndex": 11, "endIndex": 12},
                             "inheritFromBefore": True}},
        {"updateCells": {"range": rng(0, None, 0, 11), "fields": "userEnteredValue,dataValidation"}},
        {"updateCells": {"range": rng(0, 1, 0, 11), "fields": "userEnteredValue",
                         "rows": [{"values": [{"userEnteredValue": {"stringValue": x}} for x in HEADERS]}]}},
        fmt(rng(1, None, 0, 11), {"wrapStrategy": "CLIP", "verticalAlignment": "MIDDLE",
                                  "backgroundColor": rgb(1, 1, 1), "textFormat": {"bold": False}}),
        fmt(rng(0, 1, 0, 11), {"wrapStrategy": "WRAP", "verticalAlignment": "MIDDLE",
                               "backgroundColor": rgb(0.847, 0.847, 0.847), "textFormat": {"bold": True}}),
        fmt(rng(0, None, 0, 1), {"horizontalAlignment": "CENTER"}),
        fmt(rng(0, None, C_CALLS, C_CALLS + 1), {"horizontalAlignment": "CENTER"}),
        size("ROWS", 0, 1, {"pixelSize": 38}),
        size("ROWS", 1, n, {"pixelSize": 24}),
        size("COLUMNS", 0, C_ID, {"hiddenByUser": False}),
        size("COLUMNS", C_ID, C_ID + 1, {"hiddenByUser": True}),
        size("COLUMNS", 11, 12, {"pixelSize": 30}),
        {"updateSheetProperties": {"properties": {"sheetId": ws.id, "gridProperties": {"frozenRowCount": 1}},
                                   "fields": "gridProperties.frozenRowCount"}},
        # grey: done. green: the one to call next.
        colour(0, [rng(1, None, 0, C_ID)], '=$J2<>""',
               {"backgroundColor": rgb(0.9, 0.9, 0.9), "textFormat": {"foregroundColor": rgb(0.5, 0.5, 0.5)}}),
        colour(1, [rng(1, None, 0, C_ID)], '=AND($K2<>"",$J2="",COUNTBLANK($J$2:$J2)=1)',
               {"backgroundColor": rgb(0.6, 0.88, 0.6)}),
    ]
    #         days name phone email addr svc  notes calls do   outcome
    widths = [75, 130, 95, 130, 170, 140, 200, 60, 470, 165]
    reqs += [size("COLUMNS", i, i + 1, {"pixelSize": w}) for i, w in enumerate(widths)]
    for i, r in enumerate(guide):
        if r.strip() in GUIDE:
            reqs.append({"updateCells": {
                "range": rng(i, i + 1, C_GUIDE, C_GUIDE + 1), "fields": "userEnteredValue",
                "rows": [{"values": [{"userEnteredValue": {"stringValue": GUIDE[r.strip()]}}]}]}})
    reqs += [{"deleteProtectedRange": {"protectedRangeId": p["protectedRangeId"]}} for p in locks]
    reqs.append({"addProtectedRange": {"protectedRange": {
        "range": {"sheetId": ws.id}, "unprotectedRanges": [rng(1, None, C_OUT, C_OUT + 1)],
        "description": LAYOUT_DONE, "warningOnly": False, "editors": {"users": LOCK_EDITORS}}}})
    sh.batch_update({"requests": reqs})
    print("New call process layout set up")


def write_rows(sh, ws, rows):
    need = len(rows) + 2
    if ws.row_count < need:
        ws.add_rows(need - ws.row_count)
    ws.batch_clear([f"A2:K{max(ws.row_count, need)}"])    # only the lead columns; the call guide stays
    if rows:
        ws.update(values=[r["cells"] for r in rows], range_name="A2", value_input_option="RAW")
    n = max(ws.row_count, need)
    col = lambda r0, r1: {"sheetId": ws.id, "startRowIndex": r0, "endRowIndex": r1,
                          "startColumnIndex": C_OUT, "endColumnIndex": C_OUT + 1}
    reqs, start = [], 0
    for i in range(1, len(rows) + 1):                     # one dropdown per block of rows on the same call
        if i == len(rows) or rows[i]["option"] != rows[start]["option"]:
            vals = ["Booked", CALLBACK, rows[start]["option"], "Not interested", "Do not contact"]
            reqs.append({"setDataValidation": {"range": col(start + 1, i + 1), "rule": {
                "condition": {"type": "ONE_OF_LIST", "values": [{"userEnteredValue": v} for v in vals]},
                "showCustomUi": True, "strict": True}}})
            start = i
    reqs.append({"setDataValidation": {"range": col(len(rows) + 1, n)}})     # empty rows below the list
    sh.batch_update({"requests": reqs})


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--test", action="store_true")
    ap.add_argument("--daily", action="store_true", help="morning run: count calls, remove finished leads")
    args = ap.parse_args()
    test, daily = args.test, args.daily

    token = graph_token()
    state = load_state()
    now = datetime.now(BNE)
    leads = fetch(token)

    sh, ws = open_tab()
    read_outcomes(ws.get_values("A:K"), state, now)
    queue = load_json(QUEUE)
    state = trim_state(state, queue, now)
    rows, done, callbacks = build(leads, state, now, daily)

    print(f"[{'daily' if daily else 'hourly'}] {len(leads)} unanswered lead(s) since {START}, "
          f"{len(done) + len(callbacks)} removed, {len(rows)} on the tab")
    if test:
        for r in rows:
            print("  " + " | ".join(str(x) for x in r["cells"][:10]))
        for p in done:
            print(f"  would remove from Outlook: {p['name']} ({p['phone'] or p['email']})")
        for p in callbacks:
            print(f"  would take off the tab (callback): {p['name']} ({p['phone'] or p['email']})")
        return

    # clean up Outlook: move finished leads' emails to Deleted Items (callbacks keep theirs)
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
    # finished leads that came from the New Leads tab leave the queue for good
    finished_ids = {i for p in done + callbacks for i in p["ids"]}
    if finished_ids & set(queue):
        queue = load_json(QUEUE)                          # re-read: new_leads.py may have added some
        save_json(QUEUE, {k: v for k, v in queue.items() if k not in finished_ids})

    if daily:
        reset_checklist(sh)

    setup_layout(sh, ws)
    save_json(STATE, state)                               # before the rewrite, so counts survive if it fails
    write_rows(sh, ws, rows)


if __name__ == "__main__":
    main()
