"""
Live "New Leads" tab: every new lead email lands on the sheet within ~2 minutes. Runs every 2 minutes.

    ~/venv/bin/python new_leads.py            # check the inbox, add new leads, process outcomes
    ~/venv/bin/python new_leads.py --test     # print what it would add, change nothing

Tab "Inbound Leads (new)" (created automatically if missing), newest at the top. Row 1 is the headers:
    Received | Waiting | Client Name | Phone | Email | Address | Service Requested | Enquiry Notes | Source |
    Do This Now | Outcome | Lead ID (hidden)
Waiting = time since the enquiry came in, refreshed every run. Speed matters most on this tab: reps call the
green row (the newest lead without an Outcome). Only Outcome can be edited by reps.

Lead emails = the same ones the weekly report counts: Facebook ("Facebook lead"), Google (Unbounce),
Website ("submitted your form"). Replies / forwards ignored. Someone already on the tab is not added twice.

Outcome (dropdown). Once an Outcome has sat unchanged for 10 minutes (time to fix a wrong pick):
  - Booked / Callback requested / Not interested / Do not contact -> row removed (done). The admin team track
    callbacks on their own list.
  - No answer, FU1 sent -> row removed here and moved to the "Inbound Leads (last 5 days, no contact)" tab
    (via no_answer_queue.json + an inbound_leads.py run), where this counts as call 1 of 5.
Nothing in Outlook is moved or deleted: the weekly report still reads the lead emails.
"""
import os
import re
import sys
import fcntl
import argparse
import subprocess
from datetime import datetime, timedelta, timezone

import inbound_leads as il

TAB = "Inbound Leads (new)"
HEADERS = ["Received", "Waiting", "Client Name", "Phone", "Email", "Address", "Service Requested",
           "Enquiry Notes", "Source", "Do This Now", "Outcome", "Lead ID"]
C = {h: i for i, h in enumerate(HEADERS)}                                    # header -> 0-based column number
C_OUT, C_ID = C["Outcome"], C["Lead ID"]
FIRST_ROW = 2                                                                # leads start under the headers
SEND, NO_ANSWER = il.STEPS[1]                                                # this tab is always call 1
DO_NOW = f"CALL NOW. If customer doesn't answer, send {SEND}"
OUTCOMES = ["Booked", "Callback requested", NO_ANSWER, "Not interested", "Do not contact"]
SETTLE_MIN = 10                                   # outcome must sit unchanged this long before the row goes
STATE = os.path.join(il.HERE, "new_leads_state.json")
LOCK = os.path.join(il.HERE, ".new_leads.lock")


def classify(subject, body):
    t = f"{subject}\n{body}".lower()
    if "submitted your form" in t:
        return "Website"
    if "unbounce" in t and ("gclid" in t or "new lead has been captured" in t):
        return "Google"
    if "facebook lead" in t:
        return "Facebook"
    return None


def new_emails(token, since):
    url = f"{il.GRAPH}/users/{il.MAILBOX}/messages"
    params = {"$filter": f"receivedDateTime ge {since.astimezone(timezone.utc):%Y-%m-%dT%H:%M:%SZ}",
              "$select": "id,subject,receivedDateTime,body", "$orderby": "receivedDateTime desc", "$top": "100"}
    out = []
    while url:
        d = il.graph_get(url, token, params, text_body=True)
        for m in d.get("value", []):
            subj = m.get("subject") or ""
            body = (m.get("body") or {}).get("content") or ""
            if re.match(r"\s*(re|fw|fwd)\s*:", subj, re.I):
                continue
            src = classify(subj, body)
            if not src:
                continue
            p = il.parse(body)
            if not p["phone"] and not p["email"]:
                continue
            p["source"] = src
            p["received"] = datetime.fromisoformat(m["receivedDateTime"].replace("Z", "+00:00")).astimezone(il.BNE)
            p["id"] = m["id"][-24:]
            out.append(p)
        url, params = d.get("@odata.nextLink"), None
    return out


def parse_received(text, now):
    """'Sat 26 Dec 12:21PM' -> datetime (no year on the sheet: a December lead read in January is last year's)."""
    try:
        rec = datetime.strptime(f"{now.year} {text}", "%Y %a %d %b %I:%M%p").replace(tzinfo=il.BNE)
    except ValueError:
        return None
    return rec.replace(year=rec.year - 1) if rec > now + timedelta(days=1) else rec


def waiting(rec, now):
    if rec is None:
        return ""
    mins = max(0, int((now - rec).total_seconds() // 60))
    if mins < 60:
        return f"{mins} min"
    if mins < 24 * 60:
        return f"{mins // 60} hr"
    return f"{mins // (24 * 60)} day{'s' if mins >= 48 * 60 else ''}"


def get_tab(sh):
    try:
        return sh.worksheet(TAB)
    except Exception:
        ws = sh.add_worksheet(title=TAB, rows=200, cols=len(HEADERS))
        ws.update(values=[[h for h in HEADERS if h not in ("Waiting", "Do This Now")]], range_name="A1")
        print(f"Created tab '{TAB}'")
        return ws


def colours(ws, n):
    """Grey: done. Green: the one to call next. The range starts at the header row, because new leads are
    inserted right under it and the rules have to stretch over them."""
    area = {"sheetId": ws.id, "startRowIndex": 0, "endRowIndex": n, "startColumnIndex": 0, "endColumnIndex": C_ID}
    rgb = lambda r, g, b: {"red": r, "green": g, "blue": b}
    rules = [('=AND(ROW()>1,$K1<>"")', {"backgroundColor": rgb(0.9, 0.9, 0.9),
                                        "textFormat": {"foregroundColor": rgb(0.5, 0.5, 0.5)}}),
             ('=AND(ROW()>1,$L1<>"",$K1="",COUNTBLANK($K$1:$K1)=1)', {"backgroundColor": rgb(0.6, 0.88, 0.6)})]
    return [{"addConditionalFormatRule": {"index": i, "rule": {"ranges": [area], "booleanRule": {
        "condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue": f}]}, "format": look}}}}
        for i, (f, look) in enumerate(rules)]


def drop_banner(sh, ws):
    """One-off: remove the banner row from the first version of this layout. One request, all or nothing."""
    meta = next(s for s in sh.fetch_sheet_metadata()["sheets"] if s["properties"]["sheetId"] == ws.id)
    reqs = [{"deleteConditionalFormatRule": {"sheetId": ws.id, "index": 0}}
            for _ in meta.get("conditionalFormats", [])]
    reqs += [
        {"updateSheetProperties": {"properties": {"sheetId": ws.id, "gridProperties": {"frozenRowCount": 1}},
                                   "fields": "gridProperties.frozenRowCount"}},
        {"deleteDimension": {"range": {"sheetId": ws.id, "dimension": "ROWS", "startIndex": 0, "endIndex": 1}}},
    ]
    sh.batch_update({"requests": reqs + colours(ws, ws.row_count - 1)})
    print("Banner removed")


def setup_layout(sh, ws, rows):
    """One-off: turn the old layout (headers in row 1) into the new one, keeping every lead and Outcome.
    Sent as one request, so it either all happens or none of it does."""
    old = [c.strip() for c in rows[0]]
    leads = []
    for r in rows[1:]:
        if any(c.strip() for c in r):
            got = {h: (r[i] if len(r) > i else "") for i, h in enumerate(old)}
            got["Do This Now"] = DO_NOW
            leads.append([got.get(h, "") for h in HEADERS])
    meta = next(s for s in sh.fetch_sheet_metadata()["sheets"] if s["properties"]["sheetId"] == ws.id)
    n, last = max(ws.row_count + 1, len(leads) + 50), len(HEADERS)
    rng = lambda r0, r1, c0, c1: {k: v for k, v in {
        "sheetId": ws.id, "startRowIndex": r0, "endRowIndex": r1,
        "startColumnIndex": c0, "endColumnIndex": c1}.items() if v is not None}
    size = lambda dim, a, b, props: {"updateDimensionProperties": {
        "range": {"sheetId": ws.id, "dimension": dim, "startIndex": a, "endIndex": b},
        "properties": props, "fields": ",".join(props)}}
    fmt = lambda r, f: {"repeatCell": {"range": r, "cell": {"userEnteredFormat": f},
                                       "fields": ",".join(f"userEnteredFormat.{k}" for k in f)}}
    rgb = lambda r, g, b: {"red": r, "green": g, "blue": b}
    cells = [HEADERS] + leads

    reqs = [{"updateSheetProperties": {"properties": {"sheetId": ws.id, "gridProperties": {
        "rowCount": n, "columnCount": max(ws.col_count, last), "frozenRowCount": 1}},
        "fields": "gridProperties.rowCount,gridProperties.columnCount,gridProperties.frozenRowCount"}}]
    reqs += [
        {"updateCells": {"range": rng(0, None, 0, last), "fields": "userEnteredValue,dataValidation"}},
        {"updateCells": {"range": rng(0, len(cells), 0, last), "fields": "userEnteredValue",
                         "rows": [{"values": [{"userEnteredValue": {"stringValue": str(c)}} if c else {}
                                              for c in r]} for r in cells]}},
        fmt(rng(1, None, 0, last), {"wrapStrategy": "CLIP", "verticalAlignment": "MIDDLE",
                                    "textFormat": {"bold": False}}),
        fmt(rng(0, 1, 0, last), {"wrapStrategy": "WRAP", "verticalAlignment": "MIDDLE",
                                 "backgroundColor": rgb(0.847, 0.847, 0.847), "textFormat": {"bold": True}}),
        size("ROWS", 0, n, {"pixelSize": 24}),
        size("COLUMNS", 0, C_ID, {"hiddenByUser": False}),
        size("COLUMNS", C_ID, last, {"hiddenByUser": True}),
    ]
    #         recvd wait name phone email addr svc notes source do  outcome
    widths = [135, 65, 130, 95, 130, 170, 140, 200, 75, 445, 165]
    reqs += [size("COLUMNS", i, i + 1, {"pixelSize": w}) for i, w in enumerate(widths)]
    reqs += colours(ws, n)
    reqs += [{"deleteProtectedRange": {"protectedRangeId": p["protectedRangeId"]}}
             for p in meta.get("protectedRanges", [])]
    reqs.append({"addProtectedRange": {"protectedRange": {
        "range": {"sheetId": ws.id}, "unprotectedRanges": [rng(0, None, C_OUT, C_OUT + 1)],
        "description": "Only Outcome can be edited", "warningOnly": False,
        "editors": {"users": il.LOCK_EDITORS}}}})
    sh.batch_update({"requests": reqs})
    print(f"New layout set up ({len(leads)} lead(s) kept)")


def set_dropdown(sh, ws):
    n = max(ws.row_count, FIRST_ROW)
    sh.batch_update({"requests": [{"setDataValidation": {
        "range": {"sheetId": ws.id, "startRowIndex": FIRST_ROW - 1, "endRowIndex": n,
                  "startColumnIndex": C_OUT, "endColumnIndex": C_OUT + 1},
        "rule": {"condition": {"type": "ONE_OF_LIST", "values": [{"userEnteredValue": o} for o in OUTCOMES]},
                 "showCustomUi": True, "strict": True}}}]})


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--test", action="store_true")
    test = ap.parse_args().test

    lock = open(LOCK, "w")
    try:
        fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)  # never two runs at once
    except OSError:
        return

    now = datetime.now(il.BNE)
    state = il.load_json(STATE)
    seen = state.get("seen", {})                          # lead id -> when added
    pending = state.get("pending", {})                    # lead id -> {"outcome", "since"}
    if state.get("last_poll"):
        since = datetime.fromisoformat(state["last_poll"]) - timedelta(minutes=30)
    else:
        since = now.replace(hour=0, minute=0, second=0, microsecond=0)   # first run: today's leads

    emails = new_emails(il.graph_token(), since)
    sh = il.open_sheet()
    ws = get_tab(sh)
    rows = ws.get_values()
    has_headers = lambda i: len(rows) > i and [c.strip() for c in rows[i][:len(HEADERS)]] == HEADERS
    if has_headers(1) and not test:
        drop_banner(sh, ws)
        ws = sh.worksheet(TAB)
        rows = ws.get_values()
    is_new = has_headers(0)
    if not is_new:
        if not rows or "Lead ID" not in [c.strip() for c in rows[0]]:
            sys.exit(f"'{TAB}': headers not recognised. Nothing changed.")
        if test:
            print("Would set up the new layout first. Run it without --test.")
            return
        setup_layout(sh, ws, rows)
        ws = sh.worksheet(TAB)                            # fresh row / column counts
        set_dropdown(sh, ws)
        rows = ws.get_values()
    body = rows[FIRST_ROW - 1:]
    cell = lambda r, h: r[C[h]].strip() if len(r) > C[h] else ""

    # 1. add new leads (newest first, one per person, not already on the tab)
    on_tab = {cell(r, "Phone") for r in body} | {cell(r, "Email").lower() for r in body}
    on_tab.discard("")
    add, keys = [], set()
    for p in sorted(emails, key=lambda x: x["received"], reverse=True):
        key = p["phone"] or p["email"]
        if p["id"] in seen or key in on_tab or key in keys:
            seen.setdefault(p["id"], now.isoformat())
            continue
        keys.add(key)
        seen[p["id"]] = now.isoformat()
        add.append([p["received"].strftime("%a %d %b %I:%M%p").replace(" 0", " "), waiting(p["received"], now),
                    p["name"], p["phone"], p["email"], " ".join(p["address"].split()), p["service"], p["notes"],
                    p["source"], DO_NOW, "", p["id"]])

    # 2. outcomes that have settled -> remove the row (and queue No answer for the other tab)
    to_delete, queue_add = [], {}
    live = {}
    for i, r in enumerate(body, start=FIRST_ROW):
        lid, out = cell(r, "Lead ID"), cell(r, "Outcome")
        if not lid:
            continue
        if not out:
            pending.pop(lid, None)
            continue
        was = pending.get(lid)
        if not was or was["outcome"] != out:
            live[lid] = {"outcome": out, "since": now.isoformat()}
            continue
        live[lid] = was
        if now - datetime.fromisoformat(was["since"]) < timedelta(minutes=SETTLE_MIN):
            continue
        to_delete.append(i)
        if out.lower().startswith("no answer"):
            rec = parse_received(cell(r, "Received"), now) or now
            queue_add[lid] = {"name": cell(r, "Client Name"), "phone": cell(r, "Phone"), "email": cell(r, "Email"),
                              "address": cell(r, "Address"), "service": cell(r, "Service Requested"),
                              "notes": cell(r, "Enquiry Notes"), "received": rec.isoformat(), "outcome": out}
    gone = set(to_delete)
    pending = {k: v for k, v in live.items()
               if k not in {cell(body[i - FIRST_ROW], "Lead ID") for i in to_delete}}

    print(f"{now:%H:%M} {len(add)} new lead(s), {len(to_delete)} finished/moved")
    if test:
        for r in add:
            print("  + " + " | ".join(str(x) for x in r[:9]))
        return

    # deletes first (bottom up, so row numbers stay right), then inserts at the top
    if to_delete:
        if queue_add:
            q = il.load_json(il.QUEUE)
            q.update(queue_add)
            il.save_json(il.QUEUE, q)
        sh.batch_update({"requests": [
            {"deleteDimension": {"range": {"sheetId": ws.id, "dimension": "ROWS", "startIndex": i - 1, "endIndex": i}}}
            for i in sorted(to_delete, reverse=True)]})
    if add:
        ws.insert_rows(add, row=FIRST_ROW, value_input_option="RAW")
        set_dropdown(sh, sh.worksheet(TAB))

    # 3. refresh Waiting for the leads that were already there
    left = [r for i, r in enumerate(body, start=FIRST_ROW) if i not in gone]
    if left:
        ws.update(values=[[waiting(parse_received(cell(r, "Received"), now), now)] for r in left],
                  range_name=f"B{FIRST_ROW + len(add)}", value_input_option="RAW")

    cutoff = (now - timedelta(days=60)).isoformat()
    il.save_json(STATE, {"last_poll": now.isoformat(), "pending": pending,
                         "seen": {k: v for k, v in seen.items() if v >= cutoff}})

    if queue_add:                                          # show them on the no-contact tab straight away
        subprocess.run([sys.executable, os.path.join(il.HERE, "inbound_leads.py")], cwd=il.HERE)


if __name__ == "__main__":
    main()
