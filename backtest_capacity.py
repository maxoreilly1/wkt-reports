"""
Accuracy check for the 3-month tech demand forecast. READ-ONLY: changes nothing, writes nothing.

    cd ~/wkt-reports && ~/venv/bin/python backtest_capacity.py

For each of the last 6 complete months, it forecasts that month's tech job hours as if it were
1, 2 and 3 months earlier (using only data from before then), and compares with the hours actually
booked. Hours = scheduled job time in ServiceM8 (no drive gaps), techs only, Max Horvath excluded,
leave jobs excluded.

Forecast = A + B + C + D
  A Returning customers = customers due (serviced 12 months earlier) x return rate x hours per
    returning customer
  B New from ads (per channel) = spend pace x leads per $ (season-adjusted) x throughput x hours per
    booked lead (30 days). Facebook winter factor 0.5 for Jun-Sep, Google none.
  C Follow-ups (fixup / service call / warranty) = average of the last 3 months
  D Other (referrals, commercial, organic) = average of the last 3 months
"""
import os
import sys
from collections import defaultdict
from datetime import date, timedelta

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import unit_economics as ue          # noqa: E402
wr = ue.wr

MONTHS_BACK = 6
FB_WINTER = {6, 7, 8, 9}
FB_WINTER_FACTOR = 0.5
RETURN_GAP_DAYS = 180
LEAVE_WORDS = ("rostered day off", "annual leave", "no book")
FOLLOWUP_WORDS = ("fixup", "fix up", "fix-up", "service call", "warranty")


def mstart(d):
    return d.replace(day=1)


def mend(d):
    return wr.add_months(mstart(d), 1) - timedelta(days=1)


def season(ch, d):
    return FB_WINTER_FACTOR if ch == "Facebook" and d.month in FB_WINTER else 1.0


def main():
    today = date.today()
    gc = ue.gclient()
    sm8 = wr.fetch_sm8()
    leads = wr.fetch_leads(today)
    jobs_by_co = wr.booked_jobs_by_company(sm8["job"], sm8["jobactivity"])
    eps = wr.attach_bookings(wr.build_episodes(leads), wr.contact_index(sm8), jobs_by_co)
    eps = [e for e in eps if e["channel"] in ue.CHANNELS]
    spend = {"Facebook": ue.meta_spend(date(2026, 1, 1), today) or {},
             "Google": ue.google_spend(gc, date(2026, 1, 1), today) or {}}

    # techs (current + past), Max Horvath excluded
    uuid_of = {}
    for st in sm8["staff"]:
        uuid_of.setdefault(ue.norm_name(wr.staff_name(st)), st.get("uuid"))
    techs = set()
    for group, shown, _, sm8_names in ue.STAFF:
        if group.startswith("Tech"):
            techs |= {uuid_of[ue.norm_name(n)] for n in sm8_names if ue.norm_name(n) in uuid_of}
    techs -= {uuid_of.get(ue.norm_name(n)) for n in ue.OWNER_TECHS}

    jobs = {j["uuid"]: j for j in sm8["job"] if j.get("uuid")}
    text = lambda j: f"{j.get('job_description') or ''} {j.get('work_done_description') or ''}".lower()

    # job hours by activity date (techs only, leave jobs excluded)
    hours = defaultdict(lambda: defaultdict(float))     # job -> date -> hours
    first = {}
    for a in sm8["jobactivity"]:
        if not wr.is_active(a) or a.get("staff_uuid") not in techs:
            continue
        j = jobs.get(a.get("job_uuid"))
        if not j or any(w in text(j) for w in LEAVE_WORDS):
            continue
        s, e = wr.parse_dt(a.get("start_date")), wr.parse_dt(a.get("end_date"))
        if not s or not e or e <= s:
            continue
        hours[j["uuid"]][s.date()] += (e - s).total_seconds() / 3600
        first[j["uuid"]] = min(first.get(j["uuid"], s.date()), s.date())

    # completions per customer (not follow-ups)
    done = defaultdict(list)
    for j in jobs.values():
        if (j.get("status") or "").lower() == "completed" and wr.is_active(j) \
                and not any(w in text(j) for w in FOLLOWUP_WORDS):
            cd = wr.parse_date(j.get("completion_date"))
            if cd and j.get("company_uuid"):
                done[j["company_uuid"]].append(cd)
    any_job_dates = defaultdict(list)                   # customer -> dates of jobs on the calendar
    for ju, d0 in first.items():
        cu = jobs[ju].get("company_uuid")
        if cu:
            any_job_dates[cu].append(d0)

    # classify each job
    ad_window = defaultdict(list)                       # customer -> [(lead start, channel)]
    for e in eps:
        for cu in e["companies"]:
            ad_window[cu].append((e["start"], e["channel"]))
    cls = {}
    for ju, d0 in first.items():
        j, cu = jobs[ju], jobs[ju].get("company_uuid")
        if any(w in text(j) for w in FOLLOWUP_WORDS):
            cls[ju] = "C"
        elif cu and any(c <= d0 - timedelta(days=RETURN_GAP_DAYS) for c in done.get(cu, [])):
            cls[ju] = "A"
        elif cu and any(s - timedelta(days=1) <= d0 <= s + timedelta(days=30) for s, _ in ad_window.get(cu, [])):
            cls[ju] = "B"
        else:
            cls[ju] = "D"

    def actual(frm, to, klass=None):
        return sum(h for ju, by in hours.items() if klass in (None, cls[ju])
                   for d, h in by.items() if frm <= d <= to)

    def due(m):                                         # customers serviced in month m-12
        a = wr.add_months(mstart(m), -12)
        return {cu for cu, ds in done.items() if any(a <= d <= mend(a) for d in ds)}

    def forecast(M, T, actual_spend=False):
        out = {}
        # A
        rates, n_due = [], 0
        for k in range(4, 10):
            X = wr.add_months(mstart(T), -k)
            custs = due(X)
            lo, hi = X - timedelta(days=30), wr.add_months(mend(X), 3)
            ret = sum(1 for cu in custs if any(lo <= d <= hi and d < T for d in any_job_dates.get(cu, [])))
            rates.append((ret, len(custs)))
        rho = sum(r for r, _ in rates) / max(1, sum(n for _, n in rates))
        win = (T - timedelta(days=90), T - timedelta(days=1))
        ret_jobs = [ju for ju in first if cls[ju] == "A" and win[0] <= first[ju] <= win[1]]
        ret_custs = {jobs[ju].get("company_uuid") for ju in ret_jobs}
        h_ret = sum(sum(hours[ju].values()) for ju in ret_jobs) / max(1, len(ret_custs))
        out["A"] = len(due(M)) * rho * h_ret
        out["A_in"] = (len(due(M)), rho, h_ret)
        # B
        b = 0.0
        for ch in ue.CHANNELS:
            sp = spend[ch]
            pace_days = [T - timedelta(days=i) for i in range(1, 29)]
            if not all(d in sp for d in pace_days[:7]):
                out["B_note"] = f"no {ch} spend data before {T}"
                b = None
                break
            pace = sum(sp.get(d, 0) for d in pace_days) / 28
            m_spend = pace * ((mend(M) - mstart(M)).days + 1)
            if actual_spend:
                m_spend = sum(v for d, v in sp.items() if mstart(M) <= d <= mend(M))
            out[f"spend_{ch}"] = m_spend
            w0 = T - timedelta(days=56)
            n_leads = sum(1 for e in eps if e["channel"] == ch and w0 <= e["start"] < T)
            adj_spend = sum(sp.get(w0 + timedelta(days=i), 0) * season(ch, w0 + timedelta(days=i)) for i in range(56))
            if not n_leads or not adj_spend:
                out["B_note"] = f"no {ch} leads before {T}"
                b = None
                break
            leads_m = m_spend * (n_leads / adj_spend) * season(ch, mstart(M))
            mat = [e for e in eps if e["channel"] == ch and T - timedelta(days=86) <= e["start"] < T - timedelta(days=30)]
            booked = [e for e in mat if e["booked"]]
            tp = len(booked) / max(1, len(mat))
            hb = 0.0
            for e in booked:
                for cu in e["companies"]:
                    for _, _, ju, _ in jobs_by_co.get(cu, []):
                        if ju in first and e["start"] - timedelta(days=1) <= first[ju] <= e["start"] + timedelta(days=30):
                            hb += sum(hours[ju].values())
            h_new = hb / max(1, len(booked))
            b += leads_m * tp * h_new
        out["B"] = b
        # C, D: average of the last 3 complete months
        for k in ("C", "D"):
            out[k] = sum(actual(wr.add_months(mstart(T), -i), mend(wr.add_months(mstart(T), -i)), k)
                         for i in (1, 2, 3)) / 3
        return out

    last_full = wr.add_months(mstart(today), -1)
    targets = [wr.add_months(last_full, -i) for i in range(MONTHS_BACK - 1, -1, -1)]
    print("\nACCURACY CHECK: forecast vs actual tech job hours (Max Horvath excluded)\n")
    print(f"{'Month':9}{'Ahead':>6}{'A fc/act':>15}{'B fc/act':>15}{'C fc/act':>15}{'D fc/act':>15}"
          f"{'TOTAL fc':>10}{'ACTUAL':>8}{'ERROR':>8}")
    errs = defaultdict(list)
    for M in targets:
        act = {k: actual(M, mend(M), k) for k in "ABCD"}
        tot_a = sum(act.values())
        for h in (1, 2, 3):
            T = wr.add_months(M, -h)
            f = forecast(M, T)
            if f.get("B") is None:
                print(f"{M:%b %Y}  {h:>4}   n/a ({f.get('B_note')})")
                continue
            tot_f = f["A"] + f["B"] + f["C"] + f["D"]
            err = (tot_f - tot_a) / tot_a if tot_a else 0
            errs[h].append(abs(err))
            cell = lambda k: f"{f[k]:>6.0f}/{act[k]:<6.0f}"
            print(f"{M:%b %Y}  {h:>4}  {cell('A'):>14} {cell('B'):>14} {cell('C'):>14} {cell('D'):>14}"
                  f"{tot_f:>10.0f}{tot_a:>8.0f}{err:>8.0%}")
    print("\nAverage size of error by how far ahead:")
    for h in (1, 2, 3):
        if errs[h]:
            print(f"  {h} month(s) ahead: {sum(errs[h]) / len(errs[h]):.0%}  ({len(errs[h])} months)")

    print("\nDETAIL (1 month ahead): what the forecast assumed vs what happened")
    print(f"{'Month':9}{'Due':>6}{'Ret rate':>9}{'h/ret cust':>11}{'Act ret custs':>14}"
          f"{'FB spend fc/act':>18}{'G spend fc/act':>17}{'B fc (act spend)':>18}{'B act':>7}")
    for M in targets:
        T = wr.add_months(M, -1)
        f = forecast(M, T)
        if f.get("B") is None:
            continue
        g = forecast(M, T, actual_spend=True)
        n, rho, h_ret = f["A_in"]
        act_ret = {jobs[ju].get("company_uuid") for ju, by in hours.items() if cls[ju] == "A"
                   and any(mstart(M) <= d <= mend(M) for d in by)}
        act_sp = {ch: sum(v for d, v in spend[ch].items() if mstart(M) <= d <= mend(M)) for ch in ue.CHANNELS}
        print(f"{M:%b %Y}{n:>6}{rho:>9.0%}{h_ret:>11.1f}{len(act_ret):>14}"
              f"{f['spend_Facebook']:>9.0f}/{act_sp['Facebook']:<8.0f}{f['spend_Google']:>8.0f}/{act_sp['Google']:<8.0f}"
              f"{g['B']:>18.0f}{actual(M, mend(M), 'B'):>7.0f}")


if __name__ == "__main__":
    main()
