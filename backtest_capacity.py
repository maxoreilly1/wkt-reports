"""
Accuracy check for the 3-month tech demand forecast. READ-ONLY: changes nothing, writes nothing.

    cd ~/wkt-reports && ~/venv/bin/python backtest_capacity.py

For each of the last 6 complete months, forecasts that month's tech job hours as if it were 1, 2 and 3
months earlier (only data from before then), and compares with the hours actually booked. Uses the
same model as the sheet (capacity_forecast.py). Judged on the TOTAL, two ways: spend at the pace it was
going at the time, and the spend that actually happened.
"""
import os
import sys
from collections import defaultdict
from datetime import date

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import unit_economics as ue          # noqa: E402
import capacity_forecast as cf       # noqa: E402
wr = ue.wr

MONTHS_BACK = 6


def main():
    today = date.today()
    gc = ue.gclient()
    sm8 = wr.fetch_sm8()
    leads = wr.fetch_leads(today)
    jobs_by_co = wr.booked_jobs_by_company(sm8["job"], sm8["jobactivity"])
    eps = wr.attach_bookings(wr.build_episodes(leads), wr.contact_index(sm8), jobs_by_co)
    spend = {"Facebook": ue.meta_spend(cf.CURVE_START, today) or {},
             "Google": ue.google_spend(gc, cf.CURVE_START, today) or {}}
    model = cf.Model(sm8, eps, jobs_by_co, spend)

    last_full = wr.add_months(cf.mstart(today), -1)
    targets = [wr.add_months(last_full, -i) for i in range(MONTHS_BACK - 1, -1, -1)]
    print("\nACCURACY CHECK: forecast vs actual tech job hours (Max Horvath's jobs included)\n")
    print(f"{'Month':9}{'Ahead':>6}{'A fc/act':>14}{'B fc/act':>14}{'C fc/act':>12}{'D fc/act':>14}"
          f"{'TOTAL fc':>10}{'(act spend)':>12}{'ACTUAL':>8}{'ERR':>6}{'ERR act sp':>11}")
    errs, errs2 = defaultdict(list), defaultdict(list)
    for M in targets:
        act = {k: model.actual(M, cf.mend(M), k) for k in "ABCD"}
        tot_a = sum(act.values())
        for h in (1, 2, 3):
            T = wr.add_months(M, -h)
            f = model.forecast(M, T)
            if f.get("B") is None:
                print(f"{M:%b %Y}  {h:>4}   n/a ({f['note']})")
                continue
            real = {ch: sum(v for d, v in spend[ch].items() if M <= d <= cf.mend(M)) for ch in ue.CHANNELS}
            g = model.forecast(M, T, planned=real)
            e1 = (f["total"] - tot_a) / tot_a if tot_a else 0
            e2 = (g["total"] - tot_a) / tot_a if tot_a else 0
            errs[h].append(abs(e1))
            errs2[h].append(abs(e2))
            cell = lambda k, w: f"{f[k]:>5.0f}/{act[k]:<5.0f}".rjust(w)
            print(f"{M:%b %Y}  {h:>4}{cell('A', 14)}{cell('B', 14)}{cell('C', 12)}{cell('D', 14)}"
                  f"{f['total']:>10.0f}{g['total']:>12.0f}{tot_a:>8.0f}{e1:>6.0%}{e2:>11.0%}")
    print("\nAverage size of error on the TOTAL (spend at current pace | spend that actually happened):")
    for h in (1, 2, 3):
        if errs[h]:
            print(f"  {h} month(s) ahead: {sum(errs[h]) / len(errs[h]):.0%} | "
                  f"{sum(errs2[h]) / len(errs2[h]):.0%}  ({len(errs[h])} months)")
    print("\nSPEND CURVES (all full months to date): leads per month = a x spend^b")
    for ch in ue.CHANNELS:
        c = model.spend_curve(ch, cf.mstart(today))
        if c:
            a, b = c
            pts = ", ".join(f"${s / 1000:.0f}k->{a * s ** b:.0f}" for s in (5000, 10000, 20000, 30000))
            print(f"  {ch}: b = {b:.2f} (1.0 = no saturation). Leads at {pts}")


if __name__ == "__main__":
    main()
