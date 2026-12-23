"""
Tech capacity forecast: shared by unit_economics.py (the sheet) and backtest_capacity.py (accuracy check).

Demand (tech job hours in a month, as scheduled in ServiceM8, all techs incl. Max Horvath's jobs,
leave jobs excluded) = A + B + C + D
  A Returning customers  = average monthly returning-customer hours, last 3 full months
                            (returning = the customer had a completed job 6+ months before)
  B New from ads          = per channel: leads from the spend curve (leads = a x spend^b, fitted on
                            past full months) x throughput (booked / leads) x hours per booked lead
                            within 30 days
  C Follow-ups            = fixup / service call / warranty hours, average of the last 3 full months
  D Other                 = everything else (referrals, commercial, organic), average of last 3 months
Forecast booked hours = demand x drive factor (booked hours incl. drive gaps / pure job hours, last
90 days), so it compares like-for-like with capacity.

Capacity = sum over current techs (Max Horvath counted as a full-time tech, trainees x 0.7) of
           8h x working days (Mon-Fri, minus QLD + ServiceM8 public holidays) minus their leave
           (ServiceM8 staff-annual-leave availability + "rostered day off" / "annual leave" jobs).
"""
import math
from collections import defaultdict
from datetime import date, datetime, timedelta

import unit_economics as ue

wr = ue.wr
HOURS_PER_DAY = 8.0
RETURN_GAP_DAYS = 180
LEAVE_WORDS = ("rostered day off", "annual leave", "no book")
FOLLOWUP_WORDS = ("fixup", "fix up", "fix-up", "service call", "warranty")
CURVE_MIN_SPEND = 1000            # months below this aren't used to fit the spend curve
CURVE_START = date(2026, 1, 1)


def mstart(d):
    return d.replace(day=1)


def mend(d):
    return wr.add_months(mstart(d), 1) - timedelta(days=1)


def _text(j):
    return f"{j.get('job_description') or ''} {j.get('work_done_description') or ''}".lower()


def is_leave_job(j):
    return any(w in _text(j) for w in LEAVE_WORDS)


def staff_uuids(sm8):
    out = {}
    for st in sm8["staff"]:
        out.setdefault(ue.norm_name(wr.staff_name(st)), st.get("uuid"))
    return out


def tech_uuids(sm8, include_owners):
    uuid_of = staff_uuids(sm8)
    techs = set()
    for group, _, _, names in ue.STAFF:
        if group.startswith("Tech"):
            techs |= {uuid_of[ue.norm_name(n)] for n in names if ue.norm_name(n) in uuid_of}
    owners = {uuid_of[ue.norm_name(n)] for n in ue.OWNER_TECHS if ue.norm_name(n) in uuid_of}
    return techs | owners if include_owners else techs - owners


class Model:
    def __init__(self, sm8, eps, jobs_by_co, spend):
        self.sm8, self.jobs_by_co, self.spend = sm8, jobs_by_co, spend
        self.eps = [e for e in eps if e["channel"] in ue.CHANNELS]
        self.jobs = {j["uuid"]: j for j in sm8["job"] if j.get("uuid")}
        techs = tech_uuids(sm8, include_owners=True)
        self.hours = defaultdict(lambda: defaultdict(float))     # job -> date -> hours
        self.first = {}
        for a in sm8["jobactivity"]:
            if not wr.is_active(a) or a.get("staff_uuid") not in techs:
                continue
            j = self.jobs.get(a.get("job_uuid"))
            if not j or is_leave_job(j):
                continue
            s, e = wr.parse_dt(a.get("start_date")), wr.parse_dt(a.get("end_date"))
            if not s or not e or e <= s:
                continue
            self.hours[j["uuid"]][s.date()] += (e - s).total_seconds() / 3600
            self.first[j["uuid"]] = min(self.first.get(j["uuid"], s.date()), s.date())
        done = defaultdict(list)
        for j in self.jobs.values():
            if (j.get("status") or "").lower() == "completed" and wr.is_active(j) \
                    and not any(w in _text(j) for w in FOLLOWUP_WORDS):
                cd = wr.parse_date(j.get("completion_date"))
                if cd and j.get("company_uuid"):
                    done[j["company_uuid"]].append(cd)
        ad_window = defaultdict(list)
        for e in self.eps:
            for cu in e["companies"]:
                ad_window[cu].append(e["start"])
        self.cls = {}
        for ju, d0 in self.first.items():
            j, cu = self.jobs[ju], self.jobs[ju].get("company_uuid")
            if any(w in _text(j) for w in FOLLOWUP_WORDS):
                self.cls[ju] = "C"
            elif cu and any(c <= d0 - timedelta(days=RETURN_GAP_DAYS) for c in done.get(cu, [])):
                self.cls[ju] = "A"
            elif cu and any(s - timedelta(days=1) <= d0 <= s + timedelta(days=30) for s in ad_window.get(cu, [])):
                self.cls[ju] = "B"
            else:
                self.cls[ju] = "D"

    # ── history ──
    def actual(self, frm, to, klass=None):
        return sum(h for ju, by in self.hours.items() if klass in (None, self.cls[ju])
                   for d, h in by.items() if frm <= d <= to)

    def monthly_points(self, ch, before):
        """[(month, spend, leads)] for full months before `before`."""
        pts, m = [], CURVE_START
        while wr.add_months(m, 1) <= mstart(before):
            sp = sum(v for d, v in self.spend[ch].items() if m <= d <= mend(m))
            n = sum(1 for e in self.eps if e["channel"] == ch and m <= e["start"] <= mend(m))
            pts.append((m, sp, n))
            m = wr.add_months(m, 1)
        return pts

    def spend_curve(self, ch, before):
        """(a, b): leads per month = a x spend^b, least squares on log-log. None if < 3 usable months."""
        pts = [(math.log(sp), math.log(n)) for _, sp, n in self.monthly_points(ch, before)
               if sp >= CURVE_MIN_SPEND and n > 0]
        if len(pts) < 3:
            return None
        mx = sum(x for x, _ in pts) / len(pts)
        my = sum(y for _, y in pts) / len(pts)
        sxx = sum((x - mx) ** 2 for x, _ in pts)
        b = sum((x - mx) * (y - my) for x, y in pts) / sxx if sxx else 1.0
        b = min(max(b, 0.2), 1.2)
        return math.exp(my - b * mx), b

    def pace(self, ch, T, M):
        """Spend for month M at the 28-day pace before T. None if there's no recent spend data."""
        sp = self.spend[ch]
        days = [T - timedelta(days=i) for i in range(1, 29)]
        if not any(d in sp for d in days[:7]):
            return None
        return sum(sp.get(d, 0) for d in days) / 28 * ((mend(M) - mstart(M)).days + 1)

    # ── forecast ──
    def forecast(self, M, T, planned=None):
        """Demand job hours for month M, using only data before T. planned = {channel: $ for month M}."""
        out = {"note": None}
        last3 = [wr.add_months(mstart(T), -i) for i in (1, 2, 3)]
        for k in ("A", "C", "D"):
            out[k] = sum(self.actual(m, mend(m), k) for m in last3) / 3
        b_total = 0.0
        for ch in ue.CHANNELS:
            m_spend = (planned or {}).get(ch)
            if m_spend is None:
                m_spend = self.pace(ch, T, M)
            curve = self.spend_curve(ch, T)
            if m_spend is None or curve is None:
                out["note"] = f"not enough {ch} history before {T}"
                out["B"] = None
                return out
            a, b = curve
            leads = a * m_spend ** b if m_spend > 0 else 0.0
            mat = [e for e in self.eps if e["channel"] == ch
                   and T - timedelta(days=86) <= e["start"] < T - timedelta(days=30)]
            booked = [e for e in mat if e["booked"]]
            tp = len(booked) / max(1, len(mat))
            hb = 0.0
            for e in booked:
                for cu in e["companies"]:
                    for _, _, ju, _ in self.jobs_by_co.get(cu, []):
                        if ju in self.first and e["start"] - timedelta(days=1) <= self.first[ju] <= e["start"] + timedelta(days=30):
                            hb += sum(self.hours[ju].values())
            b_total += leads * tp * (hb / max(1, len(booked)))
            out[f"spend_{ch}"] = m_spend
            out[f"curve_{ch}"] = curve
        out["B"] = b_total
        out["total"] = out["A"] + out["B"] + out["C"] + out["D"]
        return out

    def drive_factor(self, T, techs):
        """Booked hours incl. drive gaps / pure job hours, last 90 days, for these techs."""
        days = [T - timedelta(days=i) for i in range(1, 91)]
        acts = [a for a in self.sm8["jobactivity"] if not is_leave_job(self.jobs.get(a.get("job_uuid"), {}))]
        booked = wr.utilisation(acts, days, {u: u for u in techs})["booked"]
        pure = 0.0
        for a in acts:
            if wr.is_active(a) and a.get("staff_uuid") in techs:
                s, e = wr.parse_dt(a.get("start_date")), wr.parse_dt(a.get("end_date"))
                if s and e and e > s and days[-1] <= s.date() <= days[0]:
                    pure += (e - s).total_seconds() / 3600
        return booked / pure if pure else 1.0


# ── capacity ──
def availability(sess):
    try:
        return wr.sm8_get(sess, "availability.json")
    except Exception as e:                                                       # noqa: BLE001
        ue.warn(f"Couldn't read ServiceM8 leave (availability): {e}")
        return []


def holidays_from(avail, years):
    hols = set(ue.qld_holidays(years))
    for a in avail:
        if str(a.get("active")) == "1" and a.get("availability_type") == "public-holiday":
            s, e = wr.parse_dt(a.get("start_timestamp")), wr.parse_dt(a.get("end_timestamp"))
            if s:
                d = s.date()
                while d <= (e.date() if e else d):
                    hols.add(d)
                    d += timedelta(days=1)
    return hols


def leave_hours(avail, sm8, techs):
    """{(tech uuid, date): hours of leave}, capped at 8 a day."""
    out = defaultdict(float)

    def add(u, s, e):
        d = s.date()
        while d <= e.date():
            lo = max(s, datetime.combine(d, datetime.min.time()))
            hi = min(e, datetime.combine(d + timedelta(days=1), datetime.min.time()))
            if hi > lo:
                out[(u, d)] = min(HOURS_PER_DAY, out[(u, d)] + (hi - lo).total_seconds() / 3600)
            d += timedelta(days=1)

    for a in avail:
        if str(a.get("active")) == "1" and a.get("availability_type") == "staff-annual-leave" \
                and a.get("regarding_object_uuid") in techs:
            s, e = wr.parse_dt(a.get("start_timestamp")), wr.parse_dt(a.get("end_timestamp"))
            if s and e and e > s:
                add(a["regarding_object_uuid"], s, e)
    jobs = {j["uuid"]: j for j in sm8["job"] if j.get("uuid")}
    for a in sm8["jobactivity"]:
        if wr.is_active(a) and a.get("staff_uuid") in techs and is_leave_job(jobs.get(a.get("job_uuid"), {})):
            s, e = wr.parse_dt(a.get("start_date")), wr.parse_dt(a.get("end_date"))
            if s and e and e > s:
                add(a["staff_uuid"], s, e)
    return out


def current_techs(sm8, daily_cost, today):
    """{uuid: factor} for techs on the team now (paid in the 2 weeks before the latest pay run),
    plus Max Horvath as a full-time tech, trainees 0.7. Falls back to ServiceM8 activity if payroll
    isn't available."""
    uuid_of = staff_uuids(sm8)
    latest = max((d for v in (daily_cost or {}).values() for d in v), default=None)
    recent = {a.get("staff_uuid") for a in sm8["jobactivity"] if wr.is_active(a)
              and (wr.parse_dt(a.get("start_date")) or datetime.min).date() >= today - timedelta(days=14)}
    out = {}
    for group, _, xero_names, sm8_names in ue.STAFF:
        if not group.startswith("Tech"):
            continue
        u = next((uuid_of[ue.norm_name(n)] for n in sm8_names if ue.norm_name(n) in uuid_of), None)
        if not u:
            continue
        if daily_cost is not None:
            paid = [d for n in xero_names for d in daily_cost.get(ue.norm_name(n), {})]
            if not paid or (latest and max(paid) < latest - timedelta(days=14)):
                continue
        elif u not in recent:
            continue
        out[u] = ue.TRAINEE_FACTOR if group == "Tech: unqualified" else 1.0
    for n in ue.OWNER_TECHS:                            # Max Horvath: counted as a full-time tech
        if ue.norm_name(n) in uuid_of:
            out[uuid_of[ue.norm_name(n)]] = 1.0
    return out


def capacity(techs, days, hols, leave):
    """Capacity hours over `days` for {uuid: factor}."""
    return sum(f * max(0.0, HOURS_PER_DAY - leave.get((u, d), 0.0))
               for u, f in techs.items() for d in days if d.weekday() < 5 and d not in hols)


def working_days(frm, to, hols):
    out, d = [], frm
    while d <= to:
        if d.weekday() < 5 and d not in hols:
            out.append(d)
        d += timedelta(days=1)
    return out
