"""
Pre-Degree Timetable Generator
==============================
Reads the filled-in timetable_data_template.xlsx, builds an optimisation model
with Google OR-Tools CP-SAT, and writes a results workbook with:
  - Summary (status, rule scores, warnings)
  - Master Schedule (one row per scheduled session)
  - Group / Teacher / Room timetables (weekly grids)
  - Teacher Load and Room Utilisation

Usage:
    pip install ortools pandas openpyxl
    python timetable_solver.py timetable_data_template.xlsx -o timetable_results.xlsx --time-limit 60

Edit the template (add teachers, courses, rules, change weights or switch
soft rules on/off) and re-run: the timetable is rebuilt from the data.
"""
from __future__ import annotations

import argparse
import datetime as dt
import sys
from collections import defaultdict
from dataclasses import dataclass, field

import pandas as pd
from ortools.sat.python import cp_model
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ----------------------------------------------------------------------------
# Data loading
# ----------------------------------------------------------------------------


def to_minutes(v) -> int:
    if isinstance(v, (dt.time, dt.datetime)):
        return v.hour * 60 + v.minute
    if isinstance(v, (int, float)) and not pd.isna(v):  # Excel fraction of a day
        return int(round(float(v) * 24 * 60))
    h, m = str(v).strip().split(":")[:2]
    return int(h) * 60 + int(m)


def fmt(mins: int) -> str:
    return f"{mins // 60:02d}:{mins % 60:02d}"


def read_sheet(path: str, name: str) -> pd.DataFrame:
    # Row 1 = headers, row 2 = explanation row (skipped)
    df = pd.read_excel(path, sheet_name=name, skiprows=[1], dtype=object)
    df = df.dropna(how="all")
    first = df.columns[0]
    df = df[df[first].notna() & (df[first].astype(str).str.strip() != "")]
    return df.reset_index(drop=True)


def split_ids(v) -> list[str]:
    """'A + B' or 'A, B' -> ['A', 'B'] (combined groups, co-teachers, multi-type rooms)."""
    return [x.strip() for x in str(v).replace(",", "+").split("+") if x.strip()]


def s(v) -> str:
    return "" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v).strip()


def num(v, default=0.0) -> float:
    try:
        return default if v is None or pd.isna(v) else float(v)
    except (TypeError, ValueError):
        return default


@dataclass
class Slot:
    id: str
    day: str
    day_idx: int
    pos: int  # position within the day (0-based, chronological, non-break only)
    start: int
    end: int
    allowed: frozenset = frozenset()  # allowed session types (lower-case); empty = all

    def allows(self, stype: str) -> bool:
        return not self.allowed or stype.lower() in self.allowed

    @property
    def hours(self) -> float:
        return (self.end - self.start) / 60


@dataclass
class Session:
    sid: int
    row: int  # Courses row index
    n: int  # occurrence number within the week
    course: str
    name: str
    stype: str
    group: str  # display, e.g. "TECH2 + EFY"
    teacher: str  # display ids, e.g. "T01 + T02"
    duration: int
    room_type: str
    groups: list = field(default_factory=list)
    teachers: list = field(default_factory=list)
    candidates: list = field(default_factory=list)  # (start_pos_index_in_day_slots, day, room_id, var)


@dataclass
class Data:
    teachers: dict
    rooms: dict
    groups: dict
    slots_by_day: dict  # day -> list[Slot] (non-break, chronological)
    days: list
    unavailable: dict  # teacher -> set(slot_id)
    preferred: dict
    avoid: dict
    sessions: list
    rules: dict  # rule_id -> (type, weight, active, text)
    warnings: list


def load(path: str) -> Data:
    warnings: list[str] = []

    t = read_sheet(path, "Teachers")
    teachers = {
        s(r["Teacher ID"]): {
            "name": s(r["Full Name"]) or s(r["Teacher ID"]),
            "max_week": num(r["Max Teaching Hours / Week"], 999),
            "max_day": num(r["Max Hours / Day"], 999),
            # work-pattern fields (all optional columns)
            "max_days": int(num(r.get("Max Working Days / Week"), 0)) or None,
            "days_off_raw": s(r.get("Days Off (never)", "")),
            "pref_days_raw": s(r.get("Preferred Days", "")),
            "priority": num(r.get("Priority (1-5)"), 3) or 3,
        }
        for _, r in t.iterrows()
    }

    rm = read_sheet(path, "Rooms")
    rooms = {
        s(r["Room ID"]): {
            "name": s(r["Room Name"]) or s(r["Room ID"]),
            "capacity": num(r["Capacity"], 0),
            "type": s(r["Room Type"]),
            "types": {x.lower() for x in split_ids(s(r["Room Type"]))},
        }
        for _, r in rm.iterrows()
    }

    g = read_sheet(path, "Groups")
    groups = {
        s(r["Group ID"]): {
            "name": s(r["Group Name"]) or s(r["Group ID"]),
            "size": num(r["Number of Students"], 0),
            "parents": split_ids(s(r["Parent Group ID"])),
        }
        for _, r in g.iterrows()
    }
    for gid, info in groups.items():
        bad = [p for p in info["parents"] if p not in groups]
        for p in bad:
            warnings.append(f"Group {gid}: parent {p} not found; ignored.")
        info["parents"] = [p for p in info["parents"] if p in groups]
        info["parent"] = " + ".join(info["parents"])

    ts = read_sheet(path, "TimeSlots")
    days: list[str] = []
    raw = defaultdict(list)
    for _, r in ts.iterrows():
        day = s(r["Day"])
        if day not in days:
            days.append(day)
        if s(r["Break (no classes)"]).lower() == "yes":
            continue
        allowed = frozenset(x.lower() for x in split_ids(s(r.get("Allowed Session Types", ""))))
        raw[day].append((to_minutes(r["Start"]), to_minutes(r["End"]), s(r["Slot ID"]), allowed))
    slots_by_day = {}
    for di, day in enumerate(days):
        lst = sorted(raw[day], key=lambda x: (x[0], x[1]))
        slots_by_day[day] = [Slot(sid, day, di, p, a, b, al) for p, (a, b, sid, al) in enumerate(lst)]

    def to_days(raw, who):
        out = []
        for x in split_ids(raw):
            hit = [dd for dd in days if dd.lower().startswith(x.lower()[:3])]
            if hit:
                out.append(hit[0])
            else:
                warnings.append(f"Teacher {who}: day '{x}' not recognised; ignored.")
        return out

    for tid_, info in teachers.items():
        info["days_off"] = to_days(info["days_off_raw"], tid_)
        info["pref_days"] = to_days(info["pref_days_raw"], tid_)

    av = read_sheet(path, "Availability")
    unavailable, preferred, avoid = defaultdict(set), defaultdict(set), defaultdict(set)
    for tid_, info in teachers.items():
        for dd in info["days_off"]:
            unavailable[tid_] |= {sl.id for sl in slots_by_day[dd]}
    target = {"unavailable": unavailable, "preferred": preferred, "avoid": avoid}
    for _, r in av.iterrows():
        tid, day, status = s(r["Teacher ID"]), s(r["Day"]), s(r["Status"]).lower()
        if tid not in teachers:
            warnings.append(f"Availability: teacher {tid} not in Teachers sheet; ignored.")
            continue
        if status not in target:
            continue
        a, b = to_minutes(r["Start"]), to_minutes(r["End"])
        for sl in slots_by_day.get(day, []):
            if sl.start < b and sl.end > a:
                target[status][tid].add(sl.id)

    ru = read_sheet(path, "Rules")
    rules = {
        s(r["Rule ID"]): (
            s(r["Type"]),
            num(r["Weight (soft only)"], 1),
            s(r["Active"]).lower() != "no",
            s(r["Rule"]),
        )
        for _, r in ru.iterrows()
    }

    c = read_sheet(path, "Courses")
    sessions: list[Session] = []
    for i, r in c.iterrows():
        tids, gids = split_ids(s(r["Teacher ID"])), split_ids(s(r["Group ID"]))
        label = f"Courses row {i + 3} ({s(r['Course Code'])} {s(r['Session Type'])} {s(r['Group ID'])})"
        miss = [x for x in tids if x not in teachers]
        if miss or not tids:
            warnings.append(f"{label}: teacher {', '.join(miss) or '(blank)'} not found; row skipped.")
            continue
        miss = [x for x in gids if x not in groups]
        if miss or not gids:
            warnings.append(f"{label}: group {', '.join(miss) or '(blank)'} not found; row skipped.")
            continue
        for n in range(int(num(r["Sessions / Week"], 1))):
            sessions.append(
                Session(
                    sid=len(sessions),
                    row=i,
                    n=n,
                    course=s(r["Course Code"]),
                    name=s(r["Course Name"]),
                    stype=s(r["Session Type"]),
                    group=" + ".join(gids),
                    teacher=" + ".join(tids),
                    groups=gids,
                    teachers=tids,
                    duration=max(1, int(num(r["Duration (slots)"], 1))),
                    room_type=s(r["Required Room Type"]),
                )
            )

    return Data(teachers, rooms, groups, slots_by_day, days, unavailable, preferred, avoid,
                sessions, rules, warnings)


# ----------------------------------------------------------------------------
# Model
# ----------------------------------------------------------------------------


def ancestors(groups: dict, gid: str) -> list[str]:
    """All groups that contain gid's students (follows multiple parents)."""
    out, stack = [], list(groups[gid]["parents"])
    while stack:
        p = stack.pop()
        if p in out or p == gid:
            continue
        out.append(p)
        stack.extend(groups[p]["parents"])
    return out


def tnames(d, se) -> str:
    return " + ".join(d.teachers[t]["name"] for t in se.teachers)


def gsize(d, se) -> float:
    return sum(d.groups[g]["size"] for g in se.groups)


def soft(d: Data, rule_id: str) -> float:
    r = d.rules.get(rule_id)
    return r[1] if r and r[2] and r[0].lower() == "soft" else 0.0


def build_and_solve(d: Data, time_limit: float):
    m = cp_model.CpModel()
    problems: list[str] = []

    # covers[(day, pos)] -> list of (session, room, var)
    covers = defaultdict(list)

    for se in d.sessions:
        size = gsize(d, se)
        want = {x.lower() for x in split_ids(se.room_type)}
        rooms_ok = [
            rid for rid, ri in d.rooms.items()
            if (not want or want & ri["types"]) and ri["capacity"] >= size
        ]
        if not rooms_ok:
            problems.append(
                f"{se.course} {se.stype} for {se.group}: no room of type '{se.room_type}' "
                f"with capacity >= {size:g}."
            )
            continue
        for day in d.days:
            sl = d.slots_by_day[day]
            for p in range(len(sl) - se.duration + 1):
                block = sl[p:p + se.duration]
                # must be back-to-back (no break inside) and allowed for this session type
                if any(block[k].end != block[k + 1].start for k in range(len(block) - 1)):
                    continue
                if not all(b.allows(se.stype) for b in block):
                    continue
                if any(b.id in d.unavailable[t] for b in block for t in se.teachers):
                    continue
                for rid in rooms_ok:
                    v = m.NewBoolVar(f"s{se.sid}_{day}_{p}_{rid}")
                    se.candidates.append((p, day, rid, v))
                    for b in block:
                        covers[(day, b.pos)].append((se, rid, v))
        if not se.candidates:
            problems.append(
                f"{se.course} {se.stype} for {se.group} (teacher {se.teacher}): no "
                f"{se.duration}-slot block allowed for '{se.stype}' fits the teacher's availability."
            )
            continue
        m.AddExactlyOne(v for *_, v in se.candidates)

    # weekly hours pre-check (shortest possible placement of each session)
    need = defaultdict(float)
    for se in d.sessions:
        if se.candidates:
            h = min(sum(d.slots_by_day[dd][p + k].hours for k in range(se.duration))
                    for p, dd, _, _ in se.candidates)
            for t in se.teachers:
                need[t] += h
    for tid, h in need.items():
        if h > d.teachers[tid]["max_week"] + 1e-9:
            problems.append(
                f"Teacher {tid} ({d.teachers[tid]['name']}) needs at least {h:g} h/week "
                f"but Max Teaching Hours / Week is {d.teachers[tid]['max_week']:g}."
            )

    for tid, h in need.items():
        info = d.teachers[tid]
        if info["max_days"] and h > info["max_days"] * info["max_day"] + 1e-9:
            problems.append(
                f"Teacher {tid} ({info['name']}) needs at least {h:g} h/week but can only work "
                f"{info['max_days']} days x {info['max_day']:g} h/day = {info['max_days'] * info['max_day']:g} h. "
                f"Raise Max Working Days or Max Hours / Day."
            )

    if problems:
        return None, problems

    def uniq(vs):
        seen, out = set(), []
        for v in vs:
            if v.Index() not in seen:
                seen.add(v.Index())
                out.append(v)
        return out

    # --- hard constraints ---
    group_scope = {g: [g] + ancestors(d.groups, g) for g in d.groups}
    for (day, pos), items in covers.items():
        by_teacher, by_room, by_group = defaultdict(list), defaultdict(list), defaultdict(list)
        for se, rid, v in items:
            for t in se.teachers:
                by_teacher[t].append(v)
            by_room[rid].append(v)
            for g in se.groups:
                by_group[g].append(v)
        for vs in list(by_teacher.values()) + list(by_room.values()):
            if len(vs) > 1:
                m.AddAtMostOne(vs)
        for g, scope in group_scope.items():
            vs = uniq([v for gg in scope for v in by_group.get(gg, [])])
            if len(vs) > 1:
                m.AddAtMostOne(vs)

    # teacher max hours/day and /week
    for tid, info in d.teachers.items():
        week_terms = []
        for day in d.days:
            terms = []
            for pos in range(len(d.slots_by_day[day])):
                mins = int(round(d.slots_by_day[day][pos].hours * 60))
                terms += [mins * v for se, _, v in covers.get((day, pos), []) if tid in se.teachers]
            if terms:
                m.Add(sum(terms) <= int(info["max_day"] * 60))
                week_terms += terms
        if week_terms:
            m.Add(sum(week_terms) <= int(info["max_week"] * 60))

    # --- helpers: day indicator and start ordinal per session ---
    day_ind = {}
    start_ord = {}
    for se in d.sessions:
        for day in d.days:
            day_ind[(se.sid, day)] = sum(v for p, dd, _, v in se.candidates if dd == day)
        start_ord[se.sid] = sum((d.days.index(dd) * 100 + p) * v for p, dd, _, v in se.candidates)

    objective = []
    score_terms: dict[str, list] = defaultdict(list)

    def in_scope(se, scope):
        return any(g in scope for g in se.groups)

    # S1: tutorial after its lecture (first lecture of same course for the same students)
    w = soft(d, "S1")
    if w:
        for tu in d.sessions:
            if tu.stype.lower() != "tutorial":
                continue
            scope = set()
            for g in tu.groups:
                scope |= set(group_scope[g])
            lects = [x for x in d.sessions if x.course == tu.course and x.stype.lower() == "lecture"
                     and in_scope(x, scope)]
            if not lects:
                continue
            first = m.NewIntVar(0, 100 * len(d.days), f"firstlec_{tu.sid}")
            m.AddMinEquality(first, [start_ord[x.sid] for x in lects])
            viol = m.NewBoolVar(f"S1_{tu.sid}")
            m.Add(start_ord[tu.sid] >= first + 1).OnlyEnforceIf(viol.Not())
            objective.append(int(w * 10) * viol)
            score_terms["S1"].append(viol)

    # S2: avoid the last slot of the day that this session type may use
    w = soft(d, "S2")
    if w:
        for se in d.sessions:
            for p, day, _, v in se.candidates:
                sl = d.slots_by_day[day]
                last = max(i for i, x in enumerate(sl) if x.allows(se.stype))
                if p + se.duration - 1 == last:
                    objective.append(int(w * 10) * v)
                    score_terms["S2"].append(v)

    # S3: spread sessions of the same course row across different days
    w = soft(d, "S3")
    if w:
        by_row = defaultdict(list)
        for se in d.sessions:
            by_row[se.row].append(se)
        for lst in by_row.values():
            for i in range(len(lst)):
                for j in range(i + 1, len(lst)):
                    for day in d.days:
                        z = m.NewBoolVar(f"S3_{lst[i].sid}_{lst[j].sid}_{day}")
                        m.Add(z >= day_ind[(lst[i].sid, day)] + day_ind[(lst[j].sid, day)] - 1)
                        objective.append(int(w * 10) * z)
                        score_terms["S3"].append(z)

    # S4: minimise gaps in each group's day (count separate blocks of classes)
    w = soft(d, "S4")
    if w:
        for g, scope in group_scope.items():
            scope = set(scope)
            for day in d.days:
                n = len(d.slots_by_day[day])
                occ = []
                for pos in range(n):
                    vs = uniq([v for se, _, v in covers.get((day, pos), []) if in_scope(se, scope)])
                    if not vs:
                        occ.append(0)
                        continue
                    o = m.NewBoolVar(f"occ_{g}_{day}_{pos}")
                    m.Add(o == sum(vs))
                    occ.append(o)
                if not any(not isinstance(o, int) for o in occ):
                    continue
                starts = []
                for pos in range(n):
                    if isinstance(occ[pos], int):
                        continue
                    b = m.NewBoolVar(f"blk_{g}_{day}_{pos}")
                    prev = occ[pos - 1] if pos else 0
                    m.Add(b >= occ[pos] - prev)
                    starts.append(b)
                any_cls = m.NewBoolVar(f"any_{g}_{day}")
                m.AddMaxEquality(any_cls, [o for o in occ if not isinstance(o, int)])
                gaps = m.NewIntVar(0, n, f"gaps_{g}_{day}")
                m.Add(gaps >= sum(starts) - any_cls)
                objective.append(int(w * 10) * gaps)
                score_terms["S4"].append(gaps)

    # S5: teacher preferred (reward) / avoid (penalty) times
    w = soft(d, "S5")
    if w:
        for (day, pos), items in covers.items():
            sid_ = d.slots_by_day[day][pos].id
            for se, _, v in items:
                if any(sid_ in d.avoid[t] for t in se.teachers):
                    objective.append(int(w * 10) * v)
                    score_terms["S5 avoid"].append(v)
                if any(sid_ in d.preferred[t] for t in se.teachers):
                    objective.append(-int(w * 10) * v)
                    score_terms["S5 preferred"].append(v)

    # Teacher working-day indicators: works[t, day] = 1 if t teaches anything that day
    works = {}
    for tid, info in d.teachers.items():
        for day in d.days:
            vs = uniq([v for se in d.sessions if tid in se.teachers
                       for p, dd, _, v in se.candidates if dd == day])
            if not vs:
                continue
            wv = m.NewBoolVar(f"works_{tid}_{day}")
            m.AddMaxEquality(wv, vs)
            works[(tid, day)] = wv
        if info["max_days"]:
            tw = [works[(tid, day)] for day in d.days if (tid, day) in works]
            if tw:
                m.Add(sum(tw) <= info["max_days"])  # H7: max working days per week

    # S6: teach on each teacher's preferred days (penalty per session on another day, x priority)
    w = soft(d, "S6")
    if w:
        for se in d.sessions:
            for t in se.teachers:
                info = d.teachers[t]
                if not info["pref_days"]:
                    continue
                for p, day, _, v in se.candidates:
                    if day not in info["pref_days"]:
                        objective.append(int(w * 10 * info["priority"] / 3) * v)
                        score_terms["S6"].append(v)

    # S7: compact teacher weeks (fewer days on campus, x priority)
    w = soft(d, "S7")
    if w:
        for (tid, day), wv in works.items():
            objective.append(int(w * 10 * d.teachers[tid]["priority"] / 3) * wv)
            score_terms["S7"].append(wv)

    if objective:
        m.Minimize(sum(objective))

    solver = cp_model.CpSolver()
    solver.parameters.max_time_in_seconds = time_limit
    solver.parameters.num_search_workers = 8
    status = solver.Solve(m)

    result = {
        "status": solver.StatusName(status),
        "objective": solver.ObjectiveValue() if objective and status in (cp_model.OPTIMAL, cp_model.FEASIBLE) else None,
        "wall_time": solver.WallTime(),
        "scores": {},
        "assign": {},
    }
    if status in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        for k, terms in score_terms.items():
            result["scores"][k] = int(sum(solver.Value(t) for t in terms))
        for se in d.sessions:
            for p, day, rid, v in se.candidates:
                if solver.Value(v):
                    result["assign"][se.sid] = (day, p, rid)
    else:
        problems.append(
            "No timetable satisfies all hard rules. Typical causes: too few rooms of a type, "
            "teachers with too little availability, or daily hour limits that are too tight."
        )
    return result, problems


# ----------------------------------------------------------------------------
# Output
# ----------------------------------------------------------------------------

HEAD_FILL = PatternFill("solid", fgColor="1F4E78")
HEAD_FONT = Font(bold=True, color="FFFFFF")
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
TYPE_FILL = {
    "lecture": PatternFill("solid", fgColor="DDEBF7"),
    "tutorial": PatternFill("solid", fgColor="E2EFDA"),
    "study session": PatternFill("solid", fgColor="FFF2CC"),
}
WRAP = Alignment(wrap_text=True, vertical="center", horizontal="center")


def header(ws, row, values, col=1):
    for i, v in enumerate(values):
        c = ws.cell(row=row, column=col + i, value=v)
        c.fill, c.font, c.border, c.alignment = HEAD_FILL, HEAD_FONT, BORDER, WRAP


def time_rows(d: Data):
    """Union of slot times over all days, chronological: [(start, end)]."""
    return sorted({(sl.start, sl.end) for day in d.days for sl in d.slots_by_day[day]})


def write_grid(ws, start_row, title, d: Data, cells: dict) -> int:
    """cells[(day, pos)] -> (text, stype). Returns next free row."""
    ws.cell(row=start_row, column=1, value=title).font = TITLE_FONT
    r = start_row + 1
    header(ws, r, ["Time"] + d.days)
    rows = time_rows(d)
    pos_of = {(day, sl.start, sl.end): sl.pos for day in d.days for sl in d.slots_by_day[day]}
    for i, (a, b) in enumerate(rows):
        tc = ws.cell(row=r + 1 + i, column=1, value=f"{fmt(a)}-{fmt(b)}")
        tc.border, tc.font, tc.alignment = BORDER, Font(bold=True), WRAP
        for di, day in enumerate(d.days):
            c = ws.cell(row=r + 1 + i, column=2 + di)
            c.border, c.alignment = BORDER, WRAP
            pos = pos_of.get((day, a, b))
            if pos is None:
                c.fill = PatternFill("solid", fgColor="F2F2F2")
                continue
            if (day, pos) in cells:
                text, stype = cells[(day, pos)]
                c.value = text
                c.fill = TYPE_FILL.get(stype.lower(), PatternFill())
        ws.row_dimensions[r + 1 + i].height = 48
    return r + len(rows) + 3


def write_results(d: Data, result, problems, out: str):
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 90
    ws["A1"] = "Timetable Generation Summary"
    ws["A1"].font = Font(bold=True, size=16, color="1F4E78")
    rows = [
        ("Generated at", dt.datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("Solver status", result["status"] if result else "NOT RUN (input problems)"),
        ("Sessions to schedule", len(d.sessions)),
        ("Sessions scheduled", len(result["assign"]) if result else 0),
        ("Penalty score (lower is better)", result["objective"] if result else ""),
        ("Solve time (s)", round(result["wall_time"], 2) if result else ""),
    ]
    r = 3
    for k, v in rows:
        ws.cell(row=r, column=1, value=k).font = Font(bold=True)
        ws.cell(row=r, column=2, value=v)
        r += 1

    r += 1
    ws.cell(row=r, column=1, value="Soft rules").font = TITLE_FONT
    r += 1
    header(ws, r, ["Rule", "Result"])
    labels = {
        "S1": "tutorials scheduled before their lecture",
        "S2": "sessions in the last slot of a day",
        "S3": "same-course sessions on the same day (pairs)",
        "S4": "gaps in group days",
        "S5 avoid": "session-hours in teachers' Avoid times",
        "S5 preferred": "session-hours in teachers' Preferred times",
        "S6": "teacher sessions outside their preferred days",
        "S7": "teacher working days in total",
    }
    for rid, (typ, wgt, active, text) in d.rules.items():
        if typ.lower() != "soft":
            continue
        r += 1
        ws.cell(row=r, column=1, value=f"{rid} (weight {wgt:g}{'' if active else ', OFF'})")
        keys = [k for k in labels if k.split()[0] == rid]
        parts = [f"{result['scores'].get(k, 0)} {labels[k]}" for k in keys] if result and result["scores"] else []
        ws.cell(row=r, column=2, value=(text + ": " + "; ".join(parts)) if parts else text)

    if problems or d.warnings:
        r += 2
        ws.cell(row=r, column=1, value="Problems and warnings").font = Font(bold=True, size=13, color="C00000")
        for p in problems + d.warnings:
            r += 1
            c = ws.cell(row=r, column=2, value=p)
            c.alignment = Alignment(wrap_text=True)

    if result and result["assign"]:
        # Master schedule
        ms = wb.create_sheet("Master Schedule")
        cols = ["Day", "Start", "End", "Course", "Course Name", "Session Type", "Group", "Teacher",
                "Room", "Students", "Room Capacity"]
        header(ms, 1, cols)
        recs = []
        for se in d.sessions:
            day, p, rid = result["assign"][se.sid]
            sl = d.slots_by_day[day]
            recs.append((d.days.index(day), p, [
                day, fmt(sl[p].start), fmt(sl[p + se.duration - 1].end), se.course, se.name, se.stype,
                se.group, tnames(d, se), d.rooms[rid]["name"],
                gsize(d, se), d.rooms[rid]["capacity"],
            ]))
        for i, (_, _, vals) in enumerate(sorted(recs, key=lambda x: (x[0], x[1]))):
            for j, v in enumerate(vals):
                c = ms.cell(row=2 + i, column=1 + j, value=v)
                c.border = BORDER
        for j, wdt in enumerate([12, 8, 8, 11, 22, 14, 8, 22, 16, 10, 13]):
            ms.column_dimensions[get_column_letter(j + 1)].width = wdt
        ms.freeze_panes = "A2"
        ms.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{1 + len(recs)}"

        def cells_for(pred, label):
            out = {}
            for se in d.sessions:
                if not pred(se):
                    continue
                day, p, rid = result["assign"][se.sid]
                for k in range(se.duration):
                    out[(day, p + k)] = (label(se, rid), se.stype)
            return out

        group_scope = {g: [g] + ancestors(d.groups, g) for g in d.groups}
        for title, keys, pred, label in [
            ("Group Timetables", list(d.groups),
             lambda key: (lambda se: any(g in group_scope[key] for g in se.groups)),
             lambda se, rid: f"{se.course} {se.stype}\n{tnames(d, se)}\n{d.rooms[rid]['name']}"),
            ("Teacher Timetables", list(d.teachers),
             lambda key: (lambda se: key in se.teachers),
             lambda se, rid: f"{se.course} {se.stype}\n{se.group}\n{d.rooms[rid]['name']}"),
            ("Room Timetables", list(d.rooms),
             lambda key: None,
             None),
        ]:
            sh = wb.create_sheet(title)
            sh.column_dimensions["A"].width = 13
            for i in range(len(d.days)):
                sh.column_dimensions[get_column_letter(2 + i)].width = 24
            row = 1
            for key in keys:
                if title == "Room Timetables":
                    cells = {}
                    for se in d.sessions:
                        day, p, rid = result["assign"][se.sid]
                        if rid != key:
                            continue
                        for k in range(se.duration):
                            cells[(day, p + k)] = (
                                f"{se.course} {se.stype}\n{se.group}\n{tnames(d, se)}", se.stype)
                    name = f"{d.rooms[key]['name']} ({key}, cap {d.rooms[key]['capacity']:g})"
                else:
                    cells = cells_for(pred(key), label)
                    name = (f"{d.groups[key]['name']} ({key}, {d.groups[key]['size']:g} students)"
                            if title.startswith("Group") else f"{d.teachers[key]['name']} ({key})")
                row = write_grid(sh, row, name, d, cells)

        # Teacher load
        tl = wb.create_sheet("Teacher Load")
        header(tl, 1, ["Teacher", "ID"] + d.days + ["Total Hours", "Max / Week", "Utilisation", "Max / Day",
                                                     "Working Days", "Max Days", "Days Off", "Preferred Days"])
        for i, (tid, info) in enumerate(d.teachers.items()):
            per_day = defaultdict(float)
            for se in d.sessions:
                if tid not in se.teachers:
                    continue
                day, p, _ = result["assign"][se.sid]
                per_day[day] += sum(d.slots_by_day[day][p + k].hours for k in range(se.duration))
            tot = sum(per_day.values())
            vals = [info["name"], tid] + [per_day.get(x, 0) for x in d.days] + [
                tot, info["max_week"], tot / info["max_week"] if info["max_week"] else 0, info["max_day"],
                len(per_day), info["max_days"] or "", ", ".join(info["days_off"]), ", ".join(info["pref_days"])]
            for j, v in enumerate(vals):
                c = tl.cell(row=2 + i, column=1 + j, value=v)
                c.border = BORDER
            tl.cell(row=2 + i, column=len(d.days) + 5).number_format = "0%"
        tl.column_dimensions["A"].width = 22
        tl.freeze_panes = "A2"

        # Room utilisation
        ru = wb.create_sheet("Room Utilisation")
        total_slots = sum(len(v) for v in d.slots_by_day.values())
        header(ru, 1, ["Room", "ID", "Type", "Capacity", "Hours Used", "Available Slots", "Utilisation"])
        for i, (rid, info) in enumerate(d.rooms.items()):
            used = sum(se.duration for se in d.sessions if result["assign"][se.sid][2] == rid)
            vals = [info["name"], rid, info["type"], info["capacity"], used, total_slots,
                    used / total_slots if total_slots else 0]
            for j, v in enumerate(vals):
                c = ru.cell(row=2 + i, column=1 + j, value=v)
                c.border = BORDER
            ru.cell(row=2 + i, column=7).number_format = "0%"
        ru.column_dimensions["A"].width = 18

    wb.save(out)


def main(argv=None):
    ap = argparse.ArgumentParser(description="Generate a timetable from the data template.")
    ap.add_argument("input", help="Filled timetable_data_template.xlsx")
    ap.add_argument("-o", "--output", default="timetable_results.xlsx")
    ap.add_argument("--time-limit", type=float, default=60, help="Solver time limit in seconds")
    a = ap.parse_args(argv)

    d = load(a.input)
    print(f"Loaded {len(d.teachers)} teachers, {len(d.rooms)} rooms, {len(d.groups)} groups, "
          f"{len(d.sessions)} sessions, {sum(len(v) for v in d.slots_by_day.values())} teaching slots.")
    result, problems = build_and_solve(d, a.time_limit)
    write_results(d, result, problems, a.output)
    print(f"Status: {result['status'] if result else 'input problems'}")
    for p in problems + d.warnings:
        print("  -", p)
    print(f"Results written to {a.output}")
    return 0 if result and result["assign"] else 1


if __name__ == "__main__":
    sys.exit(main())
