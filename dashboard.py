"""
Timetable Dashboard (Streamlit)
Run:  pip install streamlit plotly ortools pandas openpyxl
      streamlit run dashboard.py
Keep this file next to timetable_solver.py and timetable_data_template.xlsx.
"""
from __future__ import annotations

import io
import html
from pathlib import Path

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

import timetable_solver as ts

HERE = Path(__file__).parent
EXAMPLE = HERE / "timetable_data_template.xlsx"
# Sample datasets: the small template example, plus any .xlsx dropped into samples/
SAMPLES = {"Small example (template)": EXAMPLE}
SAMPLE_NAMES = {"fall2026_data.xlsx": "Fall 2026 - Pre-Degree (real schedule)"}
for f in sorted((HERE / "samples").glob("*.xlsx")):
    SAMPLES[SAMPLE_NAMES.get(f.name, f.stem.replace("_", " ").title())] = f
REQUIRED_SHEETS = {"Teachers", "Rooms", "Groups", "Courses", "TimeSlots"}

# Session-type colours (validated categorical slots 1-3) + light tints for cells
TYPE_COLOR = {"Lecture": "#257de0", "Tutorial": "#f47230", "Study Session": "#00b894"}
TYPE_TINT = {"Lecture": "#e3effc", "Tutorial": "#fde9df", "Study Session": "#dcf5ee"}
INK, INK2, GRID = "#191919", "#666666", "#e6e6e6"

st.set_page_config(page_title="Timetable Dashboard", page_icon="📅", layout="wide")
# Theme colour (blue) is set in .streamlit/config.toml next to this file

st.markdown(
    """
<style>
.block-container {padding-top: 1.6rem;}
.hero {background: linear-gradient(90deg,#1f4e78,#257de0); color:#fff; padding:18px 24px;
       border-radius:12px; margin-bottom:18px;}
.hero h1 {color:#fff; font-size:1.7rem; margin:0;}
.hero p {margin:4px 0 0; opacity:.9;}
.kpi {background:#fff; border:1px solid #e6e6e6; border-radius:12px; padding:14px 16px;}
.kpi .v {font-size:1.7rem; font-weight:700; color:#191919;}
.kpi .l {font-size:.85rem; color:#666;}
table.tt {border-collapse:separate; border-spacing:4px; width:100%; table-layout:fixed;}
table.tt th {background:#1f4e78; color:#fff; padding:8px; border-radius:6px; font-weight:600;}
table.tt td {height:66px; vertical-align:middle; text-align:center; font-size:.82rem;
             border-radius:6px; background:#f7f7f7; color:#191919; padding:4px;}
table.tt td.time {background:#fff; font-weight:600; color:#666; width:96px;}
table.tt td.brk {background:#fff; color:#aaa; font-style:italic; height:26px;}
.cell {border-left:4px solid; border-radius:6px; height:100%; display:flex; flex-direction:column;
       justify-content:center; padding:2px 6px;}
.cell b {font-size:.86rem;}
.legend span {display:inline-flex; align-items:center; margin-right:16px; color:#191919; font-size:.85rem;}
.legend i {width:12px; height:12px; border-radius:3px; margin-right:6px; display:inline-block;}
</style>
""",
    unsafe_allow_html=True,
)

st.markdown(
    '<div class="hero"><h1>📅 Pre-Degree Timetable Dashboard</h1>'
    "<p>Upload the filled data template, generate a clash-free timetable, and review it.</p></div>",
    unsafe_allow_html=True,
)

# ----------------------------------------------------------------------------
# Sidebar: input + generate
# ----------------------------------------------------------------------------
with st.sidebar:
    st.header("1. Data")
    up = st.file_uploader("Filled timetable template (.xlsx)", type=["xlsx"])
    sample = st.selectbox("...or use sample data", list(SAMPLES), disabled=up is not None,
                          index=len(SAMPLES) - 1)
    st.header("2. Settings")
    limit = st.slider("Max solve time (seconds)", 5, 300, 90, step=5)
    go_btn = st.button("⚙️ Generate timetable", type="primary", width="stretch")
    if EXAMPLE.exists():
        st.download_button("⬇️ Download blank template", EXAMPLE.read_bytes(),
                           "timetable_data_template.xlsx", width="stretch")


def run(src):
    sheets = set(pd.ExcelFile(src).sheet_names)
    missing = REQUIRED_SHEETS - sheets
    if missing:
        hint = (" This looks like a results file; upload the filled data template instead."
                if "Master Schedule" in sheets else "")
        raise ValueError(f"Not a timetable data file: missing sheet(s) {', '.join(sorted(missing))}.{hint}")
    if hasattr(src, "seek"):
        src.seek(0)
    d = ts.load(src)
    result, problems = ts.build_and_solve(d, limit)
    buf = io.BytesIO()
    ts.write_results(d, result, problems, buf)
    return d, result, problems, buf.getvalue()


if go_btn:
    src = io.BytesIO(up.getvalue()) if up else str(SAMPLES[sample])
    try:
        with st.spinner("Building the timetable..."):
            st.session_state["run"] = run(src)
    except ValueError as e:
        st.sidebar.error(str(e))

if "run" not in st.session_state:
    st.info("👈 Upload your template (or pick sample data) and click **Generate timetable**.")
    st.stop()

d, result, problems, xlsx_bytes = st.session_state["run"]
ok = bool(result and result["assign"])

# ----------------------------------------------------------------------------
# Assignment table
# ----------------------------------------------------------------------------
rows = []
if ok:
    for se in d.sessions:
        day, p, rid = result["assign"][se.sid]
        sl = d.slots_by_day[day]
        rows.append(dict(
            sid=se.sid, Day=day, day_i=d.days.index(day), pos=p, dur=se.duration,
            Start=ts.fmt(sl[p].start), End=ts.fmt(sl[p + se.duration - 1].end),
            Course=se.course, **{"Course Name": se.name, "Session Type": se.stype},
            Group=se.group, Groups=list(se.groups), TeacherID=se.teacher, Teachers=list(se.teachers),
            Teacher=ts.tnames(d, se),
            RoomID=rid, Room=d.rooms[rid]["name"],
            Hours=sum(sl[p + k].hours for k in range(se.duration)),
        ))
df = pd.DataFrame(rows)

# ----------------------------------------------------------------------------
# KPIs
# ----------------------------------------------------------------------------
n_sched = len(df)
util = 0.0
if ok:
    load = df.groupby("TeacherID")["Hours"].sum()
    util = sum(load.get(t, 0) / info["max_week"] for t, info in d.teachers.items() if info["max_week"]) / max(1, len(d.teachers))
soft_viol = sum(v for k, v in (result["scores"] if result else {}).items() if "preferred" not in k)

kpis = [
    ("Sessions scheduled", f"{n_sched} / {len(d.sessions)}"),
    ("Status", "✅ Valid" if ok else "❌ Failed"),
    ("Teachers · Rooms · Groups", f"{len(d.teachers)} · {len(d.rooms)} · {len(d.groups)}"),
    ("Avg teacher load", f"{util:.0%}"),
    ("Soft-rule issues", str(soft_viol) if ok else "-"),
]
for col, (label, val) in zip(st.columns(len(kpis)), kpis):
    col.markdown(f'<div class="kpi"><div class="v">{val}</div><div class="l">{label}</div></div>',
                 unsafe_allow_html=True)
st.write("")

for p in problems:
    st.error(p)
for w in d.warnings:
    st.warning(w)

if not ok:
    st.stop()

st.download_button("⬇️ Download full results (Excel)", xlsx_bytes, "timetable_results.xlsx",
                   type="primary")

# ----------------------------------------------------------------------------
# Tabs
# ----------------------------------------------------------------------------
tab_tt, tab_load, tab_rooms, tab_list, tab_rules = st.tabs(
    ["🗓️ Weekly timetable", "👩‍🏫 Teacher load", "🏫 Room use", "📋 Master schedule", "📏 Rules"])


def grid_html(sub: pd.DataFrame, line2: str, line3: str) -> str:
    rows = ts.time_rows(d)
    slot_at = {(day, sl.start, sl.end): sl for day in d.days for sl in d.slots_by_day[day]}
    cell = {}
    for _, r in sub.iterrows():
        for k in range(r.dur):
            sl = d.slots_by_day[r.Day][r.pos + k]
            cell[(r.Day, sl.start)] = r
    h = ['<table class="tt"><tr><th style="width:96px">Time</th>']
    h += [f"<th>{html.escape(x)}</th>" for x in d.days] + ["</tr>"]
    for i, (a, b) in enumerate(rows):
        if i and a - rows[i - 1][1] >= 30:
            h.append(f'<tr><td class="brk">{ts.fmt(rows[i-1][1])}-{ts.fmt(a)}</td>'
                     f'<td class="brk" colspan="{len(d.days)}">Break</td></tr>')
        short = (b - a) <= 30
        h.append(f'<tr><td class="time"{" style=height:40px" if short else ""}>{ts.fmt(a)}-{ts.fmt(b)}</td>')
        for day in d.days:
            sl = slot_at.get((day, a, b))
            if sl is None:
                h.append('<td style="background:#fff"></td>')
                continue
            r = cell.get((day, a))
            if r is None:
                label = "Makeup" if sl.allowed == frozenset({"makeup"}) else ""
                h.append(f'<td style="color:#999;font-style:italic">{label}</td>')
                continue
            c, t = TYPE_COLOR.get(r["Session Type"], "#999"), TYPE_TINT.get(r["Session Type"], "#eee")
            tip = html.escape(f'{r["Course Name"]} | {r["Session Type"]} | {r.Start}-{r.End} | '
                              f'{r.Teacher} | {r.Room} | {r.Group}')
            h.append(
                f'<td style="background:{t}" title="{tip}"><div class="cell" style="border-color:{c}">'
                f'<b>{html.escape(r["Course Name"])} · {html.escape(r["Session Type"])}</b>'
                f'<span>{html.escape(str(r[line2]))}</span>'
                f'<span style="color:{INK2}">{html.escape(str(r[line3]))}</span></div></td>')
        h.append("</tr>")
    h.append("</table>")
    return "".join(h)


with tab_tt:
    c1, c2 = st.columns([1, 2])
    view = c1.radio("View by", ["Group", "Teacher", "Room"], horizontal=True)
    if view == "Group":
        opts = {f"{g} · {i['name']} ({i['size']:g} students)": g for g, i in d.groups.items()}
    elif view == "Teacher":
        opts = {f"{t} · {i['name']}": t for t, i in d.teachers.items()}
    else:
        opts = {f"{r} · {i['name']} ({i['type']}, cap {i['capacity']:g})": r for r, i in d.rooms.items()}
    key = opts[c2.selectbox(view, list(opts))]
    if view == "Group":
        scope = [key] + ts.ancestors(d.groups, key)
        sub, l2, l3 = df[df.Groups.apply(lambda gs: any(g in scope for g in gs))], "Teacher", "Room"
    elif view == "Teacher":
        sub, l2, l3 = df[df.Teachers.apply(lambda x: key in x)], "Group", "Room"
    else:
        sub, l2, l3 = df[df.RoomID == key], "Group", "Teacher"
    st.markdown('<div class="legend">' + "".join(
        f'<span><i style="background:{c}"></i>{t}</span>' for t, c in TYPE_COLOR.items()) + "</div>",
        unsafe_allow_html=True)
    st.markdown(grid_html(sub, l2, l3), unsafe_allow_html=True)
    st.caption(f"{len(sub)} sessions · {sub.Hours.sum():g} hours this week. Hover a cell for details.")


def bar(fig_df, x, y, text, hover, xmax=None, title_x=""):
    fig = go.Figure(go.Bar(
        x=fig_df[x], y=fig_df[y], orientation="h", marker=dict(color="#257de0", cornerradius=4),
        text=fig_df[text], textposition="outside", textfont=dict(color=INK),
        hovertemplate=hover + "<extra></extra>", customdata=fig_df.values,
    ))
    fig.update_layout(
        height=max(260, 46 * len(fig_df) + 80), margin=dict(l=10, r=40, t=10, b=40),
        plot_bgcolor="#fff", paper_bgcolor="#fff", bargap=0.35,
        xaxis=dict(title=title_x, gridcolor=GRID, range=[0, xmax] if xmax else None,
                   tickfont=dict(color=INK2), zeroline=False),
        yaxis=dict(autorange="reversed", tickfont=dict(color=INK)),
        font=dict(color=INK),
    )
    return fig


with tab_load:
    tl = []
    for t, info in d.teachers.items():
        hrs = df.loc[df.Teachers.apply(lambda x: t in x), "Hours"].sum()
        mw = info["max_week"]
        tl.append(dict(Teacher=info["name"], ID=t, Hours=hrs, Max=mw,
                       Util=hrs / mw if mw else 0, Label=f"{hrs:g} / {mw:g} h ({hrs / mw:.0%})" if mw else f"{hrs:g} h"))
    tl = pd.DataFrame(tl).sort_values("Util", ascending=False)
    st.subheader("Weekly teaching load vs contract limit")
    st.plotly_chart(bar(tl, "Util", "Teacher", "Label",
                        "%{y}<br>%{customdata[2]:g} of %{customdata[3]:g} hours", 1.15, "Share of weekly limit used")
                    .update_xaxes(tickformat=".0%"), width="stretch")
    per_day = (df.explode("Teachers").assign(Teacher=lambda x: x.Teachers.map(lambda t: d.teachers[t]["name"]))
               .pivot_table(index="Teacher", columns="Day", values="Hours", aggfunc="sum", fill_value=0))
    per_day = per_day.reindex(columns=d.days, fill_value=0)
    st.markdown("**Work patterns** (days off and max working days are hard rules, preferred days are soft)")
    wp = []
    for t, info in d.teachers.items():
        mine = df[df.Teachers.apply(lambda x: t in x)]
        worked = [x for x in d.days if x in set(mine.Day)]
        off_pref = [x for x in worked if info["pref_days"] and x not in info["pref_days"]]
        ok_ = (not info["max_days"] or len(worked) <= info["max_days"]) and not set(worked) & set(info["days_off"])
        wp.append({"Teacher": info["name"], "Teaching days": ", ".join(x[:3] for x in worked),
                   "Days": len(worked), "Max days": str(info["max_days"] or ""),
                   "Days off": ", ".join(x[:3] for x in info["days_off"]),
                   "Preferred days": ", ".join(x[:3] for x in info["pref_days"]),
                   "Priority": f"{info['priority']:g}",
                   "Status": ("✅ Met" if not off_pref else f"⚠️ {len(off_pref)} day(s) outside preferred") if ok_ else "❌ Broken"})
    wp = pd.DataFrame(wp)
    has_rule = (wp["Max days"] != "") | (wp["Days off"] != "") | (wp["Preferred days"] != "")
    st.dataframe(pd.concat([wp[has_rule], wp[~has_rule]]), hide_index=True, width="stretch")
    st.markdown("**Hours per day**")
    st.dataframe(per_day, width="stretch", column_config={
        day: st.column_config.ProgressColumn(day, format="%.0f h", min_value=0,
                                             max_value=float(max(1, per_day.values.max())))
        for day in d.days})

with tab_rooms:
    total = sum(len(v) for v in d.slots_by_day.values())
    ru = []
    for r, info in d.rooms.items():
        used = df.loc[df.RoomID == r, "Hours"].sum()
        ru.append(dict(Room=f"{info['name']} ({info['type']})", Used=used, Util=used / total,
                       Label=f"{used:g} h ({used / total:.0%})"))
    ru = pd.DataFrame(ru).sort_values("Util", ascending=False)
    st.subheader(f"Room utilisation (of {total} teaching hours per week)")
    st.plotly_chart(bar(ru, "Util", "Room", "Label", "%{y}<br>%{customdata[1]:g} hours used",
                        max(0.3, ru.Util.max() * 1.25), "Share of weekly hours in use")
                    .update_xaxes(tickformat=".0%"), width="stretch")

with tab_list:
    f1, f2, f3 = st.columns(3)
    fd = f1.multiselect("Day", d.days)
    ft = f2.multiselect("Session type", sorted(df["Session Type"].unique()))
    fteach = f3.multiselect("Teacher", sorted(df.Teacher.unique()))
    show = df.sort_values(["day_i", "pos"])
    if fd:
        show = show[show.Day.isin(fd)]
    if ft:
        show = show[show["Session Type"].isin(ft)]
    if fteach:
        show = show[show.Teacher.isin(fteach)]
    st.dataframe(show[["Day", "Start", "End", "Course", "Course Name", "Session Type", "Group",
                       "Teacher", "Room"]], hide_index=True, width="stretch")

with tab_rules:
    labels = {"S1": "tutorials before their lecture", "S2": "sessions in the last slot",
              "S3": "same-course pairs on one day", "S4": "gaps in group days",
              "S5 avoid": "hours in teachers' Avoid times", "S5 preferred": "hours in Preferred times (good)",
              "S6": "teacher sessions outside preferred days", "S7": "teacher working days in total"}
    rr = []
    for rid, (typ, w, active, text) in d.rules.items():
        res = "Always enforced ✅" if typ.lower() == "hard" else (
            "; ".join(f"{result['scores'].get(k, 0)} {v}" for k, v in labels.items() if k.split()[0] == rid)
            if active else "Switched off")
        rr.append({"Rule": rid, "Type": typ, "Description": text,
                   "Weight": "" if typ.lower() == "hard" else f"{w:g}", "Result": res})
    st.dataframe(pd.DataFrame(rr), hide_index=True, width="stretch")
    st.caption("Change weights or switch soft rules on/off in the template's Rules sheet, then regenerate.")
