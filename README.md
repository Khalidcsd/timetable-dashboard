# Timetable generator (pre-degree program)

1. Staff fill in `timetable_data_template.xlsx` (replace the grey example rows).
2. Run:
   ```
   pip install ortools pandas openpyxl
   python timetable_solver.py timetable_data_template.xlsx -o timetable_results.xlsx --time-limit 60
   ```
3. Open `timetable_results.xlsx`: Summary, Master Schedule, Group / Teacher / Room timetables, Teacher Load, Room Utilisation.

Change any data (teachers, availability, rooms, courses) or the soft-rule weights and Active flags in the Rules sheet, then re-run to get a new timetable.
Hard rules H1-H6 are always enforced. If no timetable is possible, the Summary sheet lists the reason (e.g. no room big enough, teacher over their weekly limit).

## Dashboard
```
pip install streamlit plotly ortools pandas openpyxl
streamlit run dashboard.py
```
Keep `dashboard.py`, `timetable_solver.py`, `timetable_data_template.xlsx` and the `.streamlit/` folder together. It opens in the browser: upload the filled template (or pick a sample from the dropdown), click Generate, then browse the weekly grids by group/teacher/room, teacher load, room use, the master schedule and rule results, and download the Excel results.
To share it with staff without installing Python, deploy free on Streamlit Community Cloud (push the folder to GitHub, then "New app" at share.streamlit.io).

### Sample data
Any `.xlsx` data file placed in a `samples/` folder next to `dashboard.py` appears in the sidebar's "sample data" dropdown. `samples/fall2026_data.xlsx` (the real Fall 2026 Pre-Degree schedule) is for local use only: it has real staff names, so `samples/` is git-ignored.
