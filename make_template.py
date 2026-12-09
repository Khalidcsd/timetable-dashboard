from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

OUT = "/mnt/project-files/timetabling/timetable_data_template.xlsx"

HEAD_FILL = PatternFill("solid", fgColor="1F4E78")
HEAD_FONT = Font(bold=True, color="FFFFFF")
EX_FILL = PatternFill("solid", fgColor="F2F2F2")
NOTE_FONT = Font(italic=True, color="595959")
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

wb = Workbook()


def sheet(title, headers, notes, rows, widths=None, extra_blank=30):
    ws = wb.create_sheet(title)
    ws.append(headers)
    ws.append(notes)
    for r in rows:
        ws.append(r)
    for c in range(1, len(headers) + 1):
        h = ws.cell(row=1, column=c)
        h.fill, h.font, h.border = HEAD_FILL, HEAD_FONT, BORDER
        h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        n = ws.cell(row=2, column=c)
        n.font = NOTE_FONT
        n.alignment = Alignment(wrap_text=True, vertical="top")
        n.border = BORDER
        for r in range(3, 3 + len(rows) + extra_blank):
            cell = ws.cell(row=r, column=c)
            cell.border = BORDER
            if r < 3 + len(rows):
                cell.fill = EX_FILL
        ws.column_dimensions[get_column_letter(c)].width = (widths or [18] * len(headers))[c - 1]
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 45
    ws.freeze_panes = "A3"
    last = 2 + len(rows) + extra_blank
    return ws, last


def dropdown(ws, col, options_formula, last):
    dv = DataValidation(type="list", formula1=options_formula, allow_blank=True)
    dv.error = "Pick a value from the list"
    ws.add_data_validation(dv)
    dv.add(f"{col}3:{col}{last}")


# ---------- Instructions ----------
ws = wb.active
ws.title = "Instructions"
lines = [
    ("Pre-Degree Program: Timetable Data Template", Font(bold=True, size=16, color="1F4E78")),
    ("", None),
    ("Purpose", Font(bold=True, size=12)),
    ("This workbook collects everything the scheduler needs to build the semester timetable for "
     "lectures, tutorials and study sessions.", None),
    ("", None),
    ("How to fill it in", Font(bold=True, size=12)),
    ("1. Fill the sheets in order: Teachers, Rooms, Groups, Courses, TimeSlots, Availability, Rules.", None),
    ("2. Row 2 (grey italic) on every sheet explains each column. Do not delete it.", None),
    ("3. The grey-shaded rows are EXAMPLES. Replace them with your real data.", None),
    ("4. IDs must be unique and are used to link sheets (e.g. a course's Teacher ID must exist in Teachers).", None),
    ("   Combined groups / co-teaching: put several IDs joined with + (e.g. Group ID 'TECH2 + EFY', Teacher ID 'T01 + T02').", None),
    ("   A group can belong to several parents (e.g. 'IFY-SCI + TESTAS-SCI'): it then never clashes with any of them.", None),
    ("   A room can have several types joined with + (e.g. 'Seminar Room + Study Room').", None),
    ("5. Use the dropdowns where they appear; do not type free text in those columns.", None),
    ("", None),
    ("Who fills what", Font(bold=True, size=12)),
    ("Admin office: Rooms, Groups, TimeSlots.", None),
    ("Head of Department: Teachers, Courses (which teacher teaches what, hours per week), Rules.", None),
    ("Each teacher (or the admin on their behalf): Availability, plus Max Working Days, Days Off and Preferred Days in Teachers.", None),
    ("", None),
    ("Key terms", Font(bold=True, size=12)),
    ("Session type: Lecture, Tutorial or Study Session.", None),
    ("Hard rule: must never be broken (e.g. no teacher in two rooms at once).", None),
    ("Soft rule: a preference the scheduler tries to meet (e.g. avoid the last slot of the day).", None),
]
for i, (text, font) in enumerate(lines, start=1):
    c = ws.cell(row=i, column=1, value=text)
    if font:
        c.font = font
    c.alignment = Alignment(wrap_text=True, vertical="top")
ws.column_dimensions["A"].width = 110

# ---------- Teachers ----------
ws, last = sheet(
    "Teachers",
    ["Teacher ID", "Full Name", "Department", "Role", "Max Teaching Hours / Week",
     "Max Hours / Day", "Max Working Days / Week", "Days Off (never)", "Preferred Days", "Priority (1-5)",
     "Email", "Notes"],
    ["Unique code, e.g. T001", "As shown on timetable", "e.g. Mathematics", "Lecturer / Tutor / Both",
     "Contract limit", "Avoid overloading a single day",
     "HARD. e.g. 3 = part-time, teaches on at most 3 days. Blank = no limit",
     "HARD. Days never scheduled, e.g. 'Fri' or 'Mon, Fri'",
     "SOFT. Days to use if possible, e.g. 'Mon, Tue, Wed'",
     "How strongly to honour this teacher's soft wishes. 3 = normal, 5 = top", "Optional",
     "Anything the scheduler should know"],
    [
        ["T001", "Dr. Ahmed Ali", "Mathematics", "Lecturer", 16, 4, "", "Thu", "", 3, "a.ali@example.edu", "Coordinator, keep Thu free"],
        ["T002", "Ms. Fatima Hassan", "English", "Both", 18, 5, 3, "", "", 3, "f.hassan@example.edu", "Works 3 days"],
        ["T003", "Mr. Yusuf Omar", "Physics", "Lecturer", 14, 4, 2, "", "Wed, Thu", 5, "y.omar@example.edu", "Part-time"],
        ["T004", "Ms. Sara Khan", "Mathematics", "Tutor", 20, 6, "", "", "", 3, "s.khan@example.edu", ""],
        ["T005", "Dr. Mariam Saleh", "Business", "Both", 16, 4, "", "", "Sun, Mon, Wed", 3, "m.saleh@example.edu", ""],
    ],
    [12, 24, 16, 14, 16, 14, 18, 18, 20, 14, 26, 32],
)
dropdown(ws, "D", '"Lecturer,Tutor,Both"', last)

# ---------- Rooms ----------
ws, last = sheet(
    "Rooms",
    ["Room ID", "Room Name", "Building", "Capacity", "Room Type", "Has Projector", "Notes"],
    ["Unique code, e.g. R101", "Display name", "", "Max students", "Lecture Hall / Classroom / Lab / Study Room",
     "Yes / No", ""],
    [
        ["R101", "Hall A", "Main", 120, "Lecture Hall", "Yes", ""],
        ["R205", "Room 205", "Main", 35, "Classroom", "Yes", ""],
        ["L301", "Physics Lab", "Science", 30, "Lab", "No", "Physics only"],
        ["R206", "Room 206", "Main", 35, "Classroom", "Yes", ""],
        ["S110", "Study Room 1", "Library", 40, "Study Room", "No", ""],
    ],
    [10, 18, 12, 10, 18, 14, 24],
)
dropdown(ws, "E", '"Lecture Hall,Classroom,Lab,Study Room"', last)
dropdown(ws, "F", '"Yes,No"', last)

# ---------- Groups ----------
ws, last = sheet(
    "Groups",
    ["Group ID", "Group Name", "Track / Stream", "Number of Students", "Parent Group ID", "Notes"],
    ["Unique code, e.g. G1A", "e.g. Section 1A", "e.g. Science, Business",
     "Size of the group", "Fill if this is a tutorial sub-group of a larger lecture group", ""],
    [
        ["G1", "Science Cohort 1", "Science", 90, "", "Attends lectures together"],
        ["G1A", "Section 1A", "Science", 30, "G1", "Tutorial group"],
        ["G1B", "Section 1B", "Science", 30, "G1", "Tutorial group"],
        ["G1C", "Section 1C", "Science", 30, "G1", "Tutorial group"],
        ["G2", "Business Cohort 1", "Business", 60, "", "Attends lectures together"],
        ["G2A", "Section 2A", "Business", 30, "G2", "Tutorial group"],
        ["G2B", "Section 2B", "Business", 30, "G2", "Tutorial group"],
    ],
    [10, 20, 16, 14, 22, 26],
)

# ---------- Courses ----------
ws, last = sheet(
    "Courses",
    ["Course Code", "Course Name", "Session Type", "Group ID", "Teacher ID", "Sessions / Week",
     "Duration (slots)", "Required Room Type", "Notes"],
    ["e.g. MATH101", "", "Lecture / Tutorial / Study Session", "From Groups sheet", "From Teachers sheet",
     "How many times per week", "1 slot = 1 hour (see TimeSlots)", "Must match Rooms > Room Type",
     "One row per course + session type + group"],
    [
        ["MATH101", "Pre-Calculus", "Lecture", "G1", "T001", 2, 2, "Lecture Hall", ""],
        ["MATH101", "Pre-Calculus", "Tutorial", "G1A", "T004", 1, 1, "Classroom", "After the lecture"],
        ["MATH101", "Pre-Calculus", "Tutorial", "G1B", "T004", 1, 1, "Classroom", "After the lecture"],
        ["ENG101", "Academic English", "Lecture", "G1", "T002", 2, 1, "Lecture Hall", ""],
        ["PHYS101", "Foundation Physics", "Lecture", "G1", "T003", 1, 2, "Lecture Hall", ""],
        ["PHYS101", "Foundation Physics", "Tutorial", "G1A", "T003", 1, 2, "Lab", "Lab practical"],
        ["MATH101", "Pre-Calculus", "Tutorial", "G1C", "T004", 1, 1, "Classroom", "After the lecture"],
        ["STUDY", "Supervised Study", "Study Session", "G1C", "T002", 1, 1, "Study Room", ""],
        ["MATH100", "Business Mathematics", "Lecture", "G2", "T001", 2, 1, "Lecture Hall", ""],
        ["MATH100", "Business Mathematics", "Tutorial", "G2A", "T004", 1, 1, "Classroom", ""],
        ["MATH100", "Business Mathematics", "Tutorial", "G2B", "T004", 1, 1, "Classroom", ""],
        ["ENG101", "Academic English", "Lecture", "G2", "T002", 2, 1, "Lecture Hall", ""],
        ["BUS100", "Intro to Business", "Lecture", "G2", "T005", 2, 1, "Lecture Hall", ""],
        ["BUS100", "Intro to Business", "Tutorial", "G2A", "T005", 1, 1, "Classroom", ""],
        ["BUS100", "Intro to Business", "Tutorial", "G2B", "T005", 1, 1, "Classroom", ""],
        ["STUDY", "Supervised Study", "Study Session", "G2A", "T004", 1, 2, "Study Room", ""],
    ],
    [12, 20, 16, 10, 11, 12, 14, 18, 28],
)
dropdown(ws, "C", '"Lecture,Tutorial,Study Session"', last)
dropdown(ws, "H", '"Lecture Hall,Classroom,Lab,Study Room"', last)

# ---------- TimeSlots ----------
days = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday"]
times = [("08:00", "09:00"), ("09:00", "10:00"), ("10:00", "11:00"), ("11:00", "12:00"),
         ("12:00", "13:00"), ("13:00", "14:00"), ("14:00", "15:00"), ("15:00", "16:00")]
slot_rows = []
for d in days:
    for i, (s, e) in enumerate(times, start=1):
        brk = "Yes" if s == "12:00" else "No"
        slot_rows.append([f"{d[:3].upper()}-{i}", d, s, e, brk, ""])
ws, last = sheet(
    "TimeSlots",
    ["Slot ID", "Day", "Start", "End", "Break (no classes)", "Allowed Session Types"],
    ["e.g. MON-1", "Working day", "HH:MM", "HH:MM", "Yes = lunch/prayer break",
     "Optional. Blank = any. e.g. Lecture, or Tutorial, or Study Session, or Makeup (= reserved, nothing scheduled)"],
    slot_rows, [10, 12, 8, 8, 18, 34], extra_blank=10,
)
dropdown(ws, "E", '"Yes,No"', last)

# ---------- Availability ----------
ws, last = sheet(
    "Availability",
    ["Teacher ID", "Day", "Start", "End", "Status", "Reason (optional)"],
    ["From Teachers sheet", "", "HH:MM", "HH:MM",
     "Unavailable = never schedule; Preferred = try to use; Avoid = only if needed", ""],
    [
        ["T001", "Thursday", "08:00", "16:00", "Unavailable", "Coordination duties"],
        ["T003", "Sunday", "08:00", "12:00", "Unavailable", "Part-time"],
        ["T002", "Monday", "08:00", "11:00", "Preferred", ""],
        ["T004", "Wednesday", "14:00", "16:00", "Avoid", ""],
        ["T005", "Tuesday", "08:00", "16:00", "Unavailable", "Conference"],
    ],
    [12, 12, 8, 8, 16, 26],
)
dropdown(ws, "B", '"' + ",".join(days) + '"', last)
dropdown(ws, "E", '"Unavailable,Preferred,Avoid"', last)

# ---------- Rules ----------
ws, last = sheet(
    "Rules",
    ["Rule ID", "Type", "Rule", "Weight (soft only)", "Active"],
    ["", "Hard = never break; Soft = preference", "Plain-language description",
     "1 (low) to 10 (high)", "Yes / No"],
    [
        ["H1", "Hard", "A teacher cannot be in two sessions at the same time", "", "Yes"],
        ["H2", "Hard", "A room cannot host two sessions at the same time", "", "Yes"],
        ["H3", "Hard", "A group (and its sub-groups) cannot have two sessions at the same time", "", "Yes"],
        ["H4", "Hard", "Room capacity must be >= group size, and room type must match", "", "Yes"],
        ["H5", "Hard", "No sessions in break slots or in a teacher's Unavailable times", "", "Yes"],
        ["H6", "Hard", "Respect each teacher's max hours per day and per week", "", "Yes"],
        ["H7", "Hard", "Respect each teacher's Days Off and Max Working Days / Week", "", "Yes"],
        ["S1", "Soft", "A tutorial should come after its lecture in the same week", 8, "Yes"],
        ["S2", "Soft", "Avoid the latest slot of the day (for each session type)", 4, "Yes"],
        ["S3", "Soft", "Spread a course's sessions across different days", 6, "Yes"],
        ["S4", "Soft", "Minimise gaps between a group's sessions in a day", 5, "Yes"],
        ["S5", "Soft", "Use teachers' Preferred times where possible", 3, "Yes"],
        ["S6", "Soft", "Teach on each teacher's Preferred Days (Teachers sheet), weighted by Priority", 5, "Yes"],
        ["S7", "Soft", "Keep each teacher's week compact (as few days on campus as possible)", 2, "Yes"],
    ],
    [8, 8, 70, 16, 8], extra_blank=15,
)
dropdown(ws, "B", '"Hard,Soft"', last)
dropdown(ws, "E", '"Yes,No"', last)

wb.save(OUT)
print("saved", OUT)
