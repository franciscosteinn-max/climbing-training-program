import matplotlib
matplotlib.use("Agg")

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

OUT = "/Users/franciscostein/escale/climbing-training-program/"

# ── PHASE ─────────────────────────────────────────────────────────────────────

DELOAD_WEEKS = {4, 8, 12, 16, 20, 24}

def get_phase(week):
    if week in DELOAD_WEEKS: return "Deload"
    if week <= 8:            return "Base"
    if week <= 16:           return "Strength"
    return "Power"

# ── SESSION TEMPLATE ──────────────────────────────────────────────────────────

SCHEDULE = {
    "Monday":    "Climbing",
    "Tuesday":   "Gym",
    "Wednesday": "Climbing",
    "Thursday":  "Gym",
    "Friday":    "Climbing+Hangboard",
    "Saturday":  "Gym",
    "Sunday":    "Climbing",
}

FOCUS = {
    "Base": {
        "Monday":    "Limit Boulder V6-V7 | 5 att/prob | 4 min rest | Open-hand priority",
        "Tuesday":   "Bench 4×6 | OHP 3×8 | Rows 3×8 | Wrist ext 3×15 | Band pull-apart 3×15",
        "Wednesday": "ARC 20 min continuous HR<120 | Flash/Repeat V3-V5 | Silent feet drill",
        "Thursday":  "Weighted pull-ups +5kg 4×5 | SA Row 3×8 | Face pulls 3×15 | Hollow 4×30s",
        "Friday":    "Limit Boulder V6-V7 | HB 20mm half-crimp 7s/3s×6×3 | 18mm open 7s/3s×6×3",
        "Saturday":  "Squat 4×6 | RDL 3×8 | Box jumps 4×5 | Step-ups 3×10 | Plank 3×45s",
        "Sunday":    "Silent feet 15 min | Straight-arm traverse 10 min | Slab footwork | V3-V4 flash",
    },
    "Strength": {
        "Monday":    "Limit Boulder V7-V8 | 5 att/prob | 5 min rest | Max recruitment | 85% rule",
        "Tuesday":   "Bench 5×5 | OHP 4×6 | Weighted dips 3×8 | Wrist ext 3×15 | Band ext rot 3×15",
        "Wednesday": "Capacity pyramid V3→V6→V3 in 60 min | ARC 15 min | Heel/toe hook drills",
        "Thursday":  "Weighted pull-ups +10kg 5×4 | SA Row 4×6 | Face pulls 3×15 | Adv tuck FL 3×10s",
        "Friday":    "Limit Boulder V7-V8 | HB 18mm half-crimp +2.5kg 7s/3s×6×3 | Horst 7-53 intro",
        "Saturday":  "Bulgarian SS 4×6 | RDL 4×6 | Power cleans 4×4 | Step-ups +load 3×10 | Plank 3×60s",
        "Sunday":    "Video analysis | Body tension drills | Overhang sequences V4-V6 | Mental imagery",
    },
    "Power": {
        "Monday":    "Limit Boulder V8-V9 | 5 att/prob | 5 min rest | Full try-hard | Dynos & roofs",
        "Tuesday":   "Bench 5×4 | OHP 4×5 | Weighted dips 3×6 | Wrist ext 3×15 | Band ext rot 3×15",
        "Wednesday": "Campus intro: matching rungs 5×5 | V4-V7 pyramid 45 min | ARC flush 10 min",
        "Thursday":  "Weighted pull-ups +15kg 5×3 | SA Row 4×5 | Face pulls 3×15 | Straddle FL 3×8s",
        "Friday":    "Limit Boulder V8-V9 | HB 18mm +5kg 7s/3s×6×3 | Campus 1-3-5 ladders 5×",
        "Saturday":  "Bulgarian SS 5×5 | Trap bar DL 4×4 | Power cleans 5×3 | Box jumps 5×5 | Plank 3×60s",
        "Sunday":    "Competition problems V6-V8 | Roof & volume technique | Heel/toe mastery | Mental rehearsal",
    },
    "Deload": {
        "Monday":    "DELOAD — Easy traversing V2-V4 | Movement quality | 50% volume",
        "Tuesday":   "DELOAD — All lifts @50% | Band work only | Mobility 15 min",
        "Wednesday": "DELOAD — ARC 20 min very easy | V2-V3 flash only | Flexibility",
        "Thursday":  "DELOAD — BW pull-ups 3×5 | Easy rows 2×8 | Dead hangs open-hand 3×20s",
        "Friday":    "DELOAD — Easy bouldering V2-V4 | Dead hangs open-hand 3×20s only | No weight",
        "Saturday":  "DELOAD — BW squats 3×10 | Easy RDL 2×10 | Walking lunges | Hip mobility 15 min",
        "Sunday":    "DELOAD — Easy slab | Flexibility work | Movement video review | Mental training",
    },
}

RPE = {
    ("Climbing",           "Base"):     6.5,
    ("Climbing",           "Strength"): 7.5,
    ("Climbing",           "Power"):    8.5,
    ("Climbing",           "Deload"):   4.5,
    ("Climbing+Hangboard", "Base"):     7.0,
    ("Climbing+Hangboard", "Strength"): 8.0,
    ("Climbing+Hangboard", "Power"):    9.0,
    ("Climbing+Hangboard", "Deload"):   4.0,
    ("Gym",                "Base"):     6.5,
    ("Gym",                "Strength"): 7.5,
    ("Gym",                "Power"):    7.5,
    ("Gym",                "Deload"):   4.5,
}

VOL = {
    ("Climbing",           "Base"):     45,
    ("Climbing",           "Strength"): 52,
    ("Climbing",           "Power"):    58,
    ("Climbing",           "Deload"):   22,
    ("Climbing+Hangboard", "Base"):     55,
    ("Climbing+Hangboard", "Strength"): 65,
    ("Climbing+Hangboard", "Power"):    72,
    ("Climbing+Hangboard", "Deload"):   25,
    ("Gym",                "Base"):     35,
    ("Gym",                "Strength"): 42,
    ("Gym",                "Power"):    44,
    ("Gym",                "Deload"):   18,
}

DAYS = ["Monday","Tuesday","Wednesday","Thursday","Friday","Saturday","Sunday"]

# ── BUILD DATAFRAME ───────────────────────────────────────────────────────────

rows = []
for w in range(1, 27):
    p = get_phase(w)
    for day in DAYS:
        s = SCHEDULE[day]
        rows.append({
            "Week":         w,
            "Day":          day,
            "Session_Type": s,
            "Phase":        p,
            "Main_Focus":   FOCUS[p][day],
            "RPE":          RPE[(s, p)],
            "Volume":       VOL[(s, p)],
        })

df = pd.DataFrame(rows)

# ── EXCEL ─────────────────────────────────────────────────────────────────────

FILL_GREEN  = PatternFill("solid", fgColor="C8E6C9")
FILL_ORANGE = PatternFill("solid", fgColor="FFE0B2")
FILL_BLUE   = PatternFill("solid", fgColor="BBDEFB")
FILL_GRAY   = PatternFill("solid", fgColor="E0E0E0")
FILL_HEADER = PatternFill("solid", fgColor="263238")

def pick_fill(s_type, p):
    if p == "Deload":                  return FILL_GRAY
    if s_type == "Climbing+Hangboard": return FILL_ORANGE
    if "Climbing" in s_type:          return FILL_GREEN
    return FILL_BLUE

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Training Schedule"

headers = list(df.columns)
ws.append(headers)
for c in range(1, len(headers) + 1):
    cell           = ws.cell(1, c)
    cell.fill      = FILL_HEADER
    cell.font      = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
    cell.alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[1].height = 28

for _, row in df.iterrows():
    ws.append(row.tolist())
    r    = ws.max_row
    fill = pick_fill(row["Session_Type"], row["Phase"])
    for c in range(1, len(headers) + 1):
        cell           = ws.cell(r, c)
        cell.fill      = fill
        cell.font      = Font(name="Calibri", size=10)
        cell.alignment = Alignment(
            horizontal="left" if c == 5 else "center",
            vertical="center", wrap_text=(c == 5)
        )
    ws.row_dimensions[r].height = 40

ws.freeze_panes    = "A2"
ws.auto_filter.ref = ws.dimensions

for col, width in zip(range(1, len(headers) + 1), [8, 12, 22, 12, 72, 8, 10]):
    ws.column_dimensions[get_column_letter(col)].width = width

wb.save(OUT + "training_schedule.xlsx")
print("Saved → training_schedule.xlsx")

# ── CHART ─────────────────────────────────────────────────────────────────────

DARK  = "#0F1117"
PANEL = "#1A1D27"
TEXT  = "#E8EAF0"
PURP  = "#7C4DFF"
GRN   = "#4CAF50"
RED   = "#EF5350"
BLU   = "#2196F3"
ORG   = "#FF9800"

months = np.linspace(0, 6, 13)
v_exp  = np.array([5.0, 5.2, 5.5, 5.7, 6.0, 6.3, 6.6, 7.0, 7.3, 7.6, 8.0, 8.4, 8.8])
v_opt  = np.clip(v_exp + [0,.1,.2,.3,.3,.4,.5,.5,.6,.7,.9,1.1,1.2], None, 10.0)
v_con  = v_exp  - [0,.1,.2,.2,.3,.3,.4,.4,.5,.5,.6,.7,.8]

fig, ax = plt.subplots(figsize=(12, 6))
fig.patch.set_facecolor(DARK)
ax.set_facecolor(PANEL)
for sp in ax.spines.values():
    sp.set_edgecolor("#2D3142")
ax.tick_params(colors=TEXT)

for s, e, lbl, c in [(0,2,"BASE",GRN),(2,4,"STRENGTH",BLU),(4,6,"POWER",ORG)]:
    ax.axvspan(s, e, alpha=0.07, color=c)
    ax.text((s+e)/2, 9.75, lbl, ha="center", color=c,
            fontsize=11, fontweight="bold", alpha=0.9)

ax.fill_between(months, v_con, v_opt, alpha=0.13, color=PURP)
ax.plot(months, v_exp, color=PURP, lw=3,   marker="o", ms=6, label="Expected", zorder=5)
ax.plot(months, v_opt, color=GRN,  lw=1.5, ls="--",   alpha=0.75, label="Optimistic")
ax.plot(months, v_con, color=RED,  lw=1.5, ls="--",   alpha=0.75, label="Conservative")

ax.annotate("TARGET V9", xy=(6, 8.8), xytext=(4.9, 9.45),
            arrowprops=dict(arrowstyle="->", color=GRN, lw=1.8),
            color=GRN, fontsize=11, fontweight="bold")

ax.set_xlim(0, 6);  ax.set_ylim(4.5, 10.2)
ax.set_xticks(range(7))
ax.set_xticklabels([f"Month {i}" for i in range(7)], color=TEXT)
ax.set_yticks(range(5, 11))
ax.set_yticklabels([f"V{i}" for i in range(5, 11)], color=TEXT, fontsize=10)
ax.set_xlabel("Training Month", color=TEXT, fontsize=11, labelpad=8)
ax.set_ylabel("V-Grade",        color=TEXT, fontsize=11)
ax.set_title("V-Grade Progression  ·  V5-V6 → V9  ·  Hörst / Lattice Periodization",
             color=TEXT, fontsize=13, fontweight="bold", pad=12)
ax.legend(facecolor=PANEL, edgecolor="#2D3142", labelcolor=TEXT,
          fontsize=9, loc="upper left")
ax.grid(axis="y", color="#2D3142", lw=0.7, alpha=0.6)

plt.tight_layout()
plt.savefig(OUT + "v_grade_progression.png", dpi=150, bbox_inches="tight",
            facecolor=DARK, edgecolor="none")
plt.close()
print("Saved → v_grade_progression.png")
