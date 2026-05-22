import openpyxl
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule, FormulaRule
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.worksheet.datavalidation import DataValidation
from datetime import date, datetime, timedelta
import copy

wb = Workbook()

# ─── PALETTE ───────────────────────────────────────────────────────────────
NAVY      = "1A2B4A"   # dark navy header
BLUE_MID  = "2563EB"   # accent blue
BLUE_LIGHT= "DBEAFE"   # light blue fill
GOLD      = "D97706"   # amber/gold accent
GOLD_LIGHT= "FEF3C7"   # pale amber
GREEN     = "16A34A"
GREEN_LT  = "DCFCE7"
RED       = "DC2626"
RED_LT    = "FEE2E2"
ORANGE    = "EA580C"
ORANGE_LT = "FFEDD5"
PURPLE    = "7C3AED"
PURPLE_LT = "EDE9FE"
GRAY_DARK = "374151"
GRAY_MID  = "6B7280"
GRAY_LIGHT= "F3F4F6"
GRAY_BORDER="D1D5DB"
WHITE     = "FFFFFF"
TEAL      = "0D9488"
TEAL_LT   = "CCFBF1"

# ─── HELPERS ───────────────────────────────────────────────────────────────
def font(bold=False, size=11, color=GRAY_DARK, italic=False, name="Calibri"):
    return Font(name=name, bold=bold, size=size, color=color, italic=italic)

def fill(color):
    return PatternFill("solid", fgColor=color)

def align(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def thin_border(sides="all"):
    s = Side(style="thin", color=GRAY_BORDER)
    n = Side(style=None)
    if sides == "all":
        return Border(left=s, right=s, top=s, bottom=s)
    if sides == "bottom":
        return Border(bottom=s)
    if sides == "top_bottom":
        return Border(top=s, bottom=s)
    return Border()

def medium_border():
    s = Side(style="medium", color=NAVY)
    return Border(left=s, right=s, top=s, bottom=s)

def set_cell(ws, row, col, value, bold=False, size=11, color=GRAY_DARK,
             fill_color=None, h_align="left", wrap=False, italic=False,
             border=None, num_format=None):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font(bold=bold, size=size, color=color, italic=italic)
    c.alignment = align(h_align, "center", wrap)
    if fill_color:
        c.fill = fill(fill_color)
    if border:
        c.border = border
    if num_format:
        c.number_format = num_format
    return c

def header_row(ws, row, cols_labels, fill_color=NAVY, text_color=WHITE,
               size=10, bold=True, start_col=1):
    for i, label in enumerate(cols_labels):
        c = set_cell(ws, row, start_col+i, label, bold=bold, size=size,
                     color=text_color, fill_color=fill_color,
                     h_align="center", border=thin_border())
    return ws

def section_title(ws, row, col, text, end_col, fill_color=NAVY, text_color=WHITE, size=12):
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=end_col)
    c = ws.cell(row=row, column=col, value=text)
    c.font = font(bold=True, size=size, color=text_color)
    c.fill = fill(fill_color)
    c.alignment = align("center", "center")
    c.border = thin_border()
    return c

def kpi_block(ws, row, col, label, value, unit="", label_color=NAVY,
              value_color=BLUE_MID, bg=BLUE_LIGHT, width_cols=2):
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col+width_cols-1)
    ws.merge_cells(start_row=row+1, start_column=col, end_row=row+1, end_column=col+width_cols-1)
    ws.merge_cells(start_row=row+2, start_column=col, end_row=row+2, end_column=col+width_cols-1)
    lc = ws.cell(row=row, column=col, value=label)
    lc.font = font(bold=True, size=9, color=label_color)
    lc.fill = fill(bg); lc.alignment = align("center","center")
    lc.border = thin_border()
    vc = ws.cell(row=row+1, column=col, value=value)
    vc.font = font(bold=True, size=16, color=value_color)
    vc.fill = fill(bg); vc.alignment = align("center","center")
    vc.border = thin_border()
    uc = ws.cell(row=row+2, column=col, value=unit)
    uc.font = font(italic=True, size=8, color=GRAY_MID)
    uc.fill = fill(bg); uc.alignment = align("center","center")
    uc.border = thin_border()

def data_row(ws, row, values, alt=False):
    bg = GRAY_LIGHT if alt else WHITE
    for col, val in enumerate(values, 1):
        c = ws.cell(row=row, column=col, value=val)
        c.fill = fill(bg)
        c.border = thin_border()
        c.alignment = align("left","center", wrap=True)
        c.font = font(size=10)

TODAY = date(2026, 5, 22)
def days_to(d):
    if isinstance(d, date):
        return (d - TODAY).days
    return "—"

# ═══════════════════════════════════════════════════════════════════════════
# SHEET 1 — DASHBOARD
# ═══════════════════════════════════════════════════════════════════════════
ws = wb.active
ws.title = "🎯 Dashboard"
ws.sheet_view.showGridLines = False
ws.column_dimensions["A"].width = 2   # margin

# Col widths
for c, w in zip("BCDEFGHIJKLMN", [18,14,14,14,14,14,14,14,4,18,14,14,14]):
    ws.column_dimensions[c].width = w

# ── MASTHEAD ────────────────────────────────────────────────────────────────
ws.row_dimensions[1].height = 8
ws.merge_cells("B2:N2")
t = ws["B2"]
t.value = "🎓  MSc PHYSICS ITALY — ADMISSIONS COMMAND CENTER  2026–27"
t.font = Font(name="Calibri", bold=True, size=18, color=WHITE)
t.fill = fill(NAVY); t.alignment = align("center","center")
ws.row_dimensions[2].height = 38

ws.merge_cells("B3:N3")
s = ws["B3"]
s.value = "Indian Student  |  Silver Oak University BSc Physics  |  Target: Astrophysics / Theoretical Physics / Cosmology  |  Italy 2026–27"
s.font = font(italic=True, size=10, color=WHITE)
s.fill = fill(BLUE_MID); s.alignment = align("center","center")
ws.row_dimensions[3].height = 20

ws.row_dimensions[4].height = 8

# ── KPI STRIP ───────────────────────────────────────────────────────────────
ws.row_dimensions[5].height = 18
ws.row_dimensions[6].height = 34
ws.row_dimensions[7].height = 18
ws.row_dimensions[8].height = 8

ws.row_dimensions[5].height = 22

section_title(ws, 5, 2, "📊  KEY METRICS AT A GLANCE", 14, NAVY, WHITE, 10)

kpis = [
    ("🏫 Universities\nTargeted", 7, "", NAVY, BLUE_MID, BLUE_LIGHT),
    ("📋 Applications\nSubmitted", "0", "", NAVY, GREEN, GREEN_LT),
    ("⚠️ Deadlines This\nMonth (May)", 1, "Tor Vergata: 28 May", NAVY, RED, RED_LT),
    ("💶 Fees Paid\nSo Far", "€20", "Ferrara App Fee", NAVY, GOLD, GOLD_LIGHT),
    ("📅 Visa App\nNeeds Start", "Aug 2026", "After first offer", NAVY, PURPLE, PURPLE_LT),
    ("🎯 Acceptance\nChances", "High", "Bari + Palermo strong", NAVY, TEAL, TEAL_LT),
]
col = 2
for label, val, unit, lc, vc, bg in kpis:
    kpi_block(ws, 5, col, label, val, unit, lc, vc, bg, 2)
    col += 2

ws.row_dimensions[9].height = 10

# ── URGENCY TRACKER ─────────────────────────────────────────────────────────
section_title(ws, 10, 2, "🚨  APPLICATION URGENCY TRACKER & DEADLINE COUNTDOWN", 9, RED, WHITE, 11)
ws.row_dimensions[10].height = 22

hdrs = ["University", "Deadline", "Days Left", "Status", "Priority", "Action Required", "Portal", "Fee (€)"]
header_row(ws, 11, hdrs, NAVY, WHITE, 10, True, 2)
ws.row_dimensions[11].height = 20

urgency = [
    ("Univ. of Rome Tor Vergata", date(2026,5,28), "🚨 6 DAYS", "🔴 APPLY TODAY",     "P1 CRITICAL", "Register Delphi system + Universitaly NOW",    "web.uniroma2.it",   30),
    ("Univ. of Ferrara",          date(2026,5,30), "🟠 8 DAYS", "🔴 APPLY THIS WEEK", "P1 URGENT",   "Apply at apply.unife.it + Universitaly",         "apply.unife.it",    20),
    ("Univ. of Bari Aldo Moro",   date(2026,6,30), "🟡 39 Days","🟡 IN PROGRESS",     "P2 HIGH",     "Apply via apply.uniba.it + Universitaly",        "apply.uniba.it",    30),
    ("Univ. of Insubria",         date(2026,6,30), "🟡 39 Days","🟡 VERIFY ENGLISH",  "P2 HIGH",     "Email dept — confirm English track first",       "uninsubria.eu",     0),
    ("Univ. of Palermo",          date(2026,7,20), "🟢 59 Days","🟢 OPEN",            "P3 MEDIUM",   "Verify English track + apply UNIPA portal",     "unipa.it",          0),
    ("Univ. of Salerno",          date(2026,7,31), "🟢 ~70 Days","🟢 OPEN",           "P3 MEDIUM",   "Apply via Universitaly directly",               "universitaly.it",   0),
    ("Univ. Campania Vanvitelli",  None,            "🔵 TBD",   "🔵 EVALUATING",      "P3 EVALUATE", "Email dept for English MSc confirmation",        "unicampania.it",     0),
]

row_colors = [RED_LT, ORANGE_LT, GOLD_LIGHT, GOLD_LIGHT, GREEN_LT, GREEN_LT, TEAL_LT]
for i, (univ, dl, days, status, prio, action, portal, fee) in enumerate(urgency):
    r = 12 + i
    bg = row_colors[i]
    dl_str = dl.strftime("%d %b %Y") if dl else "Under Evaluation"
    for col, val in enumerate([univ, dl_str, days, status, prio, action, portal, f"€{fee}" if fee else "Free"], 2):
        c = ws.cell(row=r, column=col, value=val)
        c.fill = fill(bg)
        c.border = thin_border()
        c.alignment = align("left","center", wrap=True)
        c.font = font(size=10, bold=(col in [2,4,5]))
    ws.row_dimensions[r].height = 28

ws.row_dimensions[19].height = 10

# ── APPLICATION STATUS BOARD ────────────────────────────────────────────────
section_title(ws, 20, 2, "📋  APPLICATION STATUS BOARD", 9, NAVY, WHITE, 11)
ws.row_dimensions[20].height = 22

header_row(ws, 21, ["University","Program","Track/Specialisation","App Status","Tuition (€/yr)","Scholarship","Research Fit 🔭","Acceptance %"], NAVY, WHITE, 10, True, 2)
ws.row_dimensions[21].height = 20

apps = [
    ("Tor Vergata",   "MSc Physics LM-17","Astrophysics & Space Science","🔴 APPLY NOW",   "€0–3,000","LazioDisco / DSU","★★★★★",  "75%"),
    ("Ferrara",       "MSc Physics LM-17","Theoretical & Exp Physics",   "🟡 IN PROGRESS", "~€156",   "DSU possible",  "★★★☆☆",  "80%"),
    ("Bari Aldo Moro","MSc Physics LM-17","Particle & Astro-particle",   "🟡 IN PROGRESS", "~€1,400", "€15k/yr scholar","★★★★☆", "85%"),
    ("Palermo",       "MSc Physics LM-17","Physics (verify English)",    "🟢 NOT STARTED", "~€156–2k","DSU Sicily",    "★★☆☆☆",  "70%"),
    ("Salerno",       "MSc Physics LM-17","Physics (verify English)",    "🟢 NOT STARTED", "~€800–2.5k","48 Non-EU MSc scholar","★★☆☆☆","65%"),
    ("Insubria",      "MSc Physics LM-17","Applied/Experimental Phys",   "🔵 VERIFYING",   "~€156–1.2k","Income-based", "★★☆☆☆", "60%"),
    ("Campania Vanvitelli","MSc Physics LM-17","Physics (Caserta campus)","🔵 EVALUATING",  "~€156–2k","Income-based",  "★★☆☆☆",  "50%"),
]
for i, row_data in enumerate(apps):
    r = 22 + i
    bg = GRAY_LIGHT if i % 2 else WHITE
    for col, val in enumerate(row_data, 2):
        c = ws.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center", wrap=True)
        c.font = font(size=10)
    ws.row_dimensions[r].height = 24

ws.row_dimensions[29].height = 10

# ── DUAL PANELS: VISA TIMELINE + DAILY CHECKLIST ────────────────────────────
section_title(ws, 30, 2, "🗓️  VISA TIMELINE TRACKER", 5, PURPLE, WHITE, 11)
section_title(ws, 30, 7, "✅  TODAY'S ACTION CHECKLIST (22 MAY 2026)", 14, TEAL, WHITE, 11)
ws.row_dimensions[30].height = 22

visa_steps = [
    ("🟢 DONE", "Register on Universitaly.it",         "Immediate"),
    ("🔴 NOW",  "Apply Tor Vergata (Delphi)",           "28 May 2026"),
    ("🔴 NOW",  "Apply Ferrara (apply.unife.it)",       "30 May 2026"),
    ("🟡 SOON", "Apply Bari Aldo Moro",                "30 Jun 2026"),
    ("🟡 SOON", "Apply Palermo / Salerno",              "Jul 2026"),
    ("🟡 SOON", "Receive offer letter (1+ university)", "Jul–Aug 2026"),
    ("🔵 NEXT", "Prepare visa documents",              "Aug 2026"),
    ("🔵 NEXT", "Book VFS Global appointment",         "Aug 2026"),
    ("🔵 NEXT", "Submit Italy D-Type Student Visa",    "Sep 2026"),
    ("🔵 NEXT", "Travel & arrive Italy",               "Sep–Oct 2026"),
    ("🔵 NEXT", "Get Codice Fiscale + Permesso",       "Within 8 days arrival"),
]
header_row(ws, 31, ["Status","Milestone","Target Date"], GRAY_DARK, WHITE, 9, True, 2)
ws.row_dimensions[31].height = 18
for i, (status, milestone, target) in enumerate(visa_steps):
    r = 32 + i
    bg_map = {"🟢 DONE": GREEN_LT, "🔴 NOW": RED_LT, "🟡 SOON": GOLD_LIGHT, "🔵 NEXT": BLUE_LIGHT}
    bg = bg_map.get(status, WHITE)
    for col, val in enumerate([status, milestone, target], 2):
        c = ws.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center"); c.font = font(size=9)
    ws.row_dimensions[r].height = 18

daily = [
    ("🚨","Email international.qualifications@uniroma2.it — confirm 3-yr BSc eligibility for Tor Vergata","TODAY"),
    ("🚨","Register on Delphi (web.uniroma2.it) — start Tor Vergata application","TODAY"),
    ("🚨","Register on apply.unife.it — start Ferrara application (pay €20)","TODAY"),
    ("🔴","Submit Universitaly pre-enrolment for Tor Vergata + Ferrara","This week"),
    ("🔴","Email Insubria: confirm English track — segreteria.scienze@uninsubria.it","This week"),
    ("🔴","Email Campania Vanvitelli dept for evaluation","This week"),
    ("🟡","Prepare SOP (tailor for astrophysics/cosmology)","By 25 May"),
    ("🟡","Collect MOI certificate from Silver Oak University","By 28 May"),
    ("🟡","Prepare official transcripts (sealed envelope from registrar)","By 28 May"),
    ("🟡","Apply Bari Aldo Moro on apply.uniba.it","Before 30 Jun"),
    ("🟢","Prepare bank statement showing ~€6,000 equivalent","Before visa"),
    ("🟢","Collect 3 LORs — email professors now (2 week lead time)","ASAP"),
]
header_row(ws, 31, ["!","Task / Action","By When"], GRAY_DARK, WHITE, 9, True, 7)
for i, (flag, task, by) in enumerate(daily):
    r = 32 + i
    bg_map = {"🚨": RED_LT, "🔴": ORANGE_LT, "🟡": GOLD_LIGHT, "🟢": GREEN_LT}
    bg = bg_map.get(flag, WHITE)
    for col, val in enumerate([flag, task, by], 7):
        c = ws.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center", wrap=True)
        c.font = font(size=9)
    ws.row_dimensions[r].height = 22

ws.row_dimensions[44].height = 10

# ── FINANCIAL SNAPSHOT ───────────────────────────────────────────────────────
section_title(ws, 45, 2, "💰  FINANCIAL SNAPSHOT — FEES & EXPENSES OVERVIEW", 14, GOLD, WHITE, 11)
ws.row_dimensions[45].height = 22
header_row(ws, 46, ["Category","Planned (INR)","Paid (INR)","Remaining (INR)","Notes"], NAVY, WHITE, 10, True, 2)
fin_rows = [
    ("Application Fees (all 7 unis)", "₹10,500", "₹1,870 (Ferrara €20)", "₹8,630 + Bari €30 + Tor Vergata €30", "Bari & TorVergata each €30"),
    ("IELTS Registration",            "₹18,000", "₹0",                   "₹18,000",                              "If required"),
    ("Document Translation & Notary", "₹8,000",  "₹0",                   "₹8,000",                              "Certified translations"),
    ("Italian Student Visa (D-Type)", "₹11,000", "₹0",                   "₹11,000",                             "VFS Global"),
    ("VFS Fee + Courier",             "₹3,800",  "₹0",                   "₹3,800",                              "Appointment + passport return"),
    ("Travel Insurance",              "₹15,000", "₹0",                   "₹15,000",                             "Min €30,000 coverage"),
    ("Flight (Mumbai → Italy)",       "₹65,000", "₹0",                   "₹65,000",                             "Book after visa"),
    ("Accommodation Deposit",         "₹60,000", "₹0",                   "₹60,000",                             "1–2 months rent"),
    ("Emergency Reserve",             "₹20,000", "₹0",                   "₹20,000",                             "Liquid cash buffer"),
    ("TOTAL PROJECTED",               "₹2,11,300","₹1,870",              "₹2,09,430",                           "Excl. tuition Y1"),
]
for i, row_data in enumerate(fin_rows):
    r = 47 + i
    bg = GOLD_LIGHT if i == len(fin_rows)-1 else (GRAY_LIGHT if i%2 else WHITE)
    bold = (i == len(fin_rows)-1)
    for col, val in enumerate(row_data, 2):
        c = ws.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center"); c.font = font(size=10, bold=bold)
    ws.row_dimensions[r].height = 20

ws.row_dimensions[57].height = 10

# ── RISK ALERTS ─────────────────────────────────────────────────────────────
section_title(ws, 58, 2, "⚠️  RISK ALERTS & SMART WARNINGS", 14, RED, WHITE, 11)
ws.row_dimensions[58].height = 22
risks = [
    ("🚨 CRITICAL","Tor Vergata deadline is 28 May 2026 — only 6 days away. Register on Delphi system TODAY. Confirm 3-yr BSc eligibility immediately.",RED_LT),
    ("🚨 CRITICAL","Ferrara Universitaly deadline: 30 May 2026. Pay €20 fee on apply.unife.it + submit Universitaly simultaneously TODAY.",RED_LT),
    ("⚠️ WARNING","3-year Indian BSc = 15 years of education. Italian standard requires 16 years. Confirm eligibility with EACH university before applying.",ORANGE_LT),
    ("⚠️ WARNING","Insubria Physics MSc may be Italian-taught only. Do NOT apply until English track is confirmed by department email.",ORANGE_LT),
    ("⚠️ WARNING","Tor Vergata eligibility: 3-yr BSc may not qualify. Email international.qualifications@uniroma2.it URGENTLY.",ORANGE_LT),
    ("📋 NOTE",   "Campania Vanvitelli: manual evaluation process. Email their dept directly — no standard portal.",GOLD_LIGHT),
    ("📋 NOTE",   "IELTS not required for Italian universities if Silver Oak degree was in English. Get MOI certificate instead.",GOLD_LIGHT),
    ("💡 TIP",    "Bari Aldo Moro has 3 scholarships of €15,000/yr for international students. Astro-particle track = best research fit for you.",GREEN_LT),
    ("💡 TIP",    "Visa process: start after receiving first offer letter (~Jul 2026). Book VFS appointment 6–8 weeks in advance.",GREEN_LT),
]
for i, (level, msg, bg) in enumerate(risks):
    r = 59 + i
    for col, val in enumerate([level, msg], 2):
        c = ws.cell(row=r, column=col if col==2 else 3, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center", wrap=True)
        c.font = font(size=10, bold=(col==2))
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=14)
    ws.row_dimensions[r].height = 28

ws.row_dimensions[68].height = 10

# ── PROGRESS BAR ─────────────────────────────────────────────────────────────
section_title(ws, 69, 2, "📈  OVERALL APPLICATION PROGRESS", 14, NAVY, WHITE, 11)
ws.row_dimensions[69].height = 22

progress_items = [
    ("Universities Researched",      7, 7,  "100%", GREEN,    GREEN_LT),
    ("Applications Submitted",       0, 7,  "0%",   RED,      RED_LT),
    ("Documents Prepared",           6, 12, "50%",  GOLD,     GOLD_LIGHT),
    ("Scholarships Researched",      5, 7,  "71%",  TEAL,     TEAL_LT),
    ("Visa Preparation",             0, 5,  "0%",   PURPLE,   PURPLE_LT),
    ("Overall Readiness",            2, 10, "20%",  BLUE_MID, BLUE_LIGHT),
]
header_row(ws, 70, ["Milestone","Done","Total","Progress","Status"], GRAY_DARK, WHITE, 9, True, 2)
for i, (item, done, total, pct, col_accent, bg_) in enumerate(progress_items):
    r = 71 + i
    bg = GRAY_LIGHT if i%2 else WHITE
    vals = [item, done, total, pct, "✅ Complete" if pct=="100%" else "🔄 In Progress"]
    for col, val in enumerate(vals, 2):
        c = ws.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("center","center")
        c.font = font(size=10, bold=(col==2), color=col_accent if col==5 else GRAY_DARK)
    ws.row_dimensions[r].height = 20

ws.row_dimensions[77].height = 10

# ── FOOTER ───────────────────────────────────────────────────────────────────
ws.merge_cells("B78:N78")
f = ws["B78"]
f.value = "ℹ️  BLUE cells = Manual inputs  |  BLACK cells = Formulas  |  GREEN = Linked from other sheets  |  Last Updated: 22 May 2026  |  Review weekly"
f.font = font(italic=True, size=9, color=WHITE)
f.fill = fill(NAVY); f.alignment = align("center","center")
ws.row_dimensions[78].height = 18

ws.freeze_panes = "B4"
ws.print_area = "A1:N78"


# ═══════════════════════════════════════════════════════════════════════════
# SHEET 2 — ITALY PHYSICS TRACKER
# ═══════════════════════════════════════════════════════════════════════════
ws2 = wb.create_sheet("🔬 Italy Tracker")
ws2.sheet_view.showGridLines = False
ws2.column_dimensions["A"].width = 2

col_widths = [20,18,12,12,14,16,14,12,12,12,14,16,18,20,16]
for i, w in enumerate(col_widths, 2):
    ws2.column_dimensions[get_column_letter(i)].width = w

ws2.merge_cells("B1:P1")
t = ws2["B1"]
t.value = "🔬  MSc PHYSICS ITALY — UNIVERSITY TRACKER  |  Indian Applicant  |  2026–27"
t.font = Font(name="Calibri", bold=True, size=16, color=WHITE)
t.fill = fill(NAVY); t.alignment = align("center","center")
ws2.row_dimensions[1].height = 34

ws2.merge_cells("B2:P2")
s = ws2["B2"]
s.value = "Focus: Astrophysics | Theoretical Physics | Cosmology  |  All universities: Italy  |  🚨 Tor Vergata DEADLINE: 28 MAY 2026"
s.font = font(italic=True, size=10, color=WHITE)
s.fill = fill(BLUE_MID); s.alignment = align("center","center")
ws2.row_dimensions[2].height = 20

ws2.row_dimensions[3].height = 8

hdrs2 = ["University","Program","English?","Status","Deadline","Portal","Fee (€)","Tuition (€/yr)","Scholarship","Research Fit 🔭","Acceptance %","Visa Readiness","3-yr BSc OK?","Key Contact","Notes / Next Action"]
header_row(ws2, 4, hdrs2, NAVY, WHITE, 10, True, 2)
ws2.row_dimensions[4].height = 36

tracker_data = [
    ("🔴 Univ. of Rome Tor Vergata",
     "MSc Physics (LM-17)\nAstrophysics & Space Science",
     "✅ Yes — 100% English",
     "🚨 APPLY TODAY\n(28 May deadline)",
     "28 May 2026",
     "web.uniroma2.it\nDelphi system",
     "€30",
     "€0–€3,000\n(DSU/LazioDisco possible)",
     "LazioDisco full\nscholarship if low income",
     "★★★★★\nINAF, INFN, ASI, CMB\nDark matter, Gravitational waves",
     "75%\n(eligibility uncertain)",
     "🟡 MEDIUM\n(Need offer first)",
     "⚠️ UNCERTAIN\nConfirm with university",
     "international.qualifications\n@uniroma2.it",
     "🚨 MOST URGENT. Register on Delphi system NOW. Confirm 3-yr BSc eligibility URGENTLY."),

    ("🟡 Univ. of Ferrara",
     "MSc Physics (LM-17)\nTheoretical & Experimental",
     "✅ Yes — 100% English",
     "🟡 IN PROGRESS\n(Apply by 30 May)",
     "30 May 2026\n(Universitaly)",
     "apply.unife.it\nuniversitaly.it",
     "€20",
     "~€156/yr\n(DSU waiver possible)",
     "DSU scholarship\n(tuition waiver likely)",
     "★★★☆☆\nSolid theoretical physics\nNo dedicated astro dept",
     "80%\n(3-yr BSc accepted)",
     "🟡 MEDIUM",
     "✅ YES\n(Official call accepts it)",
     "internazionale@unife.it\nfisica@unife.it",
     "Apply at apply.unife.it (€20 fee) + Universitaly simultaneously. Interview-based evaluation."),

    ("🟡 Univ. of Bari Aldo Moro",
     "MSc Physics (LM-17)\n3 tracks incl. Astro-particle",
     "✅ Yes — 100% English",
     "🟡 IN PROGRESS\n(Before 30 Jun)",
     "30 Jun 2026",
     "apply.uniba.it\nuniversitaly.it",
     "€30",
     "~€1,400/yr\n(income-based)",
     "3 × €15,000/yr\ninternational scholarships",
     "★★★★☆\nINFN-Bari, CERN\nAstroparticle track = BEST FIT",
     "85%\n(best acceptance odds)",
     "🟢 GOOD",
     "✅ YES\n(Call language confirms)",
     "internationalstudents\n@uniba.it",
     "BEST FIT for astrophysics. Astro-particle track. INFN-Bari + CERN. Apply NOW."),

    ("🔵 Univ. of Insubria",
     "MSc Physics (LM-17)\nApplied/Experimental Physics",
     "⚠️ UNCLEAR\n(May be Italian-taught)",
     "🔵 VERIFYING\n(Confirm English first)",
     "~30 Jun 2026\n(Universitaly)",
     "uninsubria.eu\nuniversitaly.it",
     "Free",
     "~€156–€1,200/yr\n(income-based)",
     "Income-based grants",
     "★★☆☆☆\nApplied physics\nNo astrophysics group",
     "60%\n(if English track exists)",
     "🟡 MEDIUM",
     "⚠️ UNCONFIRMED",
     "segreteria.scienze\n@uninsubria.it",
     "Email dept FIRST to confirm English track. Do NOT apply until confirmed."),

    ("🟢 Univ. of Palermo",
     "MSc Physics (LM-17)\nPhysics (verify English track)",
     "⚠️ PARTLY ENGLISH\n(Verify Physics track)",
     "🟢 NOT STARTED\n(Open til 20 Jul)",
     "20 Jul 2026",
     "unipa.it\nuniversitaly.it",
     "Free",
     "~€156–€2,000/yr\n(income-based)",
     "DSU Sicily\n(possible waiver)",
     "★★☆☆☆\nConventional physics\nLimited astro research",
     "70%",
     "🟢 GOOD",
     "⚠️ NOT EXPLICIT\n(16-yr rule applies)",
     "internationalstudents\n@unipa.it",
     "Safest late option. Verify English track. Interview required. Apply UNIPA + Universitaly."),

    ("🟢 Univ. of Salerno",
     "MSc Physics (LM-17)\nDIPFIS department",
     "⚠️ LIMITED ENGLISH\n(Mostly Italian)",
     "🟢 NOT STARTED\n(Via Universitaly)",
     "Via Universitaly\n(~Jul–Aug 2026)",
     "universitaly.it\nweb.unisa.it",
     "Free",
     "~€800–€2,500/yr\n(income-based)",
     "48 non-EU MSc\nscholarships 2026/27",
     "★★☆☆☆\nTheoretical physics\nLimited astrophysics",
     "65%",
     "🟢 GOOD",
     "⚠️ NOT CONFIRMED",
     "dipfis.unisa.it\nweb.unisa.it/en/international",
     "Apply directly via Universitaly. 48 non-EU scholarships available. Verify English track."),

    ("🔵 Univ. Campania Vanvitelli",
     "MSc Physics / Math & Physics\nCaserta campus",
     "⚠️ UNCLEAR\n(English MSc unconfirmed)",
     "🔵 EVALUATING\n(Manual dept review)",
     "TBD — email dept\ndirectly",
     "international\n.unicampania.it",
     "Free",
     "~€156–€2,000/yr",
     "Income-based grants",
     "★★☆☆☆\nPhysics dept exists\nLimited astro research",
     "50%\n(depends on English)",
     "🔵 TBD",
     "⚠️ NOT CONFIRMED",
     "international\n.unicampania.it",
     "Manual evaluation. Email dept NOW: (1) English MSc? (2) 3-yr BSc ok? (3) Deadline?"),
]

status_colors = {
    "🚨": RED_LT,
    "🟡": GOLD_LIGHT,
    "🟢": GREEN_LT,
    "🔵": BLUE_LIGHT,
}
for i, row_data in enumerate(tracker_data):
    r = 5 + i
    flag = row_data[0][:2]
    bg = status_colors.get(flag, WHITE)
    for col, val in enumerate(row_data, 2):
        c = ws2.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center", wrap=True)
        c.font = font(size=9, bold=(col==2))
    ws2.row_dimensions[r].height = 70

ws2.row_dimensions[12].height = 10

# DOC CHECKLIST SECTION
section_title(ws2, 13, 2, "📋  REQUIRED DOCUMENTS CHECKLIST (per application)", 16, NAVY, WHITE, 11)
ws2.row_dimensions[13].height = 22
header_row(ws2, 14, ["Document","Category","Status","Copies","Where to Get","Notes"], NAVY, WHITE, 10, True, 2)
docs = [
    ("Passport (2+ yr validity)", "Identity", "✅ Done", "3", "Passport Seva Kendra", "Ensure min 2 yrs validity from travel date"),
    ("Passport Photos (35×45mm)", "Identity", "⏳ Pending", "20", "Photo studio", "White background, Italy spec size"),
    ("BSc Degree Certificate", "Academic", "✅ Done", "3", "Silver Oak University", "Original + certified English translation"),
    ("Official Transcripts (all sem)", "Academic", "⏳ Pending", "5", "University Registrar", "Sealed envelope — request IMMEDIATELY"),
    ("MOI Certificate", "Language", "⏳ Pending", "3", "Silver Oak University", "Medium of Instruction in English — very important for Italy"),
    ("Statement of Purpose (SOP)", "Application", "🔄 Drafting", "5", "Self-written", "Tailor per university — emphasise astrophysics interest"),
    ("CV / Resume (academic)", "Application", "✅ Done", "5", "Self-made", "Academic format, list research/projects"),
    ("LOR 1 — Physics Professor", "Application", "⏳ Pending", "5", "Professor 1", "Request NOW — 2-week lead time minimum"),
    ("LOR 2 — Project Supervisor", "Application", "⏳ Pending", "5", "Supervisor", "Academic preferred"),
    ("Bank Statement (6 months)", "Financial", "❌ Not Started", "3", "Your Bank", "~€6,000 equivalent required"),
    ("Education Loan Sanction Letter","Financial", "❌ Not Started", "3", "Bank", "After loan approval — visa essential"),
    ("Travel Insurance Certificate", "Visa", "❌ Not Started", "2", "Insurance Co.", "Min €30,000 EUR coverage — mandatory for visa"),
    ("Accommodation Proof", "Visa", "❌ Not Started", "2", "University/Landlord", "After enrollment/offer letter"),
]
for i, row_data in enumerate(docs):
    r = 15 + i
    bg = GREEN_LT if "✅" in row_data[2] else (GOLD_LIGHT if "🔄" in row_data[2] else (RED_LT if "❌" in row_data[2] else WHITE))
    for col, val in enumerate(row_data, 2):
        c = ws2.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center", wrap=True); c.font = font(size=9)
    ws2.row_dimensions[r].height = 22

ws2.freeze_panes = "B5"


# ═══════════════════════════════════════════════════════════════════════════
# SHEET 3 — UNIVERSITY TRACKER (full redesign)
# ═══════════════════════════════════════════════════════════════════════════
ws3 = wb.create_sheet("🏫 University Tracker")
ws3.sheet_view.showGridLines = False
ws3.column_dimensions["A"].width = 2

col_ws3 = [22, 14, 14, 12, 12, 10, 10, 10, 12, 12, 12, 14, 14, 20, 12, 22]
for i, w in enumerate(col_ws3, 2):
    ws3.column_dimensions[get_column_letter(i)].width = w

ws3.merge_cells("B1:Q1")
t = ws3["B1"]
t.value = "🏫  UNIVERSITY APPLICATION TRACKER  —  MSc Physics Italy  2026–27"
t.font = Font(name="Calibri", bold=True, size=16, color=WHITE)
t.fill = fill(NAVY); t.alignment = align("center","center")
ws3.row_dimensions[1].height = 34

ws3.merge_cells("B2:Q2")
s = ws3["B2"]
s.value = "Color: 🟢 Admitted  |  🟡 In Progress  |  🔴 Apply NOW  |  🔵 Evaluating  |  ⚪ Not Started"
s.font = font(italic=True, size=10, color=WHITE)
s.fill = fill(BLUE_MID); s.alignment = align("center","center")
ws3.row_dimensions[2].height = 18

ws3.row_dimensions[3].height = 8

hdrs3 = ["University","Country","Program","Deadline","App Fee","IELTS?","MOI OK?","Submitted?","SOP Status","LOR Status","CV Status","Offer Status","Scholarship","Expected Decision","Priority","Notes / Next Action"]
header_row(ws3, 4, hdrs3, NAVY, WHITE, 10, True, 2)
ws3.row_dimensions[4].height = 36

uni_tracker = [
    ("Univ. of Rome Tor Vergata","Italy","MSc Physics — Astrophysics","28-May-26","€30","No","Yes","🔴 NOT YET\n→ APPLY TODAY","Needed","Needed","Done","Pending","LazioDisco/DSU","Jun 2026","🚨 P1 CRITICAL","Register Delphi IMMEDIATELY. 6 days left."),
    ("Univ. of Ferrara","Italy","MSc Physics (LM-17)","30-May-26","€20","No","Yes","🟡 IN PROGRESS\n→ Apply.unife.it","Submit Now","Submit Now","Done","Pending","DSU waiver","Jul 2026","🔴 P1 URGENT","Pay €20 on apply.unife.it + Universitaly"),
    ("Univ. of Bari Aldo Moro","Italy","MSc Physics — Astro-particle","30-Jun-26","€30","No","Yes","🟡 NOT YET\n→ apply.uniba.it","Draft","Needed","Done","Pending","€15,000/yr ×3","Jul 2026","🔴 P2 HIGH","Best astro-particle fit. Apply before 30 Jun."),
    ("Univ. of Insubria","Italy","MSc Physics (LM-17)","~30-Jun-26","Free","No","Yes","🔵 VERIFYING","On hold","On hold","Done","Pending","Income-based","Aug 2026","🟡 P2 MEDIUM","Confirm English track first"),
    ("Univ. of Palermo","Italy","MSc Physics (LM-17)","20-Jul-26","Free","No","Yes","⚪ NOT STARTED","Needed","Needed","Done","Pending","DSU Sicily","Aug 2026","🟡 P3 MEDIUM","Verify English track. Safest late option."),
    ("Univ. of Salerno","Italy","MSc Physics (LM-17)","Via Universitaly","Free","No","Yes","⚪ NOT STARTED","Needed","Needed","Done","Pending","48 non-EU grants","Aug 2026","🟢 P3 BACKUP","Apply via Universitaly. Verify English."),
    ("Univ. Campania Vanvitelli","Italy","MSc Physics (Caserta)","TBD","Free","No","Yes","🔵 EVALUATING","On hold","On hold","Done","Pending","Income-based","TBD","🔵 P3 EVALUATE","Email dept. Manual evaluation process."),
]
status_bg3 = {
    "🚨": RED_LT, "🔴": ORANGE_LT, "🟡": GOLD_LIGHT, "🟢": GREEN_LT, "🔵": BLUE_LIGHT, "⚪": WHITE
}
for i, row_data in enumerate(uni_tracker):
    r = 5 + i
    prio = row_data[14]
    if "🚨" in prio: bg = RED_LT
    elif "🔴" in prio: bg = ORANGE_LT
    elif "🟡" in prio: bg = GOLD_LIGHT
    elif "🟢" in prio: bg = GREEN_LT
    elif "🔵" in prio: bg = BLUE_LIGHT
    else: bg = WHITE
    for col, val in enumerate(row_data, 2):
        c = ws3.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center", wrap=True); c.font = font(size=9, bold=(col==2))
    ws3.row_dimensions[r].height = 42

ws3.row_dimensions[12].height = 10

# PIPELINE
section_title(ws3, 13, 2, "📊  APPLICATION STAGE PIPELINE", 17, NAVY, WHITE, 11)
ws3.row_dimensions[13].height = 22
pipeline_hdrs = ["University","Research ✓","SOP Draft ✓","SOP Final ✓","LOR Sent ✓","Documents ✓","App Submitted ✓","Universitaly ✓","Fee Paid ✓","Offer Recv'd ✓","Scholarship ✓","Visa Ready ✓","Notes"]
header_row(ws3, 14, pipeline_hdrs, GRAY_DARK, WHITE, 9, True, 2)

pipeline_data = [
    ("Tor Vergata","✅","❌","❌","❌","❌","❌","❌","❌","❌","❌","❌","Register Delphi URGENTLY"),
    ("Ferrara",    "✅","🔄","❌","❌","⏳","🔄","⏳","⏳","❌","❌","❌","Apply.unife.it active"),
    ("Bari",       "✅","❌","❌","❌","❌","❌","❌","❌","❌","❌","❌","Start application now"),
    ("Insubria",   "✅","❌","❌","❌","❌","❌","❌","❌","❌","❌","❌","Await English confirmation"),
    ("Palermo",    "✅","❌","❌","❌","❌","❌","❌","❌","❌","❌","❌","Verify English track"),
    ("Salerno",    "✅","❌","❌","❌","❌","❌","❌","❌","❌","❌","❌","Via Universitaly"),
    ("Campania",   "✅","❌","❌","❌","❌","❌","❌","❌","❌","❌","❌","Email dept directly"),
]
for i, row_data in enumerate(pipeline_data):
    r = 15 + i
    bg = GRAY_LIGHT if i%2 else WHITE
    for col, val in enumerate(row_data, 2):
        c = ws3.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("center","center"); c.font = font(size=10)
    ws3.row_dimensions[r].height = 22

ws3.row_dimensions[22].height = 10

# INTERVIEW / PRE-ENROLLMENT TRACKING
section_title(ws3, 23, 2, "🎤  INTERVIEW & PRE-ENROLLMENT TRACKING", 17, PURPLE, WHITE, 11)
header_row(ws3, 24, ["University","Interview Required?","Interview Format","Interview Date","Pre-Enrollment Step","Interview Notes","Result"], GRAY_DARK, WHITE, 9, True, 2)
interview_data = [
    ("Tor Vergata","Possible","Academic evaluation","TBD — after registration","Register Delphi system","Confirm eligibility first","Pending"),
    ("Ferrara","Yes","Interview for qualification","After application review","apply.unife.it + Universitaly","3-yr BSc evaluation interview","Pending"),
    ("Bari Aldo Moro","Yes","Academic/document review","After application","apply.uniba.it + Universitaly","Top-ranked students get scholarships","Pending"),
    ("Insubria","Unknown","TBD","TBD","Universitaly pre-enrolment","Pending English confirmation","On hold"),
    ("Palermo","Yes","In program language","After application","UNIPA portal + Universitaly","Confirm English interview option","Not started"),
    ("Salerno","Unknown","TBD","TBD","Universitaly submission","Verify English track","Not started"),
    ("Campania Vanvitelli","Yes","Manual dept evaluation","TBD","Email department directly","Ask for evaluation process","Not started"),
]
for i, row_data in enumerate(interview_data):
    r = 25 + i
    bg = GRAY_LIGHT if i%2 else WHITE
    for col, val in enumerate(row_data, 2):
        c = ws3.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center", wrap=True); c.font = font(size=9)
    ws3.row_dimensions[r].height = 24

ws3.freeze_panes = "B5"


# ═══════════════════════════════════════════════════════════════════════════
# SHEET 4 — APPLICATION EXPENSES
# ═══════════════════════════════════════════════════════════════════════════
ws4 = wb.create_sheet("💸 App Expenses")
ws4.sheet_view.showGridLines = False
ws4.column_dimensions["A"].width = 2
for i, w in enumerate([14,20,16,14,14,14,12,14,12,18], 2):
    ws4.column_dimensions[get_column_letter(i)].width = w

ws4.merge_cells("B1:K1")
t = ws4["B1"]
t.value = "💸  APPLICATION EXPENSE TRACKER — All Pre-Departure Costs  |  2026–27"
t.font = Font(name="Calibri", bold=True, size=16, color=WHITE)
t.fill = fill(NAVY); t.alignment = align("center","center")
ws4.row_dimensions[1].height = 34

ws4.row_dimensions[2].height = 8

# KPI row
kpi_exp = [
    ("💶 Total\nPlanned (INR)","₹2,11,300","all categories",   NAVY,   BLUE_MID, BLUE_LIGHT),
    ("✅ Total\nPaid (INR)",   "₹1,870",   "Ferrara €20 fee",  NAVY,   GREEN,    GREEN_LT),
    ("📋 Remaining\n(INR)",   "₹2,09,430","before departure",  NAVY,   ORANGE,   ORANGE_LT),
    ("🔴 URGENT\nFees Due",   "€60",      "Bari + Tor Vergata",NAVY,   RED,      RED_LT),
    ("📊 Expenses\nLogged",   "14",       "line items",        NAVY,   GRAY_MID, GRAY_LIGHT),
]
for j, (lab, val, unit, lc, vc, bg_k) in enumerate(kpi_exp):
    kpi_block(ws4, 3, 2+j*2, lab, val, unit, lc, vc, bg_k, 2)

ws4.row_dimensions[3].height = 18
ws4.row_dimensions[4].height = 34
ws4.row_dimensions[5].height = 18
ws4.row_dimensions[6].height = 8

section_title(ws4, 7, 2, "📋  EXPENSE LOG", 11, NAVY, WHITE, 11)
ws4.row_dimensions[7].height = 22
header_row(ws4, 8, ["Date","University / Description","Category","Planned (INR)","Actual (INR)","Payment Mode","Receipt No.","Notes","Status"], NAVY, WHITE, 10, True, 2)
ws4.row_dimensions[8].height = 20

exp_data = [
    ("22-May-26","Univ. of Ferrara — App Fee",       "Application Fee", 1870,  1870, "Online / Debit","UNIFE-001", "€20 paid on apply.unife.it",    "✅ PAID"),
    ("28-May-26","Univ. of Rome Tor Vergata — App Fee","Application Fee",2805, 0,    "Online",        "—",        "€30 — Apply TODAY",             "🔴 DUE NOW"),
    ("30-Jun-26","Univ. of Bari Aldo Moro — App Fee","Application Fee", 2805,  0,    "Online",        "—",        "€30 on apply.uniba.it",         "🟡 Planned"),
    ("TBD",      "IELTS Registration (if needed)",  "Test Fee",         18000, 0,    "Debit Card",    "—",        "Not req for Italian unis w/ MOI","🔵 Optional"),
    ("ASAP",     "Official Transcripts",            "Document Cost",    1500,  0,    "DD/Demand Draft","—",       "Sealed envelope from registrar","⏳ Needed ASAP"),
    ("ASAP",     "MOI Certificate",                 "Document Cost",    200,   0,    "Cash",          "—",        "From Silver Oak University",    "⏳ Needed ASAP"),
    ("ASAP",     "Transcript Translation (certified)","Translation",    3000,  0,    "Online",        "—",        "Certified English translation",  "🟡 Planned"),
    ("ASAP",     "Document Notarization",           "Notarization",     2000,  0,    "Cash",          "—",        "Notary / apostille if required", "🟡 Planned"),
    ("ASAP",     "Courier — Document copies",       "Courier",          2500,  0,    "Online",        "—",        "DHL Express",                   "🟡 Planned"),
    ("Aug-26",   "Italian D-Type Student Visa Fee", "Visa Fee",         11000, 0,    "DD",            "—",        "VFS Global Italy",              "🔵 Future"),
    ("Aug-26",   "VFS Appointment + Courier",       "VFS Charges",      3800,  0,    "Online",        "—",        "VFS appointment + passport ret.","🔵 Future"),
    ("Aug-26",   "Travel Health Insurance",         "Insurance",        15000, 0,    "Online",        "—",        "Min €30,000 coverage — mandatory","🔵 Future"),
    ("Sep-26",   "Flight Ticket (Mumbai → Italy)",  "Travel",           65000, 0,    "Card",          "—",        "Book early after visa received", "🔵 Future"),
    ("On arrival","Accommodation Deposit",          "Accommodation",    60000, 0,    "Bank Transfer",  "—",       "1–2 months rent",               "🔵 Future"),
    ("On arrival","Permesso di Soggiorno Kit",      "Residence Permit", 5500,  0,    "Post Office",   "—",        "Kit + fee at Tabacchi/Post",     "🔵 Future"),
    ("On arrival","Emergency Cash Buffer",          "Emergency",        20000, 0,    "Cash",          "—",        "EUR 200 cash on hand",          "🔵 Future"),
]

status_bg4 = {"✅": GREEN_LT, "🔴": RED_LT, "🟡": GOLD_LIGHT, "⏳": ORANGE_LT, "🔵": BLUE_LIGHT}
for i, row_data in enumerate(exp_data):
    r = 9 + i
    flag = row_data[-1][:2]
    bg = status_bg4.get(flag, WHITE)
    for col, val in enumerate(row_data, 2):
        c = ws4.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center", wrap=True); c.font = font(size=10)
        if col in [5,6] and isinstance(val, (int,float)):
            c.number_format = "#,##0"
    ws4.row_dimensions[r].height = 22

# TOTALS
r_total = 9 + len(exp_data)
ws4.row_dimensions[r_total].height = 22
set_cell(ws4, r_total, 2, "TOTAL", bold=True, size=11, fill_color=NAVY, color=WHITE, border=thin_border())
ws4.merge_cells(start_row=r_total, start_column=3, end_row=r_total, end_column=4)
c = ws4.cell(row=r_total, column=3, value="All Expenses")
c.fill = fill(NAVY); c.font = font(bold=True, size=11, color=WHITE); c.border = thin_border()
for col, formula in [(5, f"=SUM(E9:E{r_total-1})"), (6, f"=SUM(F9:F{r_total-1})")]:
    c = ws4.cell(row=r_total, column=col, value=formula)
    c.fill = fill(NAVY); c.font = font(bold=True, size=11, color=WHITE)
    c.border = thin_border(); c.number_format = "#,##0"

ws4.row_dimensions[r_total+1].height = 10

# FINANCIAL STRESS INDICATOR
section_title(ws4, r_total+2, 2, "📊  FINANCIAL STRESS INDICATOR & COST SUMMARY", 11, PURPLE, WHITE, 11)
stress_rows = [
    ("Application Fees Due Now (Bari + Tor Vergata)", "€60", "~₹5,610", "🔴 DUE IMMEDIATELY", RED_LT),
    ("Total Application Fees (all 7 unis)", "€80", "~₹7,480", "🟡 Manageable", GOLD_LIGHT),
    ("Pre-departure Total (excl. tuition)", "~₹2.1L", "€2,250", "🟡 Plan in advance", GOLD_LIGHT),
    ("First Year Total (tuition + living)", "~₹8–12L", "€8,500–13,000", "🟡 Loan covers", GOLD_LIGHT),
    ("Emergency Reserve Required", "₹50,000", "€535", "✅ Build immediately", GREEN_LT),
    ("Financial Stress Level", "MEDIUM", "Manageable with loan", "✅ Loan-covered", GREEN_LT),
]
header_row(ws4, r_total+3, ["Item","Amount (EUR)","Amount (INR)","Status"], GRAY_DARK, WHITE, 9, True, 2)
for i, (item, eur, inr, status, bg) in enumerate(stress_rows):
    r = r_total + 4 + i
    for col, val in enumerate([item, eur, inr, status], 2):
        c = ws4.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center"); c.font = font(size=10)
    ws4.row_dimensions[r].height = 22

ws4.row_dimensions[r_total+10].height = 10

# PAYMENT STATUS
section_title(ws4, r_total+11, 2, "📆  PAYMENT STATUS TRACKER", 11, TEAL, WHITE, 11)
header_row(ws4, r_total+12, ["Payment","Amount","Due Date","Payment Method","Status"], GRAY_DARK, WHITE, 9, True, 2)
payment_track = [
    ("Ferrara Application Fee", "€20 (₹1,870)", "22 May 2026", "Online / apply.unife.it", "✅ PAID"),
    ("Tor Vergata Application Fee", "€30 (₹2,805)", "28 May 2026", "Delphi system", "🔴 DUE IN 6 DAYS"),
    ("Bari Application Fee", "€30 (₹2,805)", "By 30 Jun 2026", "apply.uniba.it", "🟡 Upcoming"),
    ("Palermo Application Fee", "Free", "By 20 Jul 2026", "UNIPA portal", "🟢 Free"),
    ("Salerno Application Fee", "Free", "Via Universitaly", "Universitaly", "🟢 Free"),
    ("Visa Application Fee", "~₹11,000", "Aug 2026", "VFS Global", "🔵 Future"),
]
for i, row_data in enumerate(payment_track):
    r = r_total + 13 + i
    flag = row_data[-1][:2]
    bg = status_bg4.get(flag, WHITE)
    for col, val in enumerate(row_data, 2):
        c = ws4.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center"); c.font = font(size=10)
    ws4.row_dimensions[r].height = 22

ws4.freeze_panes = "B9"


# ═══════════════════════════════════════════════════════════════════════════
# SHEET 5 — DAILY UPDATE + CALENDAR INTEGRATION
# ═══════════════════════════════════════════════════════════════════════════
ws5 = wb.create_sheet("📅 Daily Updates")
ws5.sheet_view.showGridLines = False
ws5.column_dimensions["A"].width = 2
for i, w in enumerate([14,22,22,14,12,14,22], 2):
    ws5.column_dimensions[get_column_letter(i)].width = w

ws5.merge_cells("B1:H1")
t = ws5["B1"]
t.value = "📅  DAILY UPDATE TRACKER + GOOGLE CALENDAR INTEGRATION GUIDE"
t.font = Font(name="Calibri", bold=True, size=15, color=WHITE)
t.fill = fill(NAVY); t.alignment = align("center","center")
ws5.row_dimensions[1].height = 30

ws5.row_dimensions[2].height = 8
section_title(ws5, 3, 2, "📋  TASK & REMINDER LOG — Update Daily (5 minutes)", 8, NAVY, WHITE, 11)
ws5.row_dimensions[3].height = 22

header_row(ws5, 4, ["Date","Task / Action","Category","Priority","Status","Deadline","Notes"], NAVY, WHITE, 10, True, 2)
ws5.row_dimensions[4].height = 20

daily_tasks = [
    ("22-May-26","Register on Delphi (web.uniroma2.it) — Tor Vergata","Application","🚨 CRITICAL","❌ Not Done","28-May-26","MUST DO TODAY — 6 days to deadline"),
    ("22-May-26","Email tor vergata: confirm 3-yr BSc eligibility","Application","🚨 CRITICAL","❌ Not Done","28-May-26","Email: international.qualifications@uniroma2.it"),
    ("22-May-26","Start Ferrara app on apply.unife.it (pay €20)","Application","🔴 URGENT","❌ Not Done","30-May-26","Pay €20 — apply.unife.it"),
    ("22-May-26","Submit Universitaly pre-enrolment for Tor Vergata","Application","🔴 URGENT","❌ Not Done","28-May-26","universitaly.it"),
    ("22-May-26","Submit Universitaly pre-enrolment for Ferrara","Application","🔴 URGENT","❌ Not Done","30-May-26","universitaly.it — Physics deadline"),
    ("23-May-26","Email Insubria — confirm English track","Application","🟡 HIGH","❌ Not Done","30-May-26","segreteria.scienze@uninsubria.it"),
    ("23-May-26","Email Campania Vanvitelli — confirm English MSc","Application","🟡 HIGH","❌ Not Done","25-May-26","international.unicampania.it"),
    ("24-May-26","Request official transcripts from Silver Oak","Documents","🟡 HIGH","❌ Not Done","ASAP","Sealed envelope required for all applications"),
    ("24-May-26","Request MOI certificate from Silver Oak","Documents","🟡 HIGH","❌ Not Done","ASAP","Medium of Instruction in English"),
    ("25-May-26","Draft SOP — Astrophysics / Cosmology focus","Application","🟡 HIGH","🔄 Drafting","28-May-26","Tailor per university"),
    ("26-May-26","Email LOR request — Physics Professor 1","LORs","🟡 HIGH","❌ Not Done","ASAP","2-week lead time minimum"),
    ("26-May-26","Email LOR request — Project Supervisor","LORs","🟡 HIGH","❌ Not Done","ASAP","Academic format preferred"),
    ("27-May-26","Prepare bank statement (₹5.6L / €6,000 equiv.)","Financial","🟡 HIGH","❌ Not Done","Before visa","6 months statement required for visa"),
    ("01-Jun-26","Apply Bari Aldo Moro on apply.uniba.it","Application","🔴 HIGH","❌ Not Done","30-Jun-26","Astroparticle track — best research fit"),
    ("05-Jun-26","Verify English track at Palermo & Salerno","Application","🟡 MEDIUM","❌ Not Done","15-Jun-26","Email international offices"),
    ("15-Jun-26","Apply Palermo (UNIPA portal + Universitaly)","Application","🟡 MEDIUM","❌ Not Done","20-Jul-26","After English confirmation"),
    ("20-Jun-26","Apply Salerno via Universitaly","Application","🟡 MEDIUM","❌ Not Done","Jul-26","Direct Universitaly route"),
    ("01-Jul-26","Research DSU/Ergo scholarship requirements","Scholarship","🟢 LOW","❌ Not Done","Sep-26","Auto-applied after enrollment in Italy"),
    ("01-Aug-26","Begin visa document preparation","Visa","🔵 FUTURE","❌ Not Done","Aug-26","After receiving offer letter"),
    ("15-Aug-26","Book VFS Global appointment (Italy visa)","Visa","🔵 FUTURE","❌ Not Done","Aug-26","Book 6–8 weeks in advance"),
]
status_bg5 = {"🚨": RED_LT, "🔴": ORANGE_LT, "🟡": GOLD_LIGHT, "🟢": GREEN_LT, "🔵": BLUE_LIGHT}
for i, row_data in enumerate(daily_tasks):
    r = 5 + i
    prio = row_data[3]
    flag = prio[:2]
    bg = status_bg5.get(flag, WHITE)
    for col, val in enumerate(row_data, 2):
        c = ws5.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center", wrap=True); c.font = font(size=10)
    ws5.row_dimensions[r].height = 28

ws5.row_dimensions[5+len(daily_tasks)].height = 10

# GOOGLE CALENDAR GUIDE
r_guide = 5 + len(daily_tasks) + 1
section_title(ws5, r_guide, 2, "📱  HOW TO CONNECT THIS WORKBOOK WITH GOOGLE CALENDAR", 8, TEAL, WHITE, 12)
ws5.row_dimensions[r_guide].height = 24

guide_items = [
    ("METHOD 1 — Manual Export", "EASY", "Copy key deadlines below and paste as Google Calendar events manually. Use the 'Export to .ics' format if available.","✅ Recommended for non-technical users"),
    ("METHOD 2 — Google Sheets + Apps Script", "MEDIUM", "Transfer this tracker to Google Sheets. Use Google Apps Script (Extensions > Apps Script) to auto-create Calendar events from deadline cells. Free tutorial: developers.google.com/apps-script/samples/automations/calendar-reminders","✅ Best automation option"),
    ("METHOD 3 — Zapier / Make.com Integration", "ADVANCED", "Use Zapier: Trigger = new row in Google Sheets, Action = create Google Calendar event. Automates reminders when you log a new task in the sheet.","✅ Most powerful — €0 on free tier"),
    ("METHOD 4 — Manual .ics File", "EASY", "Create a .ics calendar file from any deadline list using apps like ical.link or ICS Calendar Maker. Import directly into Google Calendar.","✅ One-time setup per cycle"),
]

header_row(ws5, r_guide+1, ["Method","Difficulty","How To Do It","Recommendation"], GRAY_DARK, WHITE, 9, True, 2)
for i, row_data in enumerate(guide_items):
    r = r_guide + 2 + i
    bg = TEAL_LT if i%2 else WHITE
    for col, val in enumerate(row_data, 2):
        c = ws5.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center", wrap=True); c.font = font(size=10)
    ws5.row_dimensions[r].height = 42

r_key = r_guide + 6
ws5.row_dimensions[r_key].height = 10
section_title(ws5, r_key+1, 2, "📆  KEY CALENDAR DATES TO ADD TO GOOGLE CALENDAR NOW", 8, PURPLE, WHITE, 11)
header_row(ws5, r_key+2, ["Event","Date","Reminder (days before)","Notes"], GRAY_DARK, WHITE, 9, True, 2)
cal_dates = [
    ("🚨 TOR VERGATA Application Deadline",     "28 May 2026", "1 day before",  "Register Delphi NOW — 6 days left as of today"),
    ("🔴 FERRARA Universitaly Deadline",         "30 May 2026", "2 days before", "Apply.unife.it + Universitaly simultaneously"),
    ("🔴 BARI ALDO MORO Application Deadline",   "30 Jun 2026", "7 days before", "Apply.uniba.it + Universitaly"),
    ("🟡 PALERMO Application Deadline",          "20 Jul 2026", "7 days before", "UNIPA portal + Universitaly"),
    ("📋 DOCUMENT CHECK (transcripts, MOI, SOP)","01 Jun 2026", "1 week before", "All docs ready before applying any university"),
    ("🎓 VISA PREP START",                       "01 Aug 2026", "3 days before", "After receiving offer letter from any university"),
    ("🛂 VFS APPOINTMENT BOOKING",               "15 Aug 2026", "7 days before", "Book Italy D-Type visa appointment VFS Global"),
    ("📋 SCHOLARSHIP RESEARCH",                  "01 Sep 2026", "2 weeks before","DSU/Ergo scholarships — apply after enrollment"),
]
for i, row_data in enumerate(cal_dates):
    r = r_key + 3 + i
    bg = RED_LT if "🚨" in row_data[0] else (ORANGE_LT if "🔴" in row_data[0] else (GOLD_LIGHT if "🟡" in row_data[0] else (GREEN_LT if "🎓" in row_data[0] else BLUE_LIGHT)))
    for col, val in enumerate(row_data, 2):
        c = ws5.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center", wrap=True); c.font = font(size=10, bold=(col==2))
    ws5.row_dimensions[r].height = 24

ws5.freeze_panes = "B5"


# ═══════════════════════════════════════════════════════════════════════════
# SHEET 6 — IELTS TRACKER (improved)
# ═══════════════════════════════════════════════════════════════════════════
ws6 = wb.create_sheet("📝 IELTS Tracker")
ws6.sheet_view.showGridLines = False
ws6.column_dimensions["A"].width = 2
for i, w in enumerate([20,12,10,10,10,12,12,12,12,14,14,16], 2):
    ws6.column_dimensions[get_column_letter(i)].width = w

ws6.merge_cells("B1:M1")
t = ws6["B1"]
t.value = "📝  IELTS / ENGLISH PROFICIENCY TRACKER — MSc Physics Italy 2026–27"
t.font = Font(name="Calibri", bold=True, size=15, color=WHITE)
t.fill = fill(NAVY); t.alignment = align("center","center")
ws6.row_dimensions[1].height = 30

ws6.merge_cells("B2:M2")
s = ws6["B2"]
s.value = "💡 KEY INSIGHT: Italian universities generally DO NOT require IELTS if your degree was taught in English. Get a MOI certificate from Silver Oak instead — saves ₹18,000."
s.font = font(italic=True, size=10, color=WHITE)
s.fill = fill(TEAL); s.alignment = align("center","center")
ws6.row_dimensions[2].height = 22

ws6.row_dimensions[3].height = 8

section_title(ws6, 4, 2, "📊  MY IELTS SCORES (Update when attempted)", 13, NAVY, WHITE, 11)
header_row(ws6, 5, ["Component","Requirement","My Score","Status","Gap","Notes"], NAVY, WHITE, 10, True, 2)
ielts_scores = [
    ("Overall",   "6.5–7.0", "Not attempted yet", "Not Attempted", "Target 7.0", "Only needed for non-Italian universities"),
    ("Listening", "6.5",     "Not attempted yet", "Not Attempted", "—",          "Practice: BBC podcasts, TED talks"),
    ("Reading",   "6.5",     "Not attempted yet", "Not Attempted", "—",          "Practice: academic articles daily"),
    ("Writing",   "6.0",     "Not attempted yet", "Not Attempted", "—",          "Practice Task 1 (graphs) + Task 2 (essays)"),
    ("Speaking",  "6.0",     "Not attempted yet", "Not Attempted", "—",          "Practice: describe research, academic topics"),
]
for i, row_data in enumerate(ielts_scores):
    r = 6 + i
    bg = GRAY_LIGHT if i%2 else WHITE
    for col, val in enumerate(row_data, 2):
        c = ws6.cell(row=r, column=col, value=val); c.fill = fill(bg)
        c.border = thin_border(); c.alignment = align("left","center"); c.font = font(size=10)
    ws6.row_dimensions[r].height = 22

ws6.row_dimensions[11].height = 10

section_title(ws6, 12, 2, "🏫  UNIVERSITY-WISE ENGLISH REQUIREMENTS", 13, NAVY, WHITE, 11)
header_row(ws6, 13, ["University","Country","Min Overall","Min Band","IELTS Required?","MOI Accepted?","Waiver?","Decision","Fee (INR)","Exam Date","Score Received","Notes"], NAVY, WHITE, 10, True, 2)
ielts_unis = [
    ("Tor Vergata", "Italy", "No req", "—", "No", "Yes", "Yes", "✅ MOI Accepted", "₹0", "—", "—", "English-medium degree = MOI sufficient"),
    ("Ferrara",     "Italy", "No req", "—", "No", "Yes", "Yes", "✅ MOI Accepted", "₹0", "—", "—", "English program — MOI from Silver Oak"),
    ("Bari Aldo Moro","Italy","No req","—","No", "Yes", "Yes", "✅ MOI Accepted", "₹0", "—", "—", "100% English MSc — MOI ok"),
    ("Insubria",    "Italy", "No req", "—", "No", "Yes", "Yes", "✅ MOI Accepted", "₹0", "—", "—", "If English track confirmed"),
    ("Palermo",     "Italy", "No req", "—", "No", "Yes", "Yes", "✅ MOI Accepted", "₹0", "—", "—", "Verify English track first"),
    ("Salerno",     "Italy", "No req", "—", "No", "Yes", "Yes", "✅ MOI Accepted", "₹0", "—", "—", "If English track confirmed"),
    ("Campania",    "Italy", "No req", "—", "No", "Yes", "Yes", "✅ MOI Accepted", "₹0", "—", "—", "If English MSc confirmed"),
]
for i, row_data in enumerate(ielts_unis):
    r = 14 + i
    bg = GREEN_LT if "✅" in row_data[7] else (GOLD_LIGHT if "🟡" in row_data[7] else WHITE)
    for col, val in enumerate(row_data, 2):
        c = ws6.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center"); c.font = font(size=9)
    ws6.row_dimensions[r].height = 22

ws6.row_dimensions[21].height = 10

section_title(ws6, 22, 2, "📌  MOI CERTIFICATE — MOST IMPORTANT LANGUAGE DOCUMENT", 13, TEAL, WHITE, 11)
moi_guide = [
    ("What is MOI?", "Medium of Instruction certificate — certifies your BSc degree was taught in English", ""),
    ("Where to get it?", "Registrar's Office at Silver Oak University, Ahmedabad", ""),
    ("How many copies?", "Request minimum 5 copies — 1 per university application", ""),
    ("Cost?", "Usually ₹100–₹200 per copy", ""),
    ("Timeline?", "Request IMMEDIATELY — can take 3–7 working days", ""),
    ("Format?", "On university letterhead, signed by Registrar/Principal, with stamp", ""),
    ("Why critical?", "Without IELTS or MOI, Italian universities CANNOT verify English proficiency", "🚨 GET THIS ASAP"),
]
header_row(ws6, 23, ["Item","Details","Action"], GRAY_DARK, WHITE, 9, True, 2)
for i, row_data in enumerate(moi_guide):
    r = 24 + i
    bg = RED_LT if "🚨" in row_data[2] else (TEAL_LT if i%2 else WHITE)
    for col, val in enumerate(row_data, 2):
        c = ws6.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center", wrap=True); c.font = font(size=10, bold=(col==2))
    ws6.row_dimensions[r].height = 22


# ═══════════════════════════════════════════════════════════════════════════
# SHEET 7 — SCHOLARSHIPS (improved)
# ═══════════════════════════════════════════════════════════════════════════
ws7 = wb.create_sheet("🏆 Scholarships")
ws7.sheet_view.showGridLines = False
ws7.column_dimensions["A"].width = 2
for i, w in enumerate([22,16,14,12,12,14,16,10,10,10,12,18], 2):
    ws7.column_dimensions[get_column_letter(i)].width = w

ws7.merge_cells("B1:M1")
t = ws7["B1"]
t.value = "🏆  SCHOLARSHIP TRACKER — DSU / ERGO / Merit / Government / University Grants"
t.font = Font(name="Calibri", bold=True, size=15, color=WHITE)
t.fill = fill(NAVY); t.alignment = align("center","center")
ws7.row_dimensions[1].height = 30

ws7.merge_cells("B2:M2")
s = ws7["B2"]
s.value = "💡 DSU Italy (need-based) is the BEST option — can cover full tuition + €5,000/yr living allowance. Apply AFTER enrollment. Bari has 3 × €15,000/yr scholarships for international MSc students."
s.font = font(italic=True, size=10, color=WHITE)
s.fill = fill(TEAL); s.alignment = align("center","center", wrap=True)
ws7.row_dimensions[2].height = 26

ws7.row_dimensions[3].height = 8

section_title(ws7, 4, 2, "📋  SCHOLARSHIP DATABASE", 13, NAVY, WHITE, 11)
header_row(ws7, 5, ["Scholarship","Provider","Country/Univ","Type","Deadline","Docs Required","Amount (EUR)","Probability","Applied?","Status","Priority","Notes"], NAVY, WHITE, 10, True, 2)
ws7.row_dimensions[5].height = 22

scholarships = [
    ("Bari €15,000/yr (×3 seats)","Univ. of Bari","Italy/Bari","Merit/Need","With application","Grades, SOP, financial docs","€15,000/yr","85%","No","🔴 Apply NOW","🚨 P1 CRITICAL","3 international MSc scholarships. Apply with Bari application."),
    ("DSU Scholarship (Italy)","Regional DSU bodies","Italy","Need-based","Sep–Oct 2026","ISEE equivalence, income docs","Full tuition + €4,000–5,000/yr","80%","No","🟡 Planned","🔴 P1 HIGH","Best scholarship. Automatic after enrollment. Low income = high chance."),
    ("LazioDisco (Tor Vergata)","LazioDisco Roma","Italy/Rome","Need-based","Oct 2026","Income proof, enrollment","€0 tuition + €2,000–6,000/yr","75%","No","🟡 Planned","🔴 P1 HIGH","Apply after enrollment at Tor Vergata. Need-based = high probability."),
    ("DSU Sicily (Palermo)","DSU Sicilia","Italy/Palermo","Need-based","Sep 2026","Income proof, enrollment","Tuition waiver + living","70%","No","🟡 Planned","🟡 P2 MEDIUM","Regional scholarship for Palermo enrollment."),
    ("UNISA Non-EU Grant","Univ. of Salerno","Italy/Salerno","Need-based","Sep 2026","Enrollment, income proof","Partial to full tuition","65%","No","🟡 Research","🟡 P2 MEDIUM","48 non-EU master scholarships for 2026/27."),
    ("ICCR Scholarship","Govt of India","Any Europe","Govt full fund","Mar 2027","Full application","Full funding","30%","No","🔵 Next Cycle","🟢 P3 NEXT CYCLE","Apply Jan–Mar 2027 for next cycle. Very competitive."),
    ("DAAD Scholarship","Germany","Germany only","Merit","Nov 2026","Full application","€850/month","40%","No","🔵 Research","🟢 P3 BACKUP","Only relevant if applying German universities."),
    ("OeAD Scholarship","Austria","Austria only","Govt","Mar 2027","Full docs","€1,100/month","35%","No","🔵 Next Cycle","🟢 P3 NEXT CYCLE","Austrian govt grant — next cycle."),
    ("ERGO Scholarship","Region Italy","Italy","Need-based","Oct 2026","Income, enrollment","€2,000–5,000/yr","70%","No","🟡 Planned","🟡 P2 MEDIUM","Regional welfare scholarships across Italy."),
]
sch_colors = {"🚨": RED_LT, "🔴": ORANGE_LT, "🟡": GOLD_LIGHT, "🟢": GREEN_LT, "🔵": BLUE_LIGHT}
for i, row_data in enumerate(scholarships):
    r = 6 + i
    prio = row_data[10]
    flag = prio[:2]
    bg = sch_colors.get(flag, WHITE)
    for col, val in enumerate(row_data, 2):
        c = ws7.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center", wrap=True); c.font = font(size=9)
    ws7.row_dimensions[r].height = 36

ws7.row_dimensions[15].height = 10

section_title(ws7, 16, 2, "💡  SCHOLARSHIP STRATEGY — STEP BY STEP", 13, TEAL, WHITE, 11)
strategy = [
    ("STEP 1","Apply to Bari Aldo Moro NOW","The scholarship application is part of the university application. 3 seats × €15,000/yr. Best shot.","Immediate"),
    ("STEP 2","Get enrolled at ANY Italian university first","DSU/LazioDisco/ERGO scholarships are applied AFTER enrollment — you need acceptance first.","Jul–Aug 2026"),
    ("STEP 3","Prepare DSU income documents","DSU uses your family's Indian income. Low declared income = very high probability of getting the award.","Jul 2026"),
    ("STEP 4","Apply for regional scholarship at your enrolled university","Each region has its own welfare office (DSU/ESU/ADISU). Apply within first 2 weeks of enrollment.","Sep–Oct 2026"),
    ("STEP 5","Track ICCR for next application cycle","India's ICCR scholarship is highly prestigious and covers all costs. Apply in Jan 2027 for 2027–28.","Jan 2027"),
]
header_row(ws7, 17, ["Step","Action","Details","Timeline"], GRAY_DARK, WHITE, 9, True, 2)
for i, row_data in enumerate(strategy):
    r = 18 + i
    bg = TEAL_LT if i%2 else WHITE
    for col, val in enumerate(row_data, 2):
        c = ws7.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center", wrap=True); c.font = font(size=10, bold=(col==2))
    ws7.row_dimensions[r].height = 32


# ═══════════════════════════════════════════════════════════════════════════
# SHEET 8 — VISA & IMMIGRATION (improved)
# ═══════════════════════════════════════════════════════════════════════════
ws8 = wb.create_sheet("🛂 Visa & Immigration")
ws8.sheet_view.showGridLines = False
ws8.column_dimensions["A"].width = 2
for i, w in enumerate([22,14,14,14,12,12,10,12,18], 2):
    ws8.column_dimensions[get_column_letter(i)].width = w

ws8.merge_cells("B1:J1")
t = ws8["B1"]
t.value = "🛂  VISA & IMMIGRATION — Italy Student Visa (D-Type) Tracker  |  2026–27"
t.font = Font(name="Calibri", bold=True, size=15, color=WHITE)
t.fill = fill(NAVY); t.alignment = align("center","center")
ws8.row_dimensions[1].height = 30

ws8.merge_cells("B2:J2")
s = ws8["B2"]
s.value = "📌 Start visa process ONLY after receiving your acceptance letter (~July 2026). Book VFS appointment 6–8 weeks in advance. Permesso required within 8 days of arrival."
s.font = font(italic=True, size=10, color=WHITE)
s.fill = fill(PURPLE); s.alignment = align("center","center")
ws8.row_dimensions[2].height = 22

ws8.row_dimensions[3].height = 8

# TIMELINE
section_title(ws8, 4, 2, "📆  VISA TIMELINE — Italian D-Type Student Visa", 10, NAVY, WHITE, 11)
header_row(ws8, 5, ["Stage","Action","Target Date","Status","Notes"], NAVY, WHITE, 10, True, 2)
visa_timeline = [
    ("1. Get Offer Letter",     "Receive acceptance from at least 1 Italian university","Jul–Aug 2026",  "⏳ Pending",    "Applications open NOW — deadlines May–Jul 2026"),
    ("2. Gather Documents",     "Collect all required visa documents (list below)",     "Jul–Aug 2026",  "⏳ Start Now",  "Start collecting transcripts, bank statement, etc."),
    ("3. Financial Proof",      "Show bank balance ~€6,000 (₹5.6L equivalent)",        "Jul 2026",      "⏳ Start Now",  "6 months bank statement or FD of €6,000"),
    ("4. Book VFS Appointment", "Book appointment on vfsglobal.com/italy/india",        "Aug 2026",      "❌ Not Started","Book 6–8 weeks ahead — slots fill fast"),
    ("5. Travel Insurance",     "Buy min €30,000 EUR travel/medical insurance",         "Aug 2026",      "❌ Not Started","Mandatory for visa application — scan needed"),
    ("6. Visa Application",     "Submit Italy D-Type student visa at VFS Global",       "Sep 2026",      "❌ Not Started","Fee ~₹11,000 + VFS charges"),
    ("7. Wait for Visa",        "Processing time: 2–4 weeks typically",                 "Sep 2026",      "❌ Future",     "Follow up if no response in 3 weeks"),
    ("8. Book Flight",          "Book Mumbai → Italy flight after visa received",       "Sep–Oct 2026",  "❌ Future",     "Book early — prices rise close to date"),
    ("9. Arrive Italy",         "Arrive at university city",                            "Sep–Oct 2026",  "❌ Future",     "Usually semester starts Oct/Nov in Italy"),
    ("10. Permesso di Soggiorno","Apply for residence permit within 8 days of arrival", "On Arrival",    "❌ Future",     "Buy kit at Tabacchi/Post office — mandatory"),
    ("11. Codice Fiscale",      "Get Italian tax code at Agenzia delle Entrate",        "First week",    "❌ Future",     "Free — needed for bank account, SIM, etc."),
]
timeline_bg = [GREEN_LT,ORANGE_LT,ORANGE_LT,GOLD_LIGHT,GOLD_LIGHT,BLUE_LIGHT,BLUE_LIGHT,BLUE_LIGHT,BLUE_LIGHT,PURPLE_LT,PURPLE_LT]
for i, row_data in enumerate(visa_timeline):
    r = 6 + i
    bg = timeline_bg[i]
    for col, val in enumerate(row_data, 2):
        c = ws8.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center", wrap=True); c.font = font(size=10, bold=(col==2))
    ws8.row_dimensions[r].height = 26

ws8.row_dimensions[17].height = 10

# COST TRACKER
section_title(ws8, 18, 2, "💶  VISA & TRAVEL COST TRACKER", 10, NAVY, WHITE, 11)
header_row(ws8, 19, ["Expense Item","Category","Planned (INR)","Actual (INR)","Payment Mode","Due","Paid?","Receipt","Notes"], NAVY, WHITE, 10, True, 2)
visa_costs = [
    ("Italian Student Visa Fee",      "Visa Fee",        11000, 0, "DD/Online",     "Before travel", "No", "—", "D-Type long stay visa — VFS Italy"),
    ("VFS Appointment Fee",           "VFS Charges",     2000,  0, "Online",        "VFS booking",   "No", "—", "VFS Italy center (Mumbai/Chennai/Delhi)"),
    ("VFS Passport Courier Return",   "VFS Charges",     800,   0, "Online",        "VFS booking",   "No", "—", "Optional — recommended"),
    ("Travel Health Insurance",       "Insurance",       15000, 0, "Online",        "Before visa",   "No", "—", "Min €30,000 EUR — Schengen/Italy spec"),
    ("Flight Ticket (Mumbai → Italy)","Travel",          65000, 0, "Card",          "After visa",    "No", "—", "Book early for best prices"),
    ("Excess Baggage (30kg+)",        "Travel",          5000,  0, "Card/Airport",  "At airport",    "No", "—", "Plan 30kg+ for first year"),
    ("Accommodation Deposit",         "Accommodation",   60000, 0, "Bank Transfer", "Before arrival","No", "—", "1–2 months rent deposit"),
    ("Permesso di Soggiorno Kit",     "Residence Permit",5500,  0, "Post Office",   "On arrival",    "No", "—", "Buy at Tabacchi/Post Office — mandatory"),
    ("Biometric / Passport Photos",   "Documentation",   500,   0, "Cash",          "Before visa",   "No", "—", "Italy spec: 35×45mm white background"),
    ("Forex / EUR Cash",              "Forex",           2000,  0, "Bank/Forex",    "Before travel", "No", "—", "Keep €200 EUR cash on arrival day"),
    ("Italian SIM Card Setup",        "Setup Costs",     2000,  0, "Cash",          "On arrival",    "No", "—", "Iliad Italia or TIM — ~€5/month"),
    ("Initial Groceries & Essentials","Setup Costs",     8000,  0, "Cash",          "First week",    "No", "—", "Kitchen, toiletries, transport"),
    ("Emergency Buffer",              "Emergency",       20000, 0, "Cash",          "Before travel", "No", "—", "Liquid INR to EUR on hand"),
]
for i, row_data in enumerate(visa_costs):
    r = 20 + i
    bg = GREEN_LT if row_data[6]=="Yes" else (GRAY_LIGHT if i%2 else WHITE)
    for col, val in enumerate(row_data, 2):
        c = ws8.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center"); c.font = font(size=10)
        if col in [5,6] and isinstance(val,(int,float)):
            c.number_format = "#,##0"
    ws8.row_dimensions[r].height = 22

r_vtotal = 20 + len(visa_costs)
set_cell(ws8, r_vtotal, 2, "TOTAL", bold=True, size=11, fill_color=NAVY, color=WHITE, border=thin_border())
ws8.merge_cells(start_row=r_vtotal, start_column=3, end_row=r_vtotal, end_column=4)
c = ws8.cell(row=r_vtotal, column=3, value="All Visa & Travel Costs")
c.fill=fill(NAVY); c.font=font(bold=True,size=11,color=WHITE); c.border=thin_border()
for col, formula in [(5, f"=SUM(E20:E{r_vtotal-1})"), (6, f"=SUM(F20:F{r_vtotal-1})")]:
    c = ws8.cell(row=r_vtotal, column=col, value=formula)
    c.fill=fill(NAVY); c.font=font(bold=True,size=11,color=WHITE)
    c.border=thin_border(); c.number_format="#,##0"
ws8.row_dimensions[r_vtotal].height=22

ws8.row_dimensions[r_vtotal+1].height=10

# REQUIRED DOCS FOR VISA
section_title(ws8, r_vtotal+2, 2, "📋  VISA DOCUMENT CHECKLIST", 10, PURPLE, WHITE, 11)
header_row(ws8, r_vtotal+3, ["Document","Copies","Status","Where to Get","Notes"], GRAY_DARK, WHITE, 9, True, 2)
visa_docs = [
    ("Valid Passport (min 2yr validity)", "1+copies", "✅ Done", "Already have", "Ensure 2+ yrs validity from date of travel"),
    ("Offer/Acceptance Letter from university", "2", "⏳ Pending", "From Italian university", "REQUIRED — start visa only after receiving this"),
    ("Enrollment confirmation / COE", "2", "⏳ Pending", "From university", "Needed for visa application"),
    ("Proof of funds (bank statement ~€6k)", "3", "❌ Not Ready", "Your bank", "6 months statement OR FD certificate equivalent"),
    ("Education Loan Sanction Letter", "2", "❌ Not Ready", "Bank", "If using education loan for financial proof"),
    ("Travel Health Insurance Certificate", "2", "❌ Not Purchased", "Insurance company", "Min €30,000 EUR — scanned copy + original"),
    ("Accommodation proof (Italy)", "2", "❌ Not Ready", "University/Landlord", "Hotel booking OR university hostel confirmation"),
    ("Visa Application Form (VFS)", "2", "❌ Future", "vfsglobal.com", "Fill online, print + sign"),
    ("Passport-size photos (35×45mm)", "4", "⏳ Pending", "Photo studio", "White background, Italy spec"),
    ("Degree Certificate + Transcripts", "3", "⏳ Pending", "Silver Oak University", "With certified English translation"),
    ("MOI Certificate", "2", "⏳ Pending", "Silver Oak University", "Medium of Instruction — important"),
    ("VFS Appointment Confirmation", "1", "❌ Future", "VFS website", "Book 6–8 weeks in advance"),
]
for i, row_data in enumerate(visa_docs):
    r = r_vtotal + 4 + i
    bg = GREEN_LT if "✅" in row_data[2] else (ORANGE_LT if "❌" in row_data[2] else GOLD_LIGHT)
    for col, val in enumerate(row_data, 2):
        c = ws8.cell(row=r, column=col, value=val)
        c.fill=fill(bg); c.border=thin_border()
        c.alignment=align("left","center",wrap=True); c.font=font(size=9)
    ws8.row_dimensions[r].height=22

ws8.freeze_panes = "B6"


# ═══════════════════════════════════════════════════════════════════════════
# SHEET 9 — MONTHLY BUDGET (improved)
# ═══════════════════════════════════════════════════════════════════════════
ws9 = wb.create_sheet("📅 Monthly Budget")
ws9.sheet_view.showGridLines = False
ws9.column_dimensions["A"].width = 2
for i, w in enumerate([20,14,12,12,12,12,12,12,12,12,12,16], 2):
    ws9.column_dimensions[get_column_letter(i)].width = w

ws9.merge_cells("B1:M1")
t = ws9["B1"]
t.value = "📅  MONTHLY STUDENT BUDGET PLANNER — Life in Italy (EUR & INR)  |  2026–27"
t.font = Font(name="Calibri", bold=True, size=15, color=WHITE)
t.fill = fill(NAVY); t.alignment = align("center","center")
ws9.row_dimensions[1].height = 30

ws9.merge_cells("B2:M2")
s = ws9["B2"]
s.value = "💱 EUR Rate: ₹93.5/EUR  |  Avg Monthly Budget: €770/month ≈ ₹72,000  |  Update actual spending each month to track variance"
s.font = font(italic=True, size=10, color=WHITE)
s.fill = fill(BLUE_MID); s.alignment = align("center","center")
ws9.row_dimensions[2].height = 20

ws9.row_dimensions[3].height = 8

section_title(ws9, 4, 2, "📊  MONTHLY BUDGET TABLE — Enter Actuals Each Month", 13, NAVY, WHITE, 11)
header_row(ws9, 5, ["Category","Sub-Item","Planned (EUR)","Planned (INR)","Month 1","Month 2","Month 3","Month 4","Month 5","Month 6","6M Avg","Variance","Notes"], NAVY, WHITE, 10, True, 2)
ws9.row_dimensions[5].height = 22

budget_items = [
    ("Housing",       "Rent (shared flat or dorm)",  350, 32725, "Housing near university"),
    ("Food",          "Groceries (cook at home)",    120, 11220, "Italian supermarkets: Lidl, Penny, Eurospin"),
    ("Food",          "University canteen (mensa)",   50,  4675, "Subsidized meals ~€3–5"),
    ("Transport",     "Monthly transit pass",         30,  2805, "City bus/tram student pass"),
    ("Utilities",     "Electricity, water, gas",      40,  3740, "Shared with flatmates"),
    ("Internet",      "Home broadband",               15,  1402, "Fiber ~€20–25 shared"),
    ("Mobile",        "Phone plan",                   10,   935, "Iliad ~€5/month"),
    ("Academic",      "Books, stationery, printing",  20,  1870, "Use university library"),
    ("Health",        "Health insurance / SSN",        0,     0, "SSN access as enrolled student"),
    ("Personal",      "Toiletries, clothing",         30,  2805, "Clothing: budget shops"),
    ("Entertainment", "Outings, cinema, social",      25,  2337, "Keep minimal"),
    ("Travel",        "Weekend trips (domestic)",     30,  2805, "Explore Italy by train"),
    ("Emergency",     "Monthly emergency buffer",     50,  4675, "Build ₹20,000 fund first"),
]
for i, row_data in enumerate(budget_items):
    r = 6 + i
    bg = GRAY_LIGHT if i%2 else WHITE
    cat, sub, eur, inr, note = row_data
    row_vals = [cat, sub, eur, inr, 0, 0, 0, 0, 0, 0,
                f"=AVERAGE(G{r}:L{r})", f"=D{r}-M{r}", note]
    for col, val in enumerate(row_vals, 2):
        c = ws9.cell(row=r, column=col, value=val)
        c.fill = fill(bg); c.border = thin_border()
        c.alignment = align("left","center", wrap=True)
        c.font = font(size=10)
        if col in [5,6] and isinstance(val,(int,float)):
            c.number_format = "#,##0.00"
    ws9.row_dimensions[r].height = 22

r_btotal = 6 + len(budget_items)
set_cell(ws9, r_btotal, 2, "MONTHLY TOTAL", bold=True, size=11, fill_color=NAVY, color=WHITE, border=thin_border(), h_align="center")
ws9.merge_cells(start_row=r_btotal, start_column=3, end_row=r_btotal, end_column=3)
c = ws9.cell(row=r_btotal, column=3, value="")
c.fill=fill(NAVY)
for col, formula in [(4, f"=SUM(D6:D{r_btotal-1})"), (5, f"=SUM(E6:E{r_btotal-1})")]:
    c = ws9.cell(row=r_btotal, column=col, value=formula)
    c.fill=fill(NAVY); c.font=font(bold=True,size=11,color=WHITE)
    c.border=thin_border(); c.number_format="#,##0"
ws9.row_dimensions[r_btotal].height=22

ws9.row_dimensions[r_btotal+1].height=10
section_title(ws9, r_btotal+2, 2, "💡  BUDGET TIPS FOR ITALY", 13, TEAL, WHITE, 11)
tips = [
    ("Housing", "Look for student housing on Uniplaces, Erasmusu, or Facebook groups for your city. University hostels often cheapest.", "₹25,000–35,000/month"),
    ("Food", "Cook at home using Italian supermarkets (Lidl, Penny, Eurospin). Budget ~€1.50 per meal easily.", "₹8,000–12,000/month"),
    ("Transport", "Get a student transit pass — monthly €15–30 in most Italian cities.", "₹1,400–2,800/month"),
    ("Mobile", "Iliad Italia: €5/month for 80GB + unlimited calls. Best value in Italy.", "~₹470/month"),
    ("Healthcare", "As enrolled student, register with SSN (Servizio Sanitario Nazionale). Almost free basic care.", "~₹0"),
    ("Part-time Work", "Students on D-type visa can work 20hr/week in Italy. University departments often hire tutors/assistants.", "Can earn €400–800/month"),
]
header_row(ws9, r_btotal+3, ["Category","Tip","Estimated Cost"], GRAY_DARK, WHITE, 9, True, 2)
for i, row_data in enumerate(tips):
    r = r_btotal + 4 + i
    bg = TEAL_LT if i%2 else WHITE
    for col, val in enumerate(row_data, 2):
        c = ws9.cell(row=r, column=col, value=val)
        c.fill=fill(bg); c.border=thin_border()
        c.alignment=align("left","center",wrap=True); c.font=font(size=10)
    ws9.row_dimensions[r].height=28

ws9.freeze_panes = "B6"


# ═══════════════════════════════════════════════════════════════════════════
# SHEET 10 — EMERGENCY FUND (improved)
# ═══════════════════════════════════════════════════════════════════════════
ws10 = wb.create_sheet("🆘 Emergency Fund")
ws10.sheet_view.showGridLines = False
ws10.column_dimensions["A"].width = 2
for i, w in enumerate([20,16,14,14,12,12,20], 2):
    ws10.column_dimensions[get_column_letter(i)].width = w

ws10.merge_cells("B1:H1")
t = ws10["B1"]
t.value = "🆘  EMERGENCY FUND & BACKUP RESERVE TRACKER  |  2026–27"
t.font = Font(name="Calibri", bold=True, size=15, color=WHITE)
t.fill = fill(NAVY); t.alignment = align("center","center")
ws10.row_dimensions[1].height = 30

ws10.merge_cells("B2:H2")
s = ws10["B2"]
s.value = "🎯 TARGET: Keep minimum ₹1.5–2 Lakh (€1,600–2,100) as liquid emergency reserve at all times while studying in Italy."
s.font = font(italic=True, size=10, color=WHITE)
s.fill = fill(RED); s.alignment = align("center","center")
ws10.row_dimensions[2].height = 22

ws10.row_dimensions[3].height = 8

section_title(ws10, 4, 2, "💰  EMERGENCY FUND ALLOCATION", 8, NAVY, WHITE, 11)
header_row(ws10, 5, ["Fund Source","Category","Target (INR)","Available (INR)","Status","Last Updated","Notes"], NAVY, WHITE, 10, True, 2)
emergency_funds = [
    ("Personal Savings",          "Emergency Reserve",  50000, 0, "🔴 Build Now",  "22-May-26", "Keep in liquid savings account"),
    ("Family Support Fund",       "Family Backup",     100000, 0, "🟡 Standby",    "22-May-26", "Parents emergency buffer — discuss now"),
    ("Loan Buffer (extra)",       "Loan Buffer",        50000, 0, "🔵 Not Drawn",  "22-May-26", "Keep extra loan headroom undrawn"),
    ("Currency Fluctuation Buffer","Forex Risk",        25000, 0, "🟡 Planned",    "22-May-26", "EUR/INR rate fluctuation buffer"),
    ("Medical Emergency Fund",    "Health",             30000, 0, "🔴 Build Now",  "22-May-26", "Hospitalization, dental, prescriptions"),
    ("Visa/Permit Emergency",     "Immigration",        15000, 0, "🟡 Standby",    "22-May-26", "Permit renewal, legal fees"),
    ("Emergency Flight Home",     "Travel",             30000, 0, "🟡 Credit Card","22-May-26", "Emergency return ticket — keep on card"),
    ("Academic Emergency",        "Academic",           10000, 0, "🔴 Build Now",  "22-May-26", "Re-exam fees, registration, books"),
    ("Device Replacement",        "Equipment",          20000, 0, "🟡 Planned",    "22-May-26", "Laptop failure, phone theft"),
    ("Miscellaneous Buffer",      "Misc",               10000, 0, "🔴 Build Now",  "22-May-26", "Unexpected small costs"),
]
for i, row_data in enumerate(emergency_funds):
    r = 6 + i
    flag = row_data[4][:2]
    bg = RED_LT if "🔴" in flag else (GOLD_LIGHT if "🟡" in flag else (BLUE_LIGHT if "🔵" in flag else WHITE))
    for col, val in enumerate(row_data, 2):
        c = ws10.cell(row=r, column=col, value=val)
        c.fill=fill(bg); c.border=thin_border()
        c.alignment=align("left","center"); c.font=font(size=10)
        if col in [5,6] and isinstance(val,(int,float)):
            c.number_format="#,##0"
    ws10.row_dimensions[r].height=24

r_etot = 6 + len(emergency_funds)
set_cell(ws10, r_etot, 2, "TOTAL TARGET", bold=True, size=11, fill_color=NAVY, color=WHITE, border=thin_border())
c = ws10.cell(row=r_etot, column=5, value=f"=SUM(E6:E{r_etot-1})")
c.fill=fill(NAVY); c.font=font(bold=True,size=11,color=WHITE)
c.border=thin_border(); c.number_format="#,##0"
c2 = ws10.cell(row=r_etot, column=6, value=f"=SUM(F6:F{r_etot-1})")
c2.fill=fill(NAVY); c2.font=font(bold=True,size=11,color=WHITE)
c2.border=thin_border(); c2.number_format="#,##0"
ws10.row_dimensions[r_etot].height=22


# ═══════════════════════════════════════════════════════════════════════════
# SHEET 11 — LOAN PLANNER (improved)
# ═══════════════════════════════════════════════════════════════════════════
ws11 = wb.create_sheet("🎓 Loan Planner")
ws11.sheet_view.showGridLines = False
ws11.column_dimensions["A"].width = 2
for i, w in enumerate([22,14,12,12,12,12,12,12,12,12,12,16], 2):
    ws11.column_dimensions[get_column_letter(i)].width = w

ws11.merge_cells("B1:M1")
t = ws11["B1"]
t.value = "🎓  EDUCATION LOAN PLANNER — Bank & NBFC Comparison + EMI Calculator  |  2026–27"
t.font = Font(name="Calibri", bold=True, size=15, color=WHITE)
t.fill = fill(NAVY); t.alignment = align("center","center")
ws11.row_dimensions[1].height = 30

ws11.row_dimensions[2].height = 8

section_title(ws11, 3, 2, "🧮  EMI CALCULATOR (Update loan details here)", 6, NAVY, WHITE, 11)
ws11.row_dimensions[3].height = 22

emi_params = [
    ("Loan Amount (INR)", 2500000, "₹25,00,000"),
    ("Annual Interest Rate (%)", 9.5, "9.5%"),
    ("Loan Tenure (Months)", 120, "10 years"),
    ("Moratorium Period (Months)", 30, "During course + 6 months"),
]
for i, (label, val, note) in enumerate(emi_params):
    r = 4 + i
    set_cell(ws11, r, 2, label, bold=True, size=10, fill_color=BLUE_LIGHT, border=thin_border())
    c = ws11.cell(row=r, column=3, value=val)
    c.fill=fill(GOLD_LIGHT); c.font=font(bold=True,size=11,color=NAVY)
    c.border=thin_border(); c.alignment=align("center","center")
    c.number_format="#,##0.00" if isinstance(val,float) else "#,##0"
    set_cell(ws11, r, 4, note, italic=True, size=9, color=GRAY_MID, border=thin_border())
    ws11.row_dimensions[r].height=24

calc_rows = [
    ("Monthly EMI (INR)", "=C4*(C5/12/100)*(1+C5/12/100)^C6/((1+C5/12/100)^C6-1)", "₹ per month after moratorium"),
    ("Total Amount Payable (INR)", "=C8*C6", "Principal + interest"),
    ("Total Interest Payable (INR)", "=C9-C4", "Cost of borrowing"),
    ("EMI Start After (Month)", "=C7", "Month EMI begins"),
]
for i, (label, formula, note) in enumerate(calc_rows):
    r = 8 + i
    set_cell(ws11, r, 2, label, bold=True, size=10, fill_color=NAVY, color=WHITE, border=thin_border())
    c = ws11.cell(row=r, column=3, value=formula)
    c.fill=fill(GREEN_LT); c.font=font(bold=True,size=12,color=NAVY)
    c.border=thin_border(); c.alignment=align("center","center"); c.number_format="#,##0"
    set_cell(ws11, r, 4, note, italic=True, size=9, color=GRAY_MID, border=thin_border())
    ws11.row_dimensions[r].height=28

ws11.row_dimensions[12].height=10

section_title(ws11, 13, 2, "🏦  BANK & NBFC LOAN COMPARISON TABLE", 13, NAVY, WHITE, 11)
header_row(ws11, 14, ["Bank/NBFC","Type","Max Loan (INR)","Int Rate (%)","Collateral?","Co-Applicant?","Processing Fee","Moratorium","Repayment (Yrs)","Approved Amt","Status","Notes"], NAVY, WHITE, 10, True, 2)
banks = [
    ("SBI Global Ed Loan","Govt Bank",2000000,10.75,"Yes (above 7.5L)","Yes","1%","Course+1yr",15,0,"Research","Up to ₹20L collateral-free; Vidyalakshmi"),
    ("Bank of Baroda Edu","Govt Bank",2500000,9.55,"Yes","Yes","0.5%","Course+6m",15,0,"Research","Good for Italy; Vidyalakshmi portal"),
    ("HDFC Credila","NBFC",4000000,11.5,"Partial","Yes","1.5%","Course+6m",12,0,"Research","No collateral up to ₹40L"),
    ("Axis Bank Edu","Private",3500000,12.0,"Yes","Yes","1%","Course+1yr",12,0,"Research","Fast processing"),
    ("Avanse Financial","NBFC",6000000,12.5,"No","Yes","2%","Course+6m",10,0,"Research","Fastest processing; no collateral"),
    ("ICICI Bank Edu","Private",3000000,11.0,"Partial","Yes","1%","Course+6m",12,0,"Research","InstaLoan possible for fast track"),
    ("Vidyalakshmi Portal","Govt Portal","Multiple","Varies","Varies","Yes","—","Varies",15,0,"Not Applied","Aggregator — apply to multiple banks"),
]
for i, row_data in enumerate(banks):
    r = 15 + i
    bg = GRAY_LIGHT if i%2 else WHITE
    for col, val in enumerate(row_data, 2):
        c = ws11.cell(row=r, column=col, value=val)
        c.fill=fill(bg); c.border=thin_border()
        c.alignment=align("left","center",wrap=True); c.font=font(size=10)
    ws11.row_dimensions[r].height=30

ws11.row_dimensions[22].height=10
section_title(ws11, 23, 2, "💡  LOAN STRATEGY & TIPS", 13, TEAL, WHITE, 11)
loan_tips = [
    ("Best Rate","Bank of Baroda at 9.55% — lowest among govt banks for Italy education loans","Apply via Vidyalakshmi portal for easiest process"),
    ("Collateral-Free","HDFC Credila up to ₹40L no collateral — good if you need more than ₹25L","Slightly higher interest but faster"),
    ("Tax Benefit","Interest paid on education loan is fully deductible under Section 80E — no limit","Start claiming from first year of repayment"),
    ("Moratorium","Most banks give course duration + 6–12 months before EMI starts — use this time wisely","Don't draw down more than needed"),
    ("Key Advice","Apply for loan BEFORE receiving offer letter — pre-approval speeds up visa process","Sanction letter needed for visa application"),
]
header_row(ws11, 24, ["Topic","Tip","Action"], GRAY_DARK, WHITE, 9, True, 2)
for i, row_data in enumerate(loan_tips):
    r = 25 + i
    bg = TEAL_LT if i%2 else WHITE
    for col, val in enumerate(row_data, 2):
        c = ws11.cell(row=r, column=col, value=val)
        c.fill=fill(bg); c.border=thin_border()
        c.alignment=align("left","center",wrap=True); c.font=font(size=10,bold=(col==2))
    ws11.row_dimensions[r].height=30

ws11.freeze_panes = "B15"


# ═══════════════════════════════════════════════════════════════════════════
# SHEET 12 — DOCUMENT CHECKLIST (improved from existing)
# ═══════════════════════════════════════════════════════════════════════════
ws12 = wb.create_sheet("📋 Document Checklist")
ws12.sheet_view.showGridLines = False
ws12.column_dimensions["A"].width = 2
for i, w in enumerate([24,16,10,18,12,12,22], 2):
    ws12.column_dimensions[get_column_letter(i)].width = w

ws12.merge_cells("B1:H1")
t = ws12["B1"]
t.value = "📋  MASTER DOCUMENT CHECKLIST — Application → Visa → Arrival  |  2026–27"
t.font = Font(name="Calibri", bold=True, size=15, color=WHITE)
t.fill = fill(NAVY); t.alignment = align("center","center")
ws12.row_dimensions[1].height = 30

ws12.merge_cells("B2:H2")
c_prog = ws12["B2"]
c_prog.value = "Overall Progress: Count ✅ items and divide by total. Update status as you complete each document."
c_prog.font = font(italic=True, size=10, color=WHITE)
c_prog.fill = fill(BLUE_MID); c_prog.alignment = align("center","center")
ws12.row_dimensions[2].height = 20
ws12.row_dimensions[3].height = 8

section_title(ws12, 4, 2, "📄  MASTER DOCUMENT LIST", 8, NAVY, WHITE, 11)
header_row(ws12, 5, ["Document","Category","Copies","Where to Get","Status","Deadline","Notes"], NAVY, WHITE, 10, True, 2)

all_docs = [
    ("Passport (valid 2+ years)",         "Identity",   "3",  "Passport Seva Kendra",  "✅ Done",       "Before Visa",  "Check expiry — must be 2+ yrs from travel date"),
    ("Passport Size Photos (35×45mm)",    "Identity",   "20", "Photo studio",           "⏳ Pending",    "Before Visa",  "White background — Italy specific size"),
    ("10th Marksheet (Original)",         "Academic",   "3",  "School records",         "✅ Done",       "Before applying","Attested copy also needed"),
    ("12th Marksheet (Original)",         "Academic",   "3",  "School records",         "✅ Done",       "Before applying","Attested copy also needed"),
    ("BSc Degree Certificate",            "Academic",   "3",  "Silver Oak University",  "✅ Done",       "Before applying","Original + certified English translation"),
    ("Consolidated Marksheet (all sem)",  "Academic",   "5",  "University Registrar",   "✅ Done",       "Before applying","All semesters included"),
    ("Official Transcripts (sealed)",     "Academic",   "5",  "University Registrar",   "⏳ Pending",    "ASAP — URGENT","Sealed envelope from registrar — needed for ALL applications"),
    ("Bonafide Certificate",              "Academic",   "2",  "Silver Oak University",  "⏳ Pending",    "Before applying","Enrollment proof from current institution"),
    ("Transfer Certificate",              "Academic",   "1",  "Silver Oak University",  "✅ Done",       "Before applying",""),
    ("MOI Certificate",                   "Language",   "5",  "Silver Oak University",  "⏳ Pending",    "ASAP — URGENT","CRITICAL — Medium of Instruction in English. Most important for Italy."),
    ("SOP — Astrophysics/Cosmology focus","Application","5",  "Self-written",           "🔄 Drafting",   "28 May 2026",  "Tailor per university. Emphasise astrophysics/cosmology passion."),
    ("CV / Resume (academic format)",     "Application","5",  "Self-made",              "✅ Done",       "Per deadline", "Academic CV — list research, projects, courses"),
    ("LOR 1 — Physics Professor",         "Application","5",  "Professor 1",            "⏳ Pending",    "ASAP",         "Request NOW — 2-week minimum lead time"),
    ("LOR 2 — Project Supervisor",        "Application","5",  "Supervisor",             "⏳ Pending",    "ASAP",         "Academic preferred over industry"),
    ("LOR 3 — Department Head (if req.)", "Application","3",  "HOD",                   "⏳ Pending",    "If needed",    "Check requirement per university"),
    ("IELTS Score Certificate",           "Language",   "5",  "British Council",        "❌ Not Started","If required",  "NOT needed for Italian unis with English degree + MOI"),
    ("Bank Statement (6 months)",         "Financial",  "5",  "Your bank",              "❌ Not Started","Before Visa",  "Show ~€6,000 (₹5.6L) equivalent — for visa"),
    ("ITR (Parents) — 2 years",           "Financial",  "3",  "CA / Income Tax Portal", "❌ Not Started","Before Visa",  "Supports financial proof for visa"),
    ("Education Loan Sanction Letter",    "Financial",  "3",  "Bank",                   "❌ Not Started","Before Visa",  "After loan approval — must for visa"),
    ("Scholarship Letter (if received)",  "Financial",  "3",  "Scholarship body",       "❌ Not Started","As received",  ""),
    ("Travel Insurance Certificate",      "Visa",       "2",  "Insurance company",      "❌ Not Started","Before Visa",  "Min €30,000 EUR coverage — mandatory"),
    ("Accommodation Proof (Italy)",       "Visa",       "2",  "University/Landlord",    "❌ Not Started","Before Visa",  "After receiving offer/enrollment"),
    ("Visa Application Form (VFS)",       "Visa",       "2",  "vfsglobal.com/italy",    "❌ Not Started","VFS Appt",     "Fill online, print, sign"),
    ("VFS Appointment Confirmation",      "Visa",       "1",  "VFS Website",            "❌ Not Started","Book early",   "Book 6–8 weeks in advance"),
    ("Provisional/Provisional Flight",    "Visa",       "1",  "Travel agent",           "❌ Not Started","After Visa",   "Or itinerary — needed for visa"),
    ("Police Clearance Certificate",      "Visa",       "2",  "Local police station",   "❌ Not Started","If required",  "Sometimes requested — get in advance"),
]
for i, row_data in enumerate(all_docs):
    r = 6 + i
    stat = row_data[4]
    bg = GREEN_LT if "✅" in stat else (ORANGE_LT if "❌" in stat else (GOLD_LIGHT if "🔄" in stat else TEAL_LT))
    for col, val in enumerate(row_data, 2):
        c = ws12.cell(row=r, column=col, value=val)
        c.fill=fill(bg); c.border=thin_border()
        c.alignment=align("left","center",wrap=True); c.font=font(size=9)
    ws12.row_dimensions[r].height=22

ws12.freeze_panes = "B6"


# ═══════════════════════════════════════════════════════════════════════════
# SHEET 13 — ACTION PLAN (upgraded from original)
# ═══════════════════════════════════════════════════════════════════════════
ws13 = wb.create_sheet("📌 Action Plan")
ws13.sheet_view.showGridLines = False
ws13.column_dimensions["A"].width = 2
for i, w in enumerate([12,20,28,14,12,18,16], 2):
    ws13.column_dimensions[get_column_letter(i)].width = w

ws13.merge_cells("B1:H1")
t = ws13["B1"]
t.value = "📌  REALISTIC ACTION PLAN — Indian Applicant  |  Updated: 22 May 2026"
t.font = Font(name="Calibri", bold=True, size=15, color=WHITE)
t.fill = fill(NAVY); t.alignment = align("center","center")
ws13.row_dimensions[1].height = 30

ws13.merge_cells("B2:H2")
s = ws13["B2"]
s.value = "🚨 TOR VERGATA: 28 MAY (6 DAYS)  |  🔴 FERRARA: 30 MAY  |  🟡 BARI: 30 JUN  |  🟢 PALERMO: 20 JUL  |  🟢 SALERNO: Via Universitaly"
s.font = font(bold=True, size=10, color=WHITE)
s.fill = fill(RED); s.alignment = align("center","center")
ws13.row_dimensions[2].height = 22

ws13.row_dimensions[3].height = 8

header_row(ws13, 4, ["Priority","University","Action","Deadline","Chance","Key Contact / Link","Status"], NAVY, WHITE, 10, True, 2)
ws13.row_dimensions[4].height = 22

actions = [
    ("🚨 DO TODAY\n6 DAYS LEFT",
     "Univ. of Rome Tor Vergata",
     "NON-EU DEADLINE: 28 MAY 2026 — 6 days away!\n1. Email international.qualifications@uniroma2.it TODAY — confirm 3-yr BSc eligibility\n2. Register on Delphi system: web.uniroma2.it\n3. Submit Universitaly pre-enrolment simultaneously\nProgram: MSc Physics → Astrophysics & Space Science. World-class INAF, INFN, ASI.",
     "28 MAY 2026", "🚨 MOST URGENT", "web.uniroma2.it\nDelphi system\ninternatl.qualifications@uniroma2.it", "❌ Not Started"),
    ("🔴 DO THIS WEEK\n8 DAYS",
     "Univ. of Ferrara",
     "CONFIRMED OPEN for 2026/27 MSc Physics!\n1. Apply at apply.unife.it (pay €20 fee)\n2. Submit Universitaly pre-enrolment simultaneously\n3-yr BSc accepted | English | €156/yr | Interview-based evaluation.",
     "30 May 2026", "⚡ HIGH (80%)", "apply.unife.it\nuniversitaly.it\ninternazionale@unife.it", "🔄 In Progress"),
    ("🔴 DO THIS WEEK\nBefore 30 Jun",
     "Univ. of Bari Aldo Moro",
     "OPEN — Apply before 30 Jun 2026\nMSc Physics 100% English — Particle & Astro-particle track (INFN-Bari, CERN)\n3 scholarships of €15,000/yr for international students!\n1. Apply at apply.uniba.it\n2. Submit Universitaly pre-enrolment",
     "30 Jun 2026", "★★★★ HIGH (85%)", "apply.uniba.it\nuniversitaly.it\ninternationalstudents@uniba.it", "❌ Not Started"),
    ("🟡 EMAIL FIRST\nThen apply",
     "Univ. of Insubria",
     "OPEN — deadline ~30 Jun 2026\nPhysics MSc (LM-17) exists BUT may be Italian-taught only.\n1. Email dept: confirm English track FIRST\n2. If confirmed — submit Universitaly before 30 Jun\n⚠️ Do NOT apply until English track is confirmed.",
     "~30 Jun 2026", "★★★☆ MEDIUM (60%)", "uninsubria.eu\nsegreteria.scienze@uninsubria.it", "🔵 Verifying"),
    ("🟢 BY MID-JUNE",
     "Univ. of Palermo",
     "OPEN until 20 Jul 2026 — safest late option\n1. Verify English Physics track: internationalstudents@unipa.it\n2. Apply on UNIPA portal + Universitaly\n3. Interview required (in program language)",
     "20 Jul 2026", "★★★☆ MEDIUM (70%)", "unipa.it\ninternationalstudents@unipa.it", "❌ Not Started"),
    ("🟢 BY MID-JUNE\nVia Universitaly",
     "Univ. of Salerno",
     "OPEN via Universitaly — active submission route\n48 non-EU master scholarships for 2026/27\n1. Verify English track with DIPFIS dept\n2. Submit via Universitaly",
     "Via Universitaly", "★★★☆ MEDIUM (65%)", "universitaly.it\nweb.unisa.it/en/international\ndipfis.unisa.it", "❌ Not Started"),
    ("🔵 EVALUATE\nManual review",
     "Univ. Campania Vanvitelli",
     "UNDER EVALUATION — manual dept review\nEmail NOW: international.unicampania.it\nAsk: (1) English MSc exists? (2) 3-yr BSc accepted?\n(3) What is current deadline? (4) Required docs?",
     "TBD — email dept", "★★☆☆ LOW-MED (50%)", "international.unicampania.it\nunicampania.it", "🔵 Evaluating"),
    ("⚠️ PARALLEL PREP\nAll universities",
     "ALL Universities",
     "Prepare these documents NOW for every application:\n✅ Official Transcripts (sealed) — request TODAY\n✅ MOI Certificate — from Silver Oak ASAP\n✅ SOP — draft astrophysics-focused version\n✅ LOR requests — email professors today\n✅ Universitaly.it account — register NOW\n✅ Bank statement ~€6,000 equivalent",
     "Immediate", "Essential", "universitaly.it", "🔄 In Progress"),
]
action_colors = [RED_LT, ORANGE_LT, ORANGE_LT, GOLD_LIGHT, GREEN_LT, GREEN_LT, BLUE_LIGHT, TEAL_LT]
for i, row_data in enumerate(actions):
    r = 5 + i
    bg = action_colors[i]
    for col, val in enumerate(row_data, 2):
        c = ws13.cell(row=r, column=col, value=val)
        c.fill=fill(bg); c.border=thin_border()
        c.alignment=align("left","center",wrap=True)
        c.font=font(size=10, bold=(col==3))
    ws13.row_dimensions[r].height=80

ws13.freeze_panes = "B5"


# ═══════════════════════════════════════════════════════════════════════════
# SHEET 14 — GUIDE & INSTRUCTIONS (fully rewritten)
# ═══════════════════════════════════════════════════════════════════════════
ws14 = wb.create_sheet("📖 Guide")
ws14.sheet_view.showGridLines = False
ws14.column_dimensions["A"].width = 2
for i, w in enumerate([22,28,42], 2):
    ws14.column_dimensions[get_column_letter(i)].width = w

ws14.merge_cells("B1:D1")
t = ws14["B1"]
t.value = "📖  HOW TO USE THIS COMMAND CENTER — Complete Guide"
t.font = Font(name="Calibri", bold=True, size=16, color=WHITE)
t.fill = fill(NAVY); t.alignment = align("center","center")
ws14.row_dimensions[1].height = 34

ws14.merge_cells("B2:D2")
s = ws14["B2"]
s.value = "This workbook is your personal MSc Physics Italy Admissions Command Center — a complete system for applications, finance, visa preparation, and daily planning."
s.font = font(italic=True, size=10, color=WHITE)
s.fill = fill(BLUE_MID); s.alignment = align("center","center")
ws14.row_dimensions[2].height = 22

ws14.row_dimensions[3].height = 8
section_title(ws14, 4, 2, "📋  SHEET-BY-SHEET GUIDE", 4, NAVY, WHITE, 12)
ws14.row_dimensions[4].height = 22

header_row(ws14, 5, ["Sheet","Purpose","How to Use"], NAVY, WHITE, 10, True, 2)
sheets_guide = [
    ("🎯 Dashboard",          "Central command center — overview of everything",
     "Review every day. Check urgency tracker and daily checklist. Update manually when status changes."),
    ("🔬 Italy Tracker",      "Deep research on all 7 target Italian universities",
     "Use for reference before each application. Check deadlines, portals, research fit, required docs."),
    ("🏫 University Tracker", "Application tracking — status per university",
     "Update 'Submitted?' column each time you complete an application step. Color updates auto."),
    ("💸 App Expenses",       "All pre-departure expense tracking",
     "Log every payment here. Mark paid items. Review Financial Stress Indicator section."),
    ("📅 Daily Updates",      "Daily task log + Google Calendar integration",
     "Mark tasks done each day. Add new tasks as they arise. Use calendar guide to set reminders."),
    ("📝 IELTS Tracker",      "English proficiency planning",
     "Update your scores if you attempt IELTS. Review MOI certificate section — more important for Italy."),
    ("🏆 Scholarships",       "Scholarship tracking and strategy",
     "Review scholarship strategy steps. Bari €15k scholarship is ACTION ITEM — apply with Bari app."),
    ("🛂 Visa & Immigration", "Visa cost tracker + step-by-step guide",
     "Use after receiving offer letter (~July 2026). Mark each step done as you progress."),
    ("📅 Monthly Budget",     "Monthly living expense tracker for life in Italy",
     "Start using AFTER arrival. Enter actual monthly spend to track vs budget."),
    ("🆘 Emergency Fund",     "Emergency reserve tracking",
     "Build this BEFORE departure. Target ₹1.5–2L liquid. Update Available column as you save."),
    ("🎓 Loan Planner",       "Education loan EMI calculator + bank comparison",
     "Update loan amount, rate, tenure in yellow cells. Compare banks — Bank of Baroda best rate."),
    ("📋 Document Checklist", "Master list of all required documents",
     "Mark status daily. Focus on ⏳ PENDING items — transcripts and MOI are most urgent now."),
    ("📌 Action Plan",        "Prioritized application roadmap",
     "Review this sheet before each work session. Work through actions top to bottom, priority order."),
]
for i, row_data in enumerate(sheets_guide):
    r = 6 + i
    bg = GRAY_LIGHT if i%2 else WHITE
    for col, val in enumerate(row_data, 2):
        c = ws14.cell(row=r, column=col, value=val)
        c.fill=fill(bg); c.border=thin_border()
        c.alignment=align("left","center",wrap=True); c.font=font(size=10, bold=(col==2))
    ws14.row_dimensions[r].height=34

r_g = 6 + len(sheets_guide) + 1
ws14.row_dimensions[r_g-1].height=10
section_title(ws14, r_g, 2, "🎨  COLOR CODING LEGEND", 4, NAVY, WHITE, 12)
colors_legend = [
    ("🔴 Red background",    "Urgent / Critical / Overdue — Act immediately"),
    ("🟠 Orange background", "High priority — Act this week"),
    ("🟡 Yellow background", "Medium priority / Pending / In progress"),
    ("🟢 Green background",  "Completed / Safe / Received / Done"),
    ("🔵 Blue background",   "Evaluating / Future / Research phase"),
    ("⚫ Navy header",        "Section titles and column headers"),
    ("🔵 Blue text",         "Manual input cells — you update these"),
    ("⚫ Black text",         "Auto-calculated formulas — do not edit"),
]
header_row(ws14, r_g+1, ["Color Code","Meaning"], GRAY_DARK, WHITE, 9, True, 2)
for i, row_data in enumerate(colors_legend):
    r = r_g + 2 + i
    bg = [RED_LT, ORANGE_LT, GOLD_LIGHT, GREEN_LT, BLUE_LIGHT, GRAY_LIGHT, WHITE, GRAY_LIGHT][i]
    for col, val in enumerate(row_data, 2):
        c = ws14.cell(row=r, column=col, value=val)
        c.fill=fill(bg); c.border=thin_border()
        c.alignment=align("left","center"); c.font=font(size=10)
    ws14.row_dimensions[r].height=22

r_tips = r_g + 2 + len(colors_legend) + 2
ws14.row_dimensions[r_tips-1].height=10
section_title(ws14, r_tips, 2, "💡  KEY TIPS FOR USING THIS WORKBOOK", 4, TEAL, WHITE, 12)
tips_guide = [
    ("📅 Daily Review", "Spend 5 minutes each morning reviewing the Dashboard and Daily Updates sheet. Check deadline countdowns."),
    ("📋 Document Priority", "MOI Certificate and Official Transcripts are the most urgent documents. Request from Silver Oak University TODAY."),
    ("📝 SOP Strategy", "Write a master SOP focused on astrophysics/cosmology research interest. Then tailor the introduction per university."),
    ("💰 Scholarship", "DSU scholarship in Italy is income-based and applied AFTER enrollment. Low declared income = very high chance of award."),
    ("🛂 Visa Timing", "Don't start visa process until you have an offer letter. VFS slots are bookable 3+ months in advance — plan accordingly."),
    ("📱 Google Calendar", "Add all deadlines to Google Calendar with 7-day and 1-day reminders. See 📅 Daily Updates sheet for instructions."),
    ("💶 Currency", "EUR/INR rate fluctuates. Update the rate assumption when making big financial decisions."),
    ("🔄 Weekly Update", "Review and update this workbook every Friday. Mark completed tasks, update statuses, add new info."),
]
header_row(ws14, r_tips+1, ["Tip","Details"], GRAY_DARK, WHITE, 9, True, 2)
for i, row_data in enumerate(tips_guide):
    r = r_tips + 2 + i
    bg = TEAL_LT if i%2 else WHITE
    for col, val in enumerate(row_data, 2):
        c = ws14.cell(row=r, column=col, value=val)
        c.fill=fill(bg); c.border=thin_border()
        c.alignment=align("left","center",wrap=True); c.font=font(size=10, bold=(col==2))
    ws14.row_dimensions[r].height=32


# ═══════════════════════════════════════════════════════════════════════════
# SET SHEET TAB COLORS
# ═══════════════════════════════════════════════════════════════════════════
tab_colors = {
    "🎯 Dashboard":        "1A2B4A",
    "🔬 Italy Tracker":    "7C3AED",
    "🏫 University Tracker":"2563EB",
    "💸 App Expenses":     "D97706",
    "📅 Daily Updates":    "0D9488",
    "📝 IELTS Tracker":    "16A34A",
    "🏆 Scholarships":     "D97706",
    "🛂 Visa & Immigration":"DC2626",
    "📅 Monthly Budget":   "2563EB",
    "🆘 Emergency Fund":   "DC2626",
    "🎓 Loan Planner":     "16A34A",
    "📋 Document Checklist":"7C3AED",
    "📌 Action Plan":      "DC2626",
    "📖 Guide":            "6B7280",
}
for sheet_name, color in tab_colors.items():
    if sheet_name in wb.sheetnames:
        wb[sheet_name].sheet_properties.tabColor = color

# ═══════════════════════════════════════════════════════════════════════════
# SAVE
# ═══════════════════════════════════════════════════════════════════════════
out = "/home/claude/MSc_Italy_Command_Center_2026.xlsx"
wb.save(out)
print(f"Saved: {out}")
