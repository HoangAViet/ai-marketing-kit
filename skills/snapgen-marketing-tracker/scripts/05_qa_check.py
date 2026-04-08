"""
Patch v4: Add QA Check sheet with automated consistency checks.

Sections:
A. Summary (pass/fail/total/health score)
B. Media Consistency (Daily Tracker ↔ Media Queue — every row)
C. Pillar-Channel Rules
D. Required Fields
E. Status Logic

All checks use live Excel formulas so they update when user edits.
"""
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule, FormulaRule

FILE = "mnt/Screenify Studio Cowork/Screenify-90-Day-Tracker.xlsx"
wb = load_workbook(FILE)
ws = wb['Daily Tracker']
mq = wb['Media Queue']

# Recreate QA Check sheet
if "QA Check" in wb.sheetnames:
    del wb["QA Check"]
qa = wb.create_sheet("QA Check", 0)  # Put at index 0 (first sheet)

# ===== Helpers =====
HEADER_FILL = PatternFill("solid", fgColor="4472C4")
SECTION_FILL = PatternFill("solid", fgColor="D9E1F2")
PASS_FILL = PatternFill("solid", fgColor="C6EFCE")
FAIL_FILL = PatternFill("solid", fgColor="FFC7CE")
WARN_FILL = PatternFill("solid", fgColor="FFEB9C")

thin = Side(border_style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

day_map = {"Mon": 0, "Tue": 1, "Wed": 2, "Thu": 3, "Fri": 4, "Sat": 5, "Sun": 6}
# Media Type col: T1=12, T2=20, T3=28
t_to_media_col = {"T1": 12, "T2": 20, "T3": 28}
# Pillar col: T1=7, T2=15, T3=23
t_to_pillar_col = {"T1": 7, "T2": 15, "T3": 23}
# Channel col: T1=8, T2=16, T3=24
t_to_channel_col = {"T1": 8, "T2": 16, "T3": 24}
# Posted As col: T1=11, T2=19, T3=27
t_to_posted_col = {"T1": 11, "T2": 19, "T3": 27}

def col_letter(col_idx):
    return ws.cell(row=1, column=col_idx).column_letter

def parse_ref(ref):
    """W1-Mon-T1 → (week=1, day=Mon, tnum=T1)"""
    parts = ref.split("-")
    if len(parts) != 3:
        return None
    return int(parts[0][1:]), parts[1], parts[2]

def tweet_row(week, day_short):
    """Compute Daily Tracker row for a given week+weekday."""
    day_idx = (week - 1) * 7 + day_map[day_short] + 1
    return day_idx + 2  # +2 for header + banner

# ===== Column widths =====
qa.column_dimensions['A'].width = 6
qa.column_dimensions['B'].width = 45
qa.column_dimensions['C'].width = 22
qa.column_dimensions['D'].width = 22
qa.column_dimensions['E'].width = 10
qa.column_dimensions['F'].width = 55

# ===== Title =====
qa.cell(row=1, column=1).value = "🔍 QA CHECK — Automated Consistency Validation"
qa.cell(row=1, column=1).font = Font(bold=True, size=16, color="FFFFFF")
qa.cell(row=1, column=1).fill = PatternFill("solid", fgColor="1F4E79")
qa.merge_cells("A1:F1")
qa.cell(row=1, column=1).alignment = Alignment(vertical="center", horizontal="left", indent=1)
qa.row_dimensions[1].height = 36

# ===== Section A: Summary =====
qa.cell(row=2, column=1).value = ""
row = 3

qa.cell(row=row, column=1).value = "A"
qa.cell(row=row, column=2).value = "SUMMARY"
for c in range(1, 7):
    qa.cell(row=row, column=c).fill = HEADER_FILL
    qa.cell(row=row, column=c).font = Font(bold=True, color="FFFFFF", size=12)
qa.row_dimensions[row].height = 26
qa.cell(row=row, column=2).alignment = Alignment(vertical="center")
row += 1

summary_start_row = row
# Placeholders — fill formulas after we know total checks
qa.cell(row=row, column=2).value = "Total Checks"
qa.cell(row=row, column=3).value = None  # Will fill later
row += 1
qa.cell(row=row, column=2).value = "Passed ✅"
pass_row = row
row += 1
qa.cell(row=row, column=2).value = "Failed ❌"
fail_row = row
row += 1
qa.cell(row=row, column=2).value = "Warnings ⚠️"
warn_row = row
row += 1
qa.cell(row=row, column=2).value = "Health Score"
health_row = row
row += 2

# ===== Section B: Media Consistency =====
qa.cell(row=row, column=1).value = "B"
qa.cell(row=row, column=2).value = "MEDIA CONSISTENCY (Daily Tracker ↔ Media Queue)"
for c in range(1, 7):
    qa.cell(row=row, column=c).fill = HEADER_FILL
    qa.cell(row=row, column=c).font = Font(bold=True, color="FFFFFF", size=12)
qa.row_dimensions[row].height = 26
qa.cell(row=row, column=2).alignment = Alignment(vertical="center")
row += 1

# Column headers
headers = ["#", "Check Name", "Expected", "Actual", "Status", "Details"]
for i, h in enumerate(headers, 1):
    c = qa.cell(row=row, column=i)
    c.value = h
    c.font = Font(bold=True, size=10)
    c.fill = SECTION_FILL
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = BORDER
row += 1

media_consistency_start = row
# Read Media Queue entries
check_num = 0
for mq_row in range(2, 50):
    ref = mq.cell(row=mq_row, column=5).value
    expected_media = mq.cell(row=mq_row, column=6).value
    if not ref or not expected_media:
        continue
    parsed = parse_ref(ref)
    if not parsed:
        continue
    week, day_short, tnum = parsed
    if day_short not in day_map or tnum not in t_to_media_col:
        continue
    dt_row = tweet_row(week, day_short)
    dt_col = t_to_media_col[tnum]
    dt_cell_ref = f"'Daily Tracker'!{col_letter(dt_col)}{dt_row}"
    mq_cell_ref = f"'Media Queue'!F{mq_row}"

    check_num += 1
    qa.cell(row=row, column=1).value = check_num
    qa.cell(row=row, column=2).value = f"Media Type — {ref}"
    qa.cell(row=row, column=3).value = f"={mq_cell_ref}"  # Expected
    qa.cell(row=row, column=4).value = f"={dt_cell_ref}"  # Actual
    # Status formula
    qa.cell(row=row, column=5).value = f'=IF(C{row}=D{row},"PASS","FAIL")'
    # Details
    qa.cell(row=row, column=6).value = (
        f'=IF(C{row}=D{row},"OK","Daily Tracker {col_letter(dt_col)}{dt_row} ' +
        f'should match Media Queue row {mq_row}")'
    )
    for c in range(1, 7):
        qa.cell(row=row, column=c).border = BORDER
        qa.cell(row=row, column=c).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True) if c != 6 and c != 2 else Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        qa.cell(row=row, column=c).font = Font(size=10)
    row += 1

media_consistency_end = row - 1
row += 1

# ===== Section C: Pillar-Channel-Posted As Rules =====
qa.cell(row=row, column=1).value = "C"
qa.cell(row=row, column=2).value = "PILLAR / CHANNEL / POSTED AS RULES"
for c in range(1, 7):
    qa.cell(row=row, column=c).fill = HEADER_FILL
    qa.cell(row=row, column=c).font = Font(bold=True, color="FFFFFF", size=12)
qa.row_dimensions[row].height = 26
qa.cell(row=row, column=2).alignment = Alignment(vertical="center")
row += 1

# Headers
for i, h in enumerate(headers, 1):
    c = qa.cell(row=row, column=i)
    c.value = h
    c.font = Font(bold=True, size=10)
    c.fill = SECTION_FILL
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = BORDER
row += 1

rules_start = row

# Build ranges across all 3 tweet slots for Daily Tracker (rows 3-94)
# Pillar ranges: G3:G94 (T1), O3:O94 (T2), W3:W94 (T3)
# Posted As ranges: K, S, AA
# Channel: H, P, X
# Media Type: L, T, AB
# Text: F, N, V

pillar_ranges = ['G3:G94', 'O3:O94', 'W3:W94']
posted_ranges = ['K3:K94', 'S3:S94', 'AA3:AA94']
channel_ranges = ['H3:H94', 'P3:P94', 'X3:X94']
media_ranges = ['L3:L94', 'T3:T94', 'AB3:AB94']
text_ranges = ['F3:F94', 'N3:N94', 'V3:V94']

def dt_ref(rng):
    return f"'Daily Tracker'!{rng}"

# Build multi-range SUMPRODUCT checks via helper formulas
# Rule C1: Competitor Comparison must NEVER be @ScreenifyStudio
# Count: for each tweet slot, count rows where pillar="Competitor Comparison" AND posted="@ScreenifyStudio"
comp_check_parts = []
for pr, pr_posted in zip(pillar_ranges, posted_ranges):
    comp_check_parts.append(
        f'COUNTIFS({dt_ref(pr)},"Competitor Comparison",{dt_ref(pr_posted)},"@ScreenifyStudio")'
    )
comp_formula = "=" + "+".join(comp_check_parts)

rules = [
    # (check_name, expected_formula, actual_formula, fail_detail)
    (
        "Rule: Competitor tweets NEVER from @ScreenifyStudio",
        "0",
        comp_formula,
        'Competitor Comparison tweets must be Personal only (protect brand from drama)'
    ),
    (
        "Rule: Feature Showcase must have Video/GIF media",
        "0",
        "=" + "+".join(
            f'COUNTIFS({dt_ref(pr)},"Feature Showcase",{dt_ref(mr)},"Screenshot")+'
            f'COUNTIFS({dt_ref(pr)},"Feature Showcase",{dt_ref(mr)},"None")+'
            f'COUNTIFS({dt_ref(pr)},"Feature Showcase",{dt_ref(mr)},"Chart")'
            for pr, mr in zip(pillar_ranges, media_ranges)
        ),
        'Feature Showcase tweets MUST have Video, GIF, or Thread+Images (no Screenshot/Chart/None)'
    ),
    (
        "Rule: Tutorial must have Video media",
        "0",
        "=" + "+".join(
            f'(COUNTIF({dt_ref(pr)},"Tutorial")-COUNTIFS({dt_ref(pr)},"Tutorial",{dt_ref(mr)},"Video")-'
            f'COUNTIFS({dt_ref(pr)},"Tutorial",{dt_ref(mr)},"GIF")-'
            f'COUNTIFS({dt_ref(pr)},"Tutorial",{dt_ref(mr)},"Thread+Images"))'
            for pr, mr in zip(pillar_ranges, media_ranges)
        ),
        'Tutorial tweets MUST have Video, GIF, or Thread+Images'
    ),
    (
        "Rule: Tweets posted should have Impressions logged",
        "0",
        "=" + "+".join(
            f'COUNTIFS({dt_ref(sr)},"Posted",{dt_ref(ir)},0)'
            for sr, ir in zip(
                ['I3:I94', 'Q3:Q94', 'Y3:Y94'],  # Status cols
                ['J3:J94', 'R3:R94', 'Z3:Z94'],  # Impressions cols
            )
        ),
        'If Status=Posted, Impressions should be >0. Log actual numbers.'
    ),
]

for check_name, expected, actual, detail in rules:
    qa.cell(row=row, column=1).value = f"C{row - rules_start + 1}"
    qa.cell(row=row, column=2).value = check_name
    qa.cell(row=row, column=3).value = int(expected) if expected.isdigit() else expected
    qa.cell(row=row, column=4).value = actual
    qa.cell(row=row, column=5).value = f'=IF(D{row}=C{row},"PASS","FAIL")'
    qa.cell(row=row, column=6).value = f'=IF(D{row}=C{row},"OK",D{row}&" violations: "&"{detail}")'
    for c in range(1, 7):
        qa.cell(row=row, column=c).border = BORDER
        qa.cell(row=row, column=c).font = Font(size=10)
        if c in [1, 3, 4, 5]:
            qa.cell(row=row, column=c).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        else:
            qa.cell(row=row, column=c).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    row += 1

rules_end = row - 1
row += 1

# ===== Section D: Required Fields =====
qa.cell(row=row, column=1).value = "D"
qa.cell(row=row, column=2).value = "REQUIRED FIELDS (Tweet text filled but metadata missing)"
for c in range(1, 7):
    qa.cell(row=row, column=c).fill = HEADER_FILL
    qa.cell(row=row, column=c).font = Font(bold=True, color="FFFFFF", size=12)
qa.row_dimensions[row].height = 26
qa.cell(row=row, column=2).alignment = Alignment(vertical="center")
row += 1

for i, h in enumerate(headers, 1):
    c = qa.cell(row=row, column=i)
    c.value = h
    c.font = Font(bold=True, size=10)
    c.fill = SECTION_FILL
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = BORDER
row += 1

required_start = row

required_checks = [
    (
        "Tweets with text but no Pillar",
        "=" + "+".join(
            f'SUMPRODUCT((LEN({dt_ref(tr)})>0)*(LEN({dt_ref(pr)})=0))'
            for tr, pr in zip(text_ranges, pillar_ranges)
        ),
        "Every tweet with text must have a Pillar assigned"
    ),
    (
        "Tweets with text but no Channel",
        "=" + "+".join(
            f'SUMPRODUCT((LEN({dt_ref(tr)})>0)*(LEN({dt_ref(cr)})=0))'
            for tr, cr in zip(text_ranges, channel_ranges)
        ),
        "Every tweet with text must have a Channel assigned"
    ),
    (
        "Tweets with text but no Media Type",
        "=" + "+".join(
            f'SUMPRODUCT((LEN({dt_ref(tr)})>0)*(LEN({dt_ref(mr)})=0))'
            for tr, mr in zip(text_ranges, media_ranges)
        ),
        "Every tweet with text should have Media Type set (use 'None' if text-only)"
    ),
    (
        "Tweets with text but no Posted As",
        "=" + "+".join(
            f'SUMPRODUCT((LEN({dt_ref(tr)})>0)*(LEN({dt_ref(pr)})=0))'
            for tr, pr in zip(text_ranges, posted_ranges)
        ),
        "Every tweet with text should have Posted As assigned"
    ),
]

for i, (check_name, actual, detail) in enumerate(required_checks, 1):
    qa.cell(row=row, column=1).value = f"D{i}"
    qa.cell(row=row, column=2).value = check_name
    qa.cell(row=row, column=3).value = 0
    qa.cell(row=row, column=4).value = actual
    qa.cell(row=row, column=5).value = f'=IF(D{row}=0,"PASS","FAIL")'
    qa.cell(row=row, column=6).value = f'=IF(D{row}=0,"OK",D{row}&" rows missing. {detail}")'
    for c in range(1, 7):
        qa.cell(row=row, column=c).border = BORDER
        qa.cell(row=row, column=c).font = Font(size=10)
        if c in [1, 3, 4, 5]:
            qa.cell(row=row, column=c).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        else:
            qa.cell(row=row, column=c).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    row += 1

required_end = row - 1
row += 1

# ===== Section E: Media Production Health =====
qa.cell(row=row, column=1).value = "E"
qa.cell(row=row, column=2).value = "MEDIA PRODUCTION HEALTH"
for c in range(1, 7):
    qa.cell(row=row, column=c).fill = HEADER_FILL
    qa.cell(row=row, column=c).font = Font(bold=True, color="FFFFFF", size=12)
qa.row_dimensions[row].height = 26
qa.cell(row=row, column=2).alignment = Alignment(vertical="center")
row += 1

for i, h in enumerate(headers, 1):
    c = qa.cell(row=row, column=i)
    c.value = h
    c.font = Font(bold=True, size=10)
    c.fill = SECTION_FILL
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = BORDER
row += 1

media_health_start = row

# Warnings (not failures): P0 tasks not ready
media_checks = [
    (
        "P0 media tasks still TODO",
        "0",
        '=COUNTIFS(\'Media Queue\'!B2:B50,"P0",\'Media Queue\'!J2:J50,"TODO")',
        "P0 assets block their tweets — ship these first",
        "WARN"
    ),
    (
        "P1 media tasks still TODO",
        "0",
        '=COUNTIFS(\'Media Queue\'!B2:B50,"P1",\'Media Queue\'!J2:J50,"TODO")',
        "P1 assets boost engagement but don't block",
        "WARN"
    ),
    (
        "Media Queue tasks with status 'Published'",
        "30",
        '=COUNTIF(\'Media Queue\'!J2:J50,"Published")',
        "Progress indicator — should grow over 90 days",
        "INFO"
    ),
    (
        "Tweets needing media (Status ≠ N/A)",
        "?",
        "=" + "+".join(
            f'COUNTIFS({dt_ref(msr)},"<>N/A",{dt_ref(msr)},"<>")'
            for msr in ['M3:M94', 'U3:U94', 'AC3:AC94']
        ),
        "Total tweets requiring media production",
        "INFO"
    ),
]

for i, (check_name, expected, actual, detail, level) in enumerate(media_checks, 1):
    qa.cell(row=row, column=1).value = f"E{i}"
    qa.cell(row=row, column=2).value = check_name
    qa.cell(row=row, column=3).value = expected if expected in ["?", "30"] else int(expected)
    qa.cell(row=row, column=4).value = actual
    if level == "INFO":
        qa.cell(row=row, column=5).value = '="INFO"'
    elif level == "WARN":
        qa.cell(row=row, column=5).value = f'=IF(D{row}=0,"PASS","WARN")'
    qa.cell(row=row, column=6).value = detail
    for c in range(1, 7):
        qa.cell(row=row, column=c).border = BORDER
        qa.cell(row=row, column=c).font = Font(size=10)
        if c in [1, 3, 4, 5]:
            qa.cell(row=row, column=c).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        else:
            qa.cell(row=row, column=c).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    row += 1

media_health_end = row - 1

# ===== Fill Summary formulas =====
# Check ranges for pass/fail: Section B (media consistency) + C (rules) + D (required)
# Section E is warnings only, separate

status_ranges = [
    f"E{media_consistency_start}:E{media_consistency_end}",
    f"E{rules_start}:E{rules_end}",
    f"E{required_start}:E{required_end}",
]
warn_ranges = [f"E{media_health_start}:E{media_health_end}"]

total_formula = "=" + "+".join(f'COUNTA({r})' for r in status_ranges)
pass_formula = "=" + "+".join(f'COUNTIF({r},"PASS")' for r in status_ranges)
fail_formula = "=" + "+".join(f'COUNTIF({r},"FAIL")' for r in status_ranges)
warn_formula = "=" + "+".join(f'COUNTIF({r},"WARN")' for r in warn_ranges)

qa.cell(row=summary_start_row, column=3).value = total_formula
qa.cell(row=pass_row, column=3).value = pass_formula
qa.cell(row=fail_row, column=3).value = fail_formula
qa.cell(row=warn_row, column=3).value = warn_formula
qa.cell(row=health_row, column=3).value = f"=IF(C{summary_start_row}=0,0,C{pass_row}/C{summary_start_row})"
qa.cell(row=health_row, column=3).number_format = "0.0%"

# Summary styling
for r in [summary_start_row, pass_row, fail_row, warn_row, health_row]:
    qa.cell(row=r, column=2).font = Font(bold=True, size=11)
    qa.cell(row=r, column=3).font = Font(bold=True, size=11)
    qa.cell(row=r, column=2).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    qa.cell(row=r, column=3).alignment = Alignment(horizontal="center", vertical="center")
    qa.cell(row=r, column=2).border = BORDER
    qa.cell(row=r, column=3).border = BORDER
    qa.row_dimensions[r].height = 22

# Health score conditional formatting
qa.conditional_formatting.add(
    f"C{health_row}",
    CellIsRule(operator="greaterThanOrEqual", formula=["0.95"], fill=PASS_FILL, font=Font(bold=True, color="006100", size=12))
)
qa.conditional_formatting.add(
    f"C{health_row}",
    CellIsRule(operator="between", formula=["0.80", "0.9499"], fill=WARN_FILL, font=Font(bold=True, color="9C5700", size=12))
)
qa.conditional_formatting.add(
    f"C{health_row}",
    CellIsRule(operator="lessThan", formula=["0.80"], fill=FAIL_FILL, font=Font(bold=True, color="9C0006", size=12))
)

# Fail count highlighting
qa.conditional_formatting.add(
    f"C{fail_row}",
    CellIsRule(operator="greaterThan", formula=["0"], fill=FAIL_FILL, font=Font(bold=True, color="9C0006"))
)
qa.conditional_formatting.add(
    f"C{fail_row}",
    CellIsRule(operator="equal", formula=["0"], fill=PASS_FILL, font=Font(bold=True, color="006100"))
)

# ===== Conditional formatting for Status column across all check sections =====
all_status_rng = f"E{media_consistency_start}:E{media_health_end}"
qa.conditional_formatting.add(all_status_rng, CellIsRule(operator="equal", formula=['"PASS"'], fill=PASS_FILL, font=Font(bold=True, color="006100")))
qa.conditional_formatting.add(all_status_rng, CellIsRule(operator="equal", formula=['"FAIL"'], fill=FAIL_FILL, font=Font(bold=True, color="9C0006")))
qa.conditional_formatting.add(all_status_rng, CellIsRule(operator="equal", formula=['"WARN"'], fill=WARN_FILL, font=Font(bold=True, color="9C5700")))
qa.conditional_formatting.add(all_status_rng, CellIsRule(operator="equal", formula=['"INFO"'], fill=PatternFill("solid", fgColor="D9E1F2"), font=Font(bold=True, color="1F4E79")))

# ===== Freeze pane =====
qa.freeze_panes = "A4"

# ===== Instructions footer =====
instr_row = media_health_end + 3
qa.cell(row=instr_row, column=1).value = "ℹ️ HOW TO USE"
qa.cell(row=instr_row, column=1).font = Font(bold=True, size=11, color="FFFFFF")
qa.cell(row=instr_row, column=1).fill = PatternFill("solid", fgColor="7030A0")
qa.merge_cells(start_row=instr_row, start_column=1, end_row=instr_row, end_column=6)
qa.cell(row=instr_row, column=1).alignment = Alignment(vertical="center", horizontal="left", indent=1)
qa.row_dimensions[instr_row].height = 22

instructions = [
    "• This sheet runs automatically. Every time you edit Daily Tracker or Media Queue, checks re-calculate.",
    "• Green PASS = good. Red FAIL = must fix. Yellow WARN = not blocking but should address.",
    "• Target: Health Score ≥ 95%. If you ever see < 95%, scroll down to find the failing rows.",
    "• When adding a new tweet to Daily Tracker: fill Pillar, Channel, Media Type, Posted As → Section D will turn green.",
    "• When adding a new task to Media Queue: go back to Daily Tracker and update the matching cell → Section B will turn green.",
    "• Section E (Media Production Health) tracks progress — P0 TODO count should drop to 0 by Week 1 Friday for Week 1 tasks.",
]

for i, text in enumerate(instructions, 1):
    r = instr_row + i
    qa.cell(row=r, column=1).value = text
    qa.cell(row=r, column=1).font = Font(size=10)
    qa.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    qa.cell(row=r, column=1).alignment = Alignment(vertical="center", horizontal="left", wrap_text=True, indent=2)
    qa.row_dimensions[r].height = 22

# ===== Default row heights for check rows =====
for r in range(media_consistency_start, media_health_end + 1):
    if qa.row_dimensions[r].height is None:
        qa.row_dimensions[r].height = 28

wb.save(FILE)
print(f"QA Check sheet created.")
print(f"- {media_consistency_end - media_consistency_start + 1} media consistency checks (Daily Tracker ↔ Media Queue)")
print(f"- {rules_end - rules_start + 1} pillar/channel/posted-as rule checks")
print(f"- {required_end - required_start + 1} required field checks")
print(f"- {media_health_end - media_health_start + 1} media production health indicators")
print(f"- Live formulas: re-check on every edit")
print(f"- Conditional formatting: green PASS / red FAIL / yellow WARN")
