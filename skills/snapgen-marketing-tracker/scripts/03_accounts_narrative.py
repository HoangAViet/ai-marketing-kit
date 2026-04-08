"""
Patch v2:
1. Rewrite W1 Mon T1 with honest 4-month backstory
2. Add "Posted As" column after each tweet (Personal / @ScreenifyStudio / Both)
3. Add Account Strategy section to Content Mix Rules sheet
4. Add clarification banner about "Day X/90" meaning
"""
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

FILE = "mnt/Screenify Studio Cowork/Screenify-90-Day-Tracker.xlsx"
wb = load_workbook(FILE)
ws = wb['Daily Tracker']

# ===== 1. Rewrite W1 Mon T1 =====
new_w1_mon_t1 = (
    "4 months heads-down building Screenify Studio in a cave.\n\n"
    "Today I break the silence.\n\n"
    "Next 90 days: ship in public, share the journey, learn out loud.\n\n"
    "Goal: 50 paying users by Day 90.\n\n"
    "Following along? 👇"
)
# Day 1 Mon row = 3 (header=1, banner=2, day1=3)
ws.cell(row=3, column=6).value = new_w1_mon_t1

# Also fix W1 Mon T2 to reinforce the backstory
new_w1_mon_t2 = (
    "What I built in those 4 silent months:\n\n"
    "→ Native macOS screen recorder (Rust + Metal)\n"
    "→ Cinematic auto-zoom + camera overlay\n"
    "→ 3.1x faster exports than competitors\n"
    "→ 50+ features shipped solo\n\n"
    "Now it's time to find out if anyone wants it."
)
ws.cell(row=3, column=11).value = new_w1_mon_t2

# Unmerge banner BEFORE column inserts (otherwise merge ranges get corrupted)
for merged in list(ws.merged_cells.ranges):
    if merged.min_row == 2 and merged.max_row == 2:
        ws.unmerge_cells(str(merged))

# ===== 2. Add "Posted As" column — insert after each tweet's Impressions =====
# Current cols: T1 = 6,7,8,9,10 | T2 = 11..15 | T3 = 16..20 | Long-form = 21 ...
# Insert "Posted As" after col 10, 15, 20 → but insert causes shift
# Simpler: insert 3 columns at positions 11, 16, 21 working backward

# Insert at col 21 first (T3 Posted As), then 16, then 11
insertions = [
    (21, "T3 Posted As"),
    (16, "T2 Posted As"),
    (11, "T1 Posted As"),
]
for col_idx, header_name in insertions:
    ws.insert_cols(col_idx)
    ws.cell(row=1, column=col_idx).value = header_name
    ws.cell(row=1, column=col_idx).font = Font(bold=True, color="FFFFFF")
    ws.cell(row=1, column=col_idx).fill = PatternFill("solid", fgColor="4472C4")
    ws.cell(row=1, column=col_idx).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

# Now data validation for Posted As columns — find new positions
# After 3 inserts, T1 Posted As = col 11, T2 = col 17, T3 = col 23
posted_as_cols = [11, 17, 23]
dv = DataValidation(type="list", formula1='"Personal,@ScreenifyStudio,Both (RT)"', allow_blank=True)
ws.add_data_validation(dv)
for col in posted_as_cols:
    col_letter = ws.cell(row=1, column=col).column_letter
    dv.add(f"{col_letter}3:{col_letter}94")

# Set width for new cols
for col in posted_as_cols:
    col_letter = ws.cell(row=1, column=col).column_letter
    ws.column_dimensions[col_letter].width = 14

# ===== 3. Pre-fill Posted As with smart defaults =====
# Rule: Most content = Personal (80%), product updates / changelog = @ScreenifyStudio (20%)
# Pillar-based default:
#   Build-in-Public → Personal
#   Feature Showcase → Both (RT)
#   Tutorial → Personal
#   Behind-the-Scenes → Personal
#   Customer Stories → Both (RT)
#   Competitor Comparison → Personal
pillar_to_account = {
    "Build-in-Public": "Personal",
    "Feature Showcase": "Both (RT)",
    "Tutorial": "Personal",
    "Behind-the-Scenes": "Personal",
    "Customer Stories": "Both (RT)",
    "Competitor Comparison": "Personal",
}

# Pillar columns after insertion: T1 Pillar=7, T2 Pillar=13, T3 Pillar=19
# Posted As: T1=11, T2=17, T3=23
pillar_to_posted = [(7, 11), (13, 17), (19, 23)]
for row in range(3, 95):
    for pillar_col, posted_col in pillar_to_posted:
        p = ws.cell(row=row, column=pillar_col).value
        if p and p in pillar_to_account:
            ws.cell(row=row, column=posted_col).value = pillar_to_account[p]
            ws.cell(row=row, column=posted_col).alignment = Alignment(horizontal="center", vertical="center")

# ===== 4. Update banner row 2 =====
# Need to find merged range and update text
ws.cell(row=2, column=1).value = (
    "★ EXAMPLE CONTENT — All 12 weeks (Mon-Fri) pre-filled. "
    '"Day X/90" = days of PUBLIC journey (NOT total dev time — app was built in 4 months of silence before Day 1). '
    "Posted As column: Personal (80%) / @ScreenifyStudio (20%) / Both (RT). Edit freely."
)

# Fix merge range for new width (was 25 cols, now 28 cols)
from openpyxl.utils import get_column_letter
ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=28)
ws.cell(row=2, column=1).fill = PatternFill("solid", fgColor="FFF2CC")
ws.cell(row=2, column=1).font = Font(bold=True, italic=True, color="7F6000", size=10)
ws.cell(row=2, column=1).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws.row_dimensions[2].height = 40

# ===== 5. Update Content Mix Rules sheet — add Account Strategy =====
mix_ws = wb['Content Mix Rules']

# Find last used row
last_row = mix_ws.max_row + 2

# Add Account Strategy section
sections = [
    ("ACCOUNT STRATEGY: Personal vs @ScreenifyStudio (80/20 Rule)", "header"),
    ("", "blank"),
    ("Solo founders at early stage should post 80% from Personal account, 20% from Brand account.", "body"),
    ("Why: People follow people. Brand accounts feel corporate and struggle to grow from zero.", "body"),
    ("Copy proven founders: Pieter Levels (@levelsio), Marc Lou (@marc_louvion), Tony Dinh (@tdinh_me).", "body"),
    ("", "blank"),
    ("DISTRIBUTION RULES", "subheader"),
    ("", "blank"),
    ("Pillar → Default Account:", "body"),
    ("  • Build-in-Public → Personal (your story, your voice)", "body"),
    ("  • Feature Showcase → Both (Personal tweets, @ScreenifyStudio retweets after 1-2h)", "body"),
    ("  • Tutorial → Personal (teaching builds personal authority)", "body"),
    ("  • Behind-the-Scenes → Personal (human, relatable)", "body"),
    ("  • Customer Stories → Both (Personal shares, @ScreenifyStudio retweets as social proof)", "body"),
    ("  • Competitor Comparison → Personal ONLY (never drag brand into drama)", "body"),
    ("", "blank"),
    ("CROSS-POST PLAYBOOK", "subheader"),
    ("", "blank"),
    ("Big milestone (launch, MRR, user count):", "body"),
    ("  1. Personal posts first (raw, emotional)", "body"),
    ("  2. Wait 1-2 hours", "body"),
    ("  3. @ScreenifyStudio retweets with brief comment", "body"),
    ("", "blank"),
    ("Product changelog / release notes:", "body"),
    ("  1. @ScreenifyStudio posts first (product voice)", "body"),
    ("  2. Personal retweets with personal take ('why I shipped this')", "body"),
    ("", "blank"),
    ("Opinion / hot take / drama:", "body"),
    ("  → Personal ONLY. Never from @ScreenifyStudio. Brand accounts that take sides lose customers.", "body"),
    ("", "blank"),
    ("Customer testimonial / review:", "body"),
    ("  1. Personal shares first with context ('this made my week')", "body"),
    ("  2. @ScreenifyStudio retweets for permanent social proof", "body"),
    ("", "blank"),
    ("WHY NOT 100% BRAND?", "subheader"),
    ("", "blank"),
    ("At 0-1000 followers, brand accounts get 1/10 the engagement of personal accounts.", "body"),
    ("Your face + name + story builds trust faster than a logo.", "body"),
    ("Brand account becomes primary ONLY when you have a team of 3+ or $10k+ MRR.", "body"),
    ("Until then: Personal is the MEGAPHONE, Brand is the ARCHIVE.", "body"),
    ("", "blank"),
    ("WHAT @ScreenifyStudio SHOULD DO (while you're solo)", "subheader"),
    ("", "blank"),
    ("  • Post 2-3x/week: changelog, feature launches, user milestones", "body"),
    ("  • Retweet 80% of your personal Screenify tweets (after 1-2h delay)", "body"),
    ("  • Reply to support questions professionally", "body"),
    ("  • Share customer-generated content (UGC)", "body"),
    ("  • NEVER post opinions, memes, or reactive content", "body"),
    ("", "blank"),
    ("TIMELINE CLARIFICATION: 'Day X/90'", "header"),
    ("", "blank"),
    ("'Day X/90' in this tracker = days of PUBLIC journey (building in public).", "body"),
    ("It does NOT mean Day X of total development.", "body"),
    ("Screenify Studio was built over ~4 months in silence before Day 1 of this 90-day plan.", "body"),
    ("Week 1 tweets acknowledge this backstory honestly — never pretend this is a new project.", "body"),
    ("If asked 'how long did it take to build?' — answer: ~4 months before going public + ongoing iteration.", "body"),
]

row = last_row
for text, style in sections:
    cell = mix_ws.cell(row=row, column=1)
    cell.value = text
    if style == "header":
        cell.font = Font(bold=True, size=13, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4472C4")
        mix_ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        mix_ws.row_dimensions[row].height = 24
        cell.alignment = Alignment(vertical="center", horizontal="left", indent=1)
    elif style == "subheader":
        cell.font = Font(bold=True, size=11, color="1F4E79")
        mix_ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        cell.alignment = Alignment(vertical="center", horizontal="left", indent=1)
    elif style == "body":
        cell.font = Font(size=10)
        mix_ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        cell.alignment = Alignment(vertical="center", horizontal="left", wrap_text=True, indent=2)
    row += 1

wb.save(FILE)
print("Patched successfully.")
print(f"- W1 Mon T1 rewritten with 4-month backstory")
print(f"- W1 Mon T2 rewritten to showcase what was built")
print(f"- Added 3 'Posted As' columns (T1/T2/T3) with dropdowns")
print(f"- Pre-filled {92-2} rows × 3 = up to 270 Posted As cells based on pillar")
print(f"- Added Account Strategy 80/20 section to Content Mix Rules")
print(f"- Added 'Day X/90' timeline clarification")
print(f"- Updated banner to explain 4-month backstory")
