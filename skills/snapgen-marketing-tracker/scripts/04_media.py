"""
Patch v3: Add Media tracking
1. Add "Media Type" + "Media Status" columns for each tweet (T1/T2/T3)
2. Pre-fill Media Type based on pillar (smart defaults)
3. Create "Media Production Queue" sheet to track video/screenshot tasks
4. Update banner to mention media tracking
"""
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

FILE = "mnt/Screenify Studio Cowork/Screenify-90-Day-Tracker.xlsx"
wb = load_workbook(FILE)
ws = wb['Daily Tracker']

# ===== Unmerge banner first =====
for merged in list(ws.merged_cells.ranges):
    if merged.min_row == 2 and merged.max_row == 2:
        ws.unmerge_cells(str(merged))

# ===== Current columns after patch v2 =====
# T1: text=6, pillar=7, channel=8, status=9, impressions=10, posted_as=11
# T2: text=12, pillar=13, channel=14, status=15, impressions=16, posted_as=17
# T3: text=18, pillar=19, channel=20, status=21, impressions=22, posted_as=23
# Long-form=24 ...

# ===== Insert Media Type + Media Status after each Posted As =====
# Working backwards: insert at col 24, 18, 12 (each inserts 2 cols)
insertions = [
    (24, ["T3 Media Type", "T3 Media Status"]),
    (18, ["T2 Media Type", "T2 Media Status"]),
    (12, ["T1 Media Type", "T1 Media Status"]),
]

for col_idx, headers in insertions:
    for i, h in enumerate(headers):
        ws.insert_cols(col_idx + i)
        cell = ws.cell(row=1, column=col_idx + i)
        cell.value = h
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="7030A0")  # purple for media
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

# ===== New column positions =====
# T1: text=6, pillar=7, channel=8, status=9, imp=10, posted=11, media_type=12, media_status=13
# T2: text=14, pillar=15, channel=16, status=17, imp=18, posted=19, media_type=20, media_status=21
# T3: text=22, pillar=23, channel=24, status=25, imp=26, posted=27, media_type=28, media_status=29

media_type_cols = [12, 20, 28]
media_status_cols = [13, 21, 29]
pillar_cols = [7, 15, 23]

# ===== Data validation =====
dv_type = DataValidation(
    type="list",
    formula1='"None,Screenshot,GIF,Video,Thread+Images,Chart"',
    allow_blank=True
)
ws.add_data_validation(dv_type)

dv_status = DataValidation(
    type="list",
    formula1='"TODO,Draft,Ready,Published,N/A"',
    allow_blank=True
)
ws.add_data_validation(dv_status)

for col in media_type_cols:
    letter = ws.cell(row=1, column=col).column_letter
    dv_type.add(f"{letter}3:{letter}94")
    ws.column_dimensions[letter].width = 14

for col in media_status_cols:
    letter = ws.cell(row=1, column=col).column_letter
    dv_status.add(f"{letter}3:{letter}94")
    ws.column_dimensions[letter].width = 13

# ===== Pre-fill Media Type by pillar =====
# Pillar → recommended media
pillar_to_media = {
    "Build-in-Public": "Screenshot",      # code, metrics, git stats
    "Feature Showcase": "Video",           # MUST have video/GIF demo
    "Tutorial": "Video",                   # video tutorial
    "Behind-the-Scenes": "Screenshot",     # desk photo, bug screenshot
    "Customer Stories": "Screenshot",      # testimonial screenshot
    "Competitor Comparison": "GIF",        # side-by-side demo
}

filled = 0
for row in range(3, 95):
    for pillar_col, media_col, status_col in zip(pillar_cols, media_type_cols, media_status_cols):
        p = ws.cell(row=row, column=pillar_col).value
        if p and p in pillar_to_media:
            media = pillar_to_media[p]
            ws.cell(row=row, column=media_col).value = media
            ws.cell(row=row, column=media_col).alignment = Alignment(horizontal="center", vertical="center")
            # Media status default
            ws.cell(row=row, column=status_col).value = "TODO" if media != "None" else "N/A"
            ws.cell(row=row, column=status_col).alignment = Alignment(horizontal="center", vertical="center")
            filled += 1

# ===== Conditional formatting for Media Status =====
from openpyxl.formatting.rule import CellIsRule
green_fill = PatternFill("solid", fgColor="C6EFCE")
yellow_fill = PatternFill("solid", fgColor="FFEB9C")
red_fill = PatternFill("solid", fgColor="FFC7CE")
gray_fill = PatternFill("solid", fgColor="E7E6E6")

for col in media_status_cols:
    letter = ws.cell(row=1, column=col).column_letter
    rng = f"{letter}3:{letter}94"
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Published"'], fill=green_fill))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Ready"'], fill=green_fill))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Draft"'], fill=yellow_fill))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"TODO"'], fill=red_fill))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"N/A"'], fill=gray_fill))

# ===== Update banner =====
total_cols = ws.max_column
ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=total_cols)
ws.cell(row=2, column=1).value = (
    "★ EXAMPLE CONTENT — All 12 weeks pre-filled. "
    '"Day X/90" = PUBLIC journey (app was built in 4 months of silence before Day 1). '
    "Posted As: Personal 80% / @ScreenifyStudio 20%. "
    "Media: 70% tweets should have visual (Feature Showcase + Tutorial = 100% video/GIF). Red=TODO, Yellow=Draft, Green=Ready/Published."
)
ws.cell(row=2, column=1).fill = PatternFill("solid", fgColor="FFF2CC")
ws.cell(row=2, column=1).font = Font(bold=True, italic=True, color="7F6000", size=10)
ws.cell(row=2, column=1).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws.row_dimensions[2].height = 48

# ===== Create "Media Production Queue" sheet =====
if "Media Queue" in wb.sheetnames:
    del wb["Media Queue"]
mq = wb.create_sheet("Media Queue")

# Headers
headers = [
    "ID", "Priority", "Week", "Day", "Tweet Ref", "Media Type", "Description",
    "Tool", "Duration/Size", "Status", "File Path / URL", "Notes"
]
for i, h in enumerate(headers, 1):
    cell = mq.cell(row=1, column=i)
    cell.value = h
    cell.font = Font(bold=True, color="FFFFFF", size=11)
    cell.fill = PatternFill("solid", fgColor="7030A0")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

# Column widths
widths = [6, 10, 8, 10, 12, 14, 40, 14, 14, 12, 30, 25]
for i, w in enumerate(widths, 1):
    mq.column_dimensions[mq.cell(row=1, column=i).column_letter].width = w

mq.row_dimensions[1].height = 32

# Pre-populate with high-priority media production tasks
# Focus on Week 1-2 must-have media + key recurring videos
queue_items = [
    # (Priority, Week, Day, TweetRef, MediaType, Description, Tool, Duration, Status, Notes)
    ("P0", 1, "Mon", "W1-Mon-T1", "Video", "Breaking silence launch video: 4mo timelapse + app demo", "Screenify", "30s", "TODO", "Hook — needs to be perfect. Git graph timelapse + editor beauty shot."),
    ("P0", 1, "Mon", "W1-Mon-T2", "Thread+Images", "4 feature showcase screenshots (Rust/Metal, auto-zoom, camera, export)", "Screenify+Figma", "4 imgs", "TODO", "Thread reply chain"),
    ("P0", 1, "Mon", "W1-Mon-T3", "Screenshot", "Desk photo 11pm — authentic, not staged", "iPhone", "1 img", "TODO", "Natural lighting, some clutter OK"),
    ("P0", 1, "Tue", "W1-Tue-T1", "GIF", "Auto-zoom feature demo (10-15s loop)", "Screenify→Gifski", "15s", "TODO", "Must loop cleanly"),
    ("P0", 1, "Wed", "W1-Wed-T2", "Video", "Camera overlay feature demo", "Screenify", "20s", "TODO", "Show circular + rectangular variants"),
    ("P0", 1, "Thu", "W1-Thu-T1", "Chart", "Week 1 metrics summary (followers, waitlist, DMs)", "Figma", "1 img", "TODO", "Branded template"),
    ("P0", 1, "Fri", "W1-Fri-T1", "Video", "Week 1 recap video (1min)", "Screenify+iMovie", "60s", "TODO", "Face cam + screen recording"),

    ("P1", 2, "Mon", "W2-Mon-T1", "Screenshot", "Beta tester count visualization", "Figma", "1 img", "TODO", "Anonymized avatars"),
    ("P1", 2, "Tue", "W2-Tue-T2", "Screenshot", "Testimonial DM (blur name)", "iPhone", "1 img", "TODO", "Ask permission first"),
    ("P1", 2, "Wed", "W2-Wed-T3", "GIF", "Bug fix before/after comparison", "Screenify", "10s", "TODO", "Split screen"),
    ("P1", 2, "Thu", "W2-Thu-T1", "Chart", "Week 2 metrics dashboard", "Figma", "1 img", "TODO", "Reuse W1 template"),

    ("P1", 3, "Wed", "W3-Wed-T2", "Screenshot", "Landing page before/after hero rewrite", "Screenify", "2 imgs", "TODO", "Side-by-side"),
    ("P1", 3, "Fri", "W3-Fri-T2", "Chart", "SEO keyword research screenshot", "Ahrefs/Figma", "1 img", "TODO", "Highlight top 5 targets"),

    ("P0", 4, "Tue", "W4-Tue-T1", "Video", "First YouTube tutorial: 'Edit demo in 10min'", "Screenify+FCP", "8-10min", "TODO", "Face cam + screen + b-roll"),
    ("P1", 4, "Thu", "W4-Thu-T2", "Screenshot", "First paying user notification screenshot", "Stripe", "1 img", "TODO", "Blur amount/email"),

    ("P0", 5, "Mon", "W5-Mon-T2", "Thread+Images", "Product Hunt asset gallery (5-6 screenshots)", "Figma", "6 imgs", "TODO", "PH gallery spec: 1270x760"),
    ("P0", 5, "Wed", "W5-Wed-T2", "Video", "Product Hunt launch video (60-90s)", "Screenify+FCP", "90s", "TODO", "Critical asset — plan storyboard"),
    ("P1", 5, "Fri", "W5-Fri-T1", "GIF", "PH hero GIF animated logo reveal", "Figma+Gifski", "3s loop", "TODO", "Brand identity"),

    ("P1", 6, "Mon", "W6-Mon-T2", "Screenshot", "IH guest post preview", "Browser", "1 img", "TODO", "Social card"),
    ("P1", 6, "Thu", "W6-Thu-T1", "Chart", "Growth chart 6 weeks", "Figma", "1 img", "TODO", "Show hockey stick"),

    ("P0", 7, "Wed", "W7-Wed-T1", "Video", "Pre-launch hype video for email list", "Screenify+FCP", "45s", "TODO", "Personal, camera-on"),

    ("P0", 8, "Thu", "W8-Thu-T1", "Video", "48h countdown teaser", "Figma+Screenify", "15s", "TODO", "Animation + text"),

    ("P0", 9, "Mon", "W9-Mon-T1", "Thread+Images", "LAUNCH DAY thread: 8-10 images hero → features → social proof", "Figma+Screenify", "10 imgs", "TODO", "Most important asset of 90 days"),
    ("P0", 9, "Tue", "W9-Tue-T1", "Video", "Launch day celebration/numbers video", "Screenify", "30s", "TODO", "Real-time reaction"),
    ("P0", 9, "Fri", "W9-Fri-T1", "Chart", "PH launch results recap", "Figma", "1 img", "TODO", "Rank, votes, signups"),

    ("P1", 10, "Tue", "W10-Tue-T1", "Screenshot", "First case study testimonial", "Figma", "1 img", "TODO", "Quote card template"),
    ("P1", 10, "Thu", "W10-Thu-T2", "Video", "YouTube reviewer outreach demo reel", "Screenify", "60s", "TODO", "For cold email attachments"),

    ("P1", 11, "Wed", "W11-Wed-T1", "Chart", "Conversion funnel visualization", "Figma", "1 img", "TODO", "Waitlist→Trial→Paid"),

    ("P0", 12, "Mon", "W12-Mon-T1", "Chart", "90-day retrospective infographic", "Figma", "1 img", "TODO", "Hero asset for recap thread"),
    ("P0", 12, "Fri", "W12-Fri-T1", "Video", "90-day journey recap video (2min)", "Screenify+FCP", "120s", "TODO", "Emotional, milestone clips"),
]

# Conditional formatting for Priority
priority_fills = {"P0": "FFC7CE", "P1": "FFEB9C", "P2": "D9E1F2"}
status_fills = {"TODO": "FFC7CE", "Draft": "FFEB9C", "Ready": "C6EFCE", "Published": "70AD47"}

for idx, item in enumerate(queue_items, start=2):
    prio, week, day, tweet_ref, mtype, desc, tool, duration, status, notes = item
    mq.cell(row=idx, column=1).value = idx - 1
    mq.cell(row=idx, column=2).value = prio
    mq.cell(row=idx, column=3).value = week
    mq.cell(row=idx, column=4).value = day
    mq.cell(row=idx, column=5).value = tweet_ref
    mq.cell(row=idx, column=6).value = mtype
    mq.cell(row=idx, column=7).value = desc
    mq.cell(row=idx, column=8).value = tool
    mq.cell(row=idx, column=9).value = duration
    mq.cell(row=idx, column=10).value = status
    mq.cell(row=idx, column=11).value = ""
    mq.cell(row=idx, column=12).value = notes

    # Priority fill
    if prio in priority_fills:
        mq.cell(row=idx, column=2).fill = PatternFill("solid", fgColor=priority_fills[prio])
        mq.cell(row=idx, column=2).font = Font(bold=True)
    # Status fill
    if status in status_fills:
        fill_color = status_fills[status]
        fc = Font(bold=True, color="FFFFFF" if status == "Published" else "000000")
        mq.cell(row=idx, column=10).fill = PatternFill("solid", fgColor=fill_color)
        mq.cell(row=idx, column=10).font = fc

    # Alignment
    for col in range(1, 13):
        mq.cell(row=idx, column=col).alignment = Alignment(horizontal="center" if col not in [7, 12] else "left", vertical="center", wrap_text=True)

    mq.row_dimensions[idx].height = 32

# Data validation on Media Queue
dv_prio = DataValidation(type="list", formula1='"P0,P1,P2"', allow_blank=True)
dv_mtype = DataValidation(type="list", formula1='"None,Screenshot,GIF,Video,Thread+Images,Chart"', allow_blank=True)
dv_mstatus = DataValidation(type="list", formula1='"TODO,Draft,Ready,Published"', allow_blank=True)
mq.add_data_validation(dv_prio)
mq.add_data_validation(dv_mtype)
mq.add_data_validation(dv_mstatus)
dv_prio.add(f"B2:B200")
dv_mtype.add(f"F2:F200")
dv_mstatus.add(f"J2:J200")

# Freeze header
mq.freeze_panes = "A2"

# Auto filter
mq.auto_filter.ref = f"A1:L{len(queue_items) + 1}"

# Summary box at the bottom
summary_row = len(queue_items) + 4
mq.cell(row=summary_row, column=1).value = "MEDIA PRODUCTION NOTES"
mq.cell(row=summary_row, column=1).font = Font(bold=True, size=12, color="FFFFFF")
mq.cell(row=summary_row, column=1).fill = PatternFill("solid", fgColor="7030A0")
mq.merge_cells(start_row=summary_row, start_column=1, end_row=summary_row, end_column=12)
mq.cell(row=summary_row, column=1).alignment = Alignment(vertical="center", horizontal="left", indent=1)
mq.row_dimensions[summary_row].height = 24

notes = [
    "",
    "PRIORITY LEVELS",
    "  P0 = Critical. Tweet doesn't work without it. Block launch if not ready.",
    "  P1 = Important. Tweet is ~50% weaker without it. Ship anyway if blocked.",
    "  P2 = Nice-to-have. Text-only backup acceptable.",
    "",
    "TOOLS (recommended)",
    "  • Screen recording: Screenify Studio (dogfood your own app)",
    "  • GIF export: Gifski (Mac) or convert Screenify MP4 → ezgif.com",
    "  • Graphics/charts: Figma (free tier)",
    "  • Video editing: Final Cut Pro / iMovie / DaVinci Resolve (free)",
    "  • Thumbnails: Figma + Screenify export",
    "",
    "PRODUCTION BATCHING",
    "  Batch record 1x/week (Sunday 2h block): record all demo videos for the week.",
    "  Batch design 1x/week (Sunday 1h block): create all charts/screenshots in Figma.",
    "  Solo founder reality: if you don't batch, you'll skip media and engagement dies.",
    "",
    "SPEC CHEAT SHEET",
    "  • Twitter video: MP4, 1920×1080 or 1280×720, <2:20, <512MB",
    "  • Twitter image: 1600×900 (16:9 card) or 1080×1350 (portrait)",
    "  • GIF: <15MB, <15s, loop cleanly",
    "  • PH gallery: 1270×760 PNG, max 6 images",
    "  • YouTube thumbnail: 1280×720",
    "",
    "FALLBACK RULE",
    "  If media not ready by posting time: delay tweet OR post text-only with promise ('demo in reply tomorrow').",
    "  Never ghost the tweet. Reply chain keeps impressions alive.",
]

for i, text in enumerate(notes, start=summary_row + 1):
    cell = mq.cell(row=i, column=1)
    cell.value = text
    if text.strip() and not text.startswith("  ") and text.strip() == text.strip().upper() and len(text.strip()) > 3:
        cell.font = Font(bold=True, size=11, color="1F4E79")
    else:
        cell.font = Font(size=10)
    mq.merge_cells(start_row=i, start_column=1, end_row=i, end_column=12)
    cell.alignment = Alignment(vertical="center", horizontal="left", wrap_text=True, indent=1)

wb.save(FILE)

# Print summary
p0_count = sum(1 for x in queue_items if x[0] == "P0")
p1_count = sum(1 for x in queue_items if x[0] == "P1")
print(f"Patched v3 successfully.")
print(f"- Added {len(media_type_cols)} Media Type + {len(media_status_cols)} Media Status columns to Daily Tracker")
print(f"- Pre-filled {filled} media cells based on pillar (Feature/Tutorial → Video)")
print(f"- Added conditional formatting (red TODO / yellow Draft / green Ready)")
print(f"- Created 'Media Queue' sheet with {len(queue_items)} tasks ({p0_count} P0, {p1_count} P1)")
print(f"- Added production notes: tools, batching, specs, fallback rules")
