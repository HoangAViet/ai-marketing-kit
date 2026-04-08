"""Step 7: Rewrite README with full 12-sheet documentation + fill weekends with bonus pool.

Runs AFTER 06_bonus_pool.py. Patches 2 gaps in the template:
1. README only documents 7 sheets but file has 12 — adds QA Check, Content Mix Rules,
   Media Queue, Bonus Content Pool, plus 9 pillars + account strategy + troubleshooting.
2. Bonus Content Pool has 45 tweets sitting isolated — schedule 50 slots across
   25 weekend days (Sat/Sun), rotating the 3 bonus pillars.

Customization per-product: update the 4 strings at the top (PRODUCT_NAME, START_DATE,
END_DATE, NORTH_STAR) and the WEEK_COUNT if timeline differs from 13 weeks.
"""
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
import sys

# =========================================================================
# CUSTOMIZE THESE FOR EACH PRODUCT
# =========================================================================
PRODUCT_NAME = "SCREENIFY STUDIO"        # All caps, used in title
START_DATE_STR = "2026-04-06 (Monday)"
END_DATE_STR = "2026-07-05 (Sunday)"
WEEK_COUNT = 13
NORTH_STAR = "First 50 paying users ($500-1500 MRR) by Day 90"
SRC = "Screenify-90-Day-Tracker.xlsx"    # Input file path
# =========================================================================

if len(sys.argv) > 1:
    SRC = sys.argv[1]

wb = load_workbook(SRC)

# =====================================================================
# FIX 1: Rewrite README sheet (full 12-sheet documentation)
# =====================================================================
rm = wb["README"]
# Clear existing
for row in rm.iter_rows(min_row=1, max_row=rm.max_row, max_col=rm.max_column):
    for cell in row:
        cell.value = None
        cell.fill = PatternFill()
        cell.font = Font()

total_days = WEEK_COUNT * 7
readme_content = [
    (f"{PRODUCT_NAME} — 90-DAY MARKETING TRACKER", "title"),
    ("", ""),
    (f"Start: {START_DATE_STR}  |  End: {END_DATE_STR}  |  {WEEK_COUNT} weeks × 7 days = {total_days} days", "meta"),
    (f"North Star: {NORTH_STAR}", "meta"),
    ("", ""),
    ("═══════════════════════════════════════════════════════════════════════", "sep"),
    ("SHEETS IN THIS WORKBOOK (12 total)", "h1"),
    ("═══════════════════════════════════════════════════════════════════════", "sep"),
    ("", ""),
    ("1. QA CHECK — Auto-validates the whole tracker. Opens first tab every time.", "body"),
    ("   42 rules across Pillar Distribution / Account Strategy / Media Requirements / Bonus Pool.", "body"),
    ("   Target: Health Score ≥ 90%. Expected warnings: P0/P1 media tasks still TODO (normal).", "body"),
    ("   ⚠️ When opening file first time: Excel may show #VALUE. Click any cell + press F9 to recalc.", "body"),
    ("", ""),
    (f"2. DAILY TRACKER — Your main scheduling sheet ({total_days} days × 3 slots).", "body"),
    ("   Weekdays (Mon-Fri): 3 tweets at 9AM / 12PM / 6PM — 180 pre-filled.", "body"),
    ("   Weekends (Sat/Sun): 2 tweets at 10AM / 3PM — filled from Bonus Content Pool.", "body"),
    ("   Status flow: Draft → Scheduled → Posted. Update impressions next day.", "body"),
    ("", ""),
    ("3. TWEET LIBRARY — 60+ reusable templates, filter by Pillar. Copy → customize → paste.", "body"),
    ("   Mark 'Used Count' +1 each time to avoid repetition.", "body"),
    ("", ""),
    ("4. CONTENT MIX RULES — Pillar ratio targets + Account Strategy rules.", "body"),
    ("   Defines the % split across 9 pillars and which pillar goes on Personal vs @Brand.", "body"),
    ("   Feeds the QA Check validation thresholds.", "body"),
    ("", ""),
    (f"5. WEEKLY CALENDAR — {WEEK_COUNT} weeks bird's-eye view. Theme + top 3 priorities per week.", "body"),
    ("", ""),
    ("6. METRICS DASHBOARD — Weekly KPIs with green/yellow/red traffic lights.", "body"),
    ("   Update every Friday. Green = on track, Yellow = at risk, Red = pivot trigger.", "body"),
    ("", ""),
    ("7. OUTREACH CRM — Everyone you DM/email. Track status + last contact + response.", "body"),
    ("", ""),
    ("8. ASSET LIBRARY — 15 reusable images/videos. Build once, reuse 10x.", "body"),
    ("", ""),
    ("9. WEEKLY REVIEW — Friday 15-min retro. Wins / learnings / next week plan.", "body"),
    ("", ""),
    ("10. MEDIA QUEUE — 30 P0/P1 video/GIF production tasks mapped to specific tweets.", "body"),
    ("    P0 = must ship before Week 1. P1 = nice-to-have, can catch up by Week 4.", "body"),
    ("    Update Status column as you produce each asset.", "body"),
    ("", ""),
    ("11. BONUS CONTENT POOL — 45 evergreen tweets (15 per bonus pillar).", "body"),
    ("    Pre-scheduled into weekend slots on Daily Tracker (rotating 3 pillars × 2 slots/day).", "body"),
    ("    Use this sheet to swap/replace individual tweets or pick extras for ad-hoc posts.", "body"),
    ("", ""),
    ("═══════════════════════════════════════════════════════════════════════", "sep"),
    ("9 CONTENT PILLARS + DISTRIBUTION", "h1"),
    ("═══════════════════════════════════════════════════════════════════════", "sep"),
    ("", ""),
    ("MAIN 6 (weekdays, 180 tweets):", "h2"),
    ("  Build-in-Public         25-30%  Yellow    Personal-primary (80%)", "body"),
    ("  Feature Showcase        15-20%  Blue      @Brand-primary — requires Video/GIF", "body"),
    ("  Tutorial                10-15%  Green     @Brand-primary — requires Video/GIF", "body"),
    ("  Behind-the-Scenes       ~10%    Orange    Personal-primary", "body"),
    ("  Customer Stories        ~10%    Gray      @Brand-primary — never fabricate quotes", "body"),
    ("  Competitor Comparison   ~5%     Red       Personal ONLY (brand comparing = desperate)", "body"),
    ("", ""),
    ("BONUS 3 (weekends, 45 tweets):", "h2"),
    ("  Community Question      15 tweets   Teal      Personal ONLY — ask + reply to every response", "body"),
    ("  Tips & Craft            15 tweets   Purple    Either account — adjacent to product domain", "body"),
    ("  Indirect Insight        15 tweets   Pink      Personal ONLY — strong opinion, no product-push", "body"),
    ("", ""),
    ("═══════════════════════════════════════════════════════════════════════", "sep"),
    ("ACCOUNT STRATEGY (Personal vs @Brand)", "h1"),
    ("═══════════════════════════════════════════════════════════════════════", "sep"),
    ("", ""),
    ("Personal ONLY (never @Brand):  Competitor Comparison, Community Question, Indirect Insight", "body"),
    ("@Brand-primary:                Feature Showcase, Tutorial, Customer Stories", "body"),
    ("Personal-primary (can cross):  Build-in-Public, Behind-the-Scenes", "body"),
    ("Either:                        Tips & Craft", "body"),
    ("", ""),
    ("Why: competitor/opinion content from brand account reads as desperate/defensive.", "body"),
    ("Keep brand positive + product-focused. Use personal for edge, vulnerability, opinions.", "body"),
    ("", ""),
    ("═══════════════════════════════════════════════════════════════════════", "sep"),
    ("DAILY ROUTINE (~2.5h weekdays, ~1h weekends)", "h1"),
    ("═══════════════════════════════════════════════════════════════════════", "sep"),
    ("", ""),
    ("WEEKDAYS (Mon-Fri):", "h2"),
    ("  08:00-08:30  Draft 3 tweets (pull from Library, customize)", "body"),
    ("  08:30-09:00  Engage communities (reply to 10-15 tweets in your niche)", "body"),
    ("  09:00        Post Tweet #1 (Build-in-Public / hook)", "body"),
    ("  12:00        Post Tweet #2 (Feature Showcase / Tutorial)  + 30 min outreach DMs", "body"),
    ("  18:00        Post Tweet #3 (BTS / Customer / Competitor)  + respond to replies", "body"),
    ("  19:00-20:00  Long-form content (blog draft / YouTube edit / Thread)", "body"),
    ("", ""),
    ("WEEKENDS (Sat-Sun):", "h2"),
    ("  10:00        Post Tweet #1 (Community Question / Tips)  + engage heavily in replies", "body"),
    ("  15:00        Post Tweet #2 (Indirect Insight / Tips)  + weekly metrics review", "body"),
    ("  Reduced cadence + higher engagement focus. Weekend = peak scroll time for indie audience.", "body"),
    ("", ""),
    ("═══════════════════════════════════════════════════════════════════════", "sep"),
    ("RED FLAGS — When to pivot", "h1"),
    ("═══════════════════════════════════════════════════════════════════════", "sep"),
    ("", ""),
    ("• Week 4:  <100 followers, <10 waitlist    → rewrite hero copy, double down on 1 channel", "body"),
    ("• Week 8:  <300 followers, <50 waitlist    → skip PH launch, keep building audience", "body"),
    ("• Week 12: <5 paying users                 → pricing/ICP problem, not marketing", "body"),
    ("", ""),
    ("═══════════════════════════════════════════════════════════════════════", "sep"),
    ("TROUBLESHOOTING", "h1"),
    ("═══════════════════════════════════════════════════════════════════════", "sep"),
    ("", ""),
    ("Q: QA Check shows #VALUE or 0% health score.", "body"),
    ("A: Formulas haven't recalculated. Press F9 (Mac: Cmd+=) or click any cell and re-save.", "body"),
    ("", ""),
    ("Q: 2 WARN in QA Check — is that a problem?", "body"),
    ("A: No. 'P0/P1 media tasks TODO' is expected on Day 1. Produces go to DONE as you ship them.", "body"),
    ("", ""),
    ("Q: Want to swap a bonus tweet on weekend with something else?", "body"),
    ("A: Go to Bonus Content Pool sheet, copy a different tweet, paste over the weekend slot.", "body"),
]

for idx, (text, style) in enumerate(readme_content, start=1):
    cell = rm.cell(idx, 1)
    cell.value = text
    if style == "title":
        cell.font = Font(size=16, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F2937")
        cell.alignment = Alignment(vertical="center")
    elif style == "h1":
        cell.font = Font(size=12, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="3B82F6")
    elif style == "h2":
        cell.font = Font(size=11, bold=True, color="1F2937")
    elif style == "meta":
        cell.font = Font(size=10, italic=True, color="6B7280")
    elif style == "sep":
        cell.font = Font(size=9, color="9CA3AF")
    else:
        cell.font = Font(size=10, color="374151")

rm.column_dimensions["A"].width = 110
print(f"✓ README rewritten: {len(readme_content)} rows")

# =====================================================================
# FIX 2: Fill weekends with bonus content (rotate 3 pillars × 2 slots/day)
# =====================================================================
bp = wb["Bonus Content Pool"]
dt = wb["Daily Tracker"]

bonus_by_pillar = {"Community Question": [], "Tips & Craft": [], "Indirect Insight": []}
for r in range(2, bp.max_row+1):
    pillar = bp.cell(r, 2).value
    text = bp.cell(r, 4).value
    media = bp.cell(r, 5).value or "None"
    if pillar in bonus_by_pillar and text:
        bonus_by_pillar[pillar].append({"row": r, "text": text, "media": media})
print(f"Bonus pool: {', '.join(f'{k}={len(v)}' for k,v in bonus_by_pillar.items())}")

# Find weekend rows
weekend_rows = []
for r in range(2, dt.max_row+1):
    wd = dt.cell(r, 3).value
    if wd in ("Saturday", "Sunday"):
        weekend_rows.append((r, wd, dt.cell(r, 2).value))
print(f"Weekend rows: {len(weekend_rows)}")

# 3-pillar rotation across 2 slots/day
rotation = [
    ("Community Question", "Tips & Craft"),
    ("Indirect Insight", "Community Question"),
    ("Tips & Craft", "Indirect Insight"),
]

pillar_idx = {"Community Question": 0, "Tips & Craft": 0, "Indirect Insight": 0}
pillar_colors = {
    "Community Question": "0D9488",
    "Tips & Craft": "7C3AED",
    "Indirect Insight": "DB2777",
}
account_map = {
    "Community Question": "Personal",
    "Tips & Craft": "Both",
    "Indirect Insight": "Personal",
}

used = []
filled = 0
for idx, (dt_row, wd, date_val) in enumerate(weekend_rows):
    p1, p2 = rotation[idx % 3]
    for slot, pillar in enumerate([p1, p2], start=1):
        tweets = bonus_by_pillar[pillar]
        if not tweets: continue
        t = tweets[pillar_idx[pillar] % len(tweets)]
        pillar_idx[pillar] += 1

        if slot == 1:
            cols = dict(text=6, pillar=7, channel=8, status=9, posted=11, media=12)
        else:
            cols = dict(text=14, pillar=15, channel=16, status=17, posted=19, media=20)

        dt.cell(dt_row, cols["text"]).value = t["text"]
        dt.cell(dt_row, cols["pillar"]).value = pillar
        dt.cell(dt_row, cols["channel"]).value = "Twitter"
        dt.cell(dt_row, cols["status"]).value = "Draft"
        dt.cell(dt_row, cols["posted"]).value = account_map[pillar]
        dt.cell(dt_row, cols["media"]).value = t["media"]

        color = pillar_colors[pillar]
        dt.cell(dt_row, cols["pillar"]).fill = PatternFill("solid", fgColor=color)
        dt.cell(dt_row, cols["pillar"]).font = Font(color="FFFFFF", bold=True, size=9)

        used.append((t["row"], dt_row, pillar))
        filled += 1

print(f"✓ Filled {filled} weekend slots across {len(weekend_rows)} weekend days")

# Mark used bonus tweets
for pool_row, dt_row, pillar in used:
    bp.cell(pool_row, 8).value = "Scheduled"
    bp.cell(pool_row, 10).value = f"Daily Tracker row {dt_row}"

wb.save(SRC)
print(f"\n✓ Saved to {SRC}")
print("  Next: run xlsx/scripts/recalc.py to update formulas (QA Check Health Score)")
