# Excel Structure Reference

Workbook layout, sheet-by-sheet. Built by the 6 scripts in `scripts/`.

## Sheets (10 total, in tab order)

| # | Sheet | Rows | Purpose |
|---|-------|------|---------|
| 1 | QA Check | ~65 | Automated validation + health score (first tab) |
| 2 | Daily Tracker | 94 | 180 main tweets, 12 weeks × 5 days × 3 slots |
| 3 | Metrics Dashboard | ~30 | Aggregate KPIs, pillar performance |
| 4 | Tweet Templates | ~20 | Reusable templates by pillar |
| 5 | Outreach CRM | ~40 | Influencer / press outreach tracking |
| 6 | Asset Library | ~30 | Screenshots, GIFs, videos, links |
| 7 | Weekly Review | ~40 | Week-by-week retrospective prompts |
| 8 | Content Mix Rules | ~25 | Pillar ratios, account strategy reference |
| 9 | Media Queue | ~35 | 30 P0/P1 media tasks tied to specific tweets |
| 10 | Bonus Content Pool | ~50 | 45 evergreen tweets across 3 bonus pillars |

## Daily Tracker (the main sheet)

**Row structure** (94 rows total):
- Row 1: Headers (Week, Day, Date, Slot, Pillar, Tweet Text, Account, Media Type, Media Link, Status, Posted At, Impressions, Likes, Replies, Retweets)
- Rows 2-94: 93 tweet slots = 12 weeks × 5 days × ~1.55 slots/day average. Actually: 12 weeks × 5 days × 3 = 180 tweets, distributed with some days having 3 slots and some merged week-header rows. The skill script handles row allocation.

**Columns (15 total):**
| Col | Name | Type | Notes |
|-----|------|------|-------|
| A | Week | Int | 1-12 |
| B | Day | Text | Mon/Tue/Wed/Thu/Fri |
| C | Date | Date | Auto-filled |
| D | Slot | Int | 1/2/3 |
| E | Pillar | Dropdown | 9 pillars, data validation |
| F | Tweet Text | Text | Pre-filled by scripts |
| G | Account | Dropdown | Personal / @Brand / Both |
| H | Media Type | Dropdown | None / Image / GIF / Video / Thread |
| I | Media Link | URL | Reference to Asset Library |
| J | Status | Dropdown | Draft / Scheduled / Posted / Skipped |
| K | Posted At | DateTime | User fills after posting |
| L-O | Metrics | Int | Impressions, Likes, Replies, Retweets |

**Conditional formatting:**
- Pillar column: color-coded by pillar (9 distinct colors)
- Status column: green=Posted, yellow=Scheduled, gray=Draft, red=Skipped
- Metrics columns: data bars for visual scanning

## QA Check (first tab, validation engine)

**Structure:**
- Rows 1-3: Header + Health Score (big cell with formula)
- Rows 4-8: Summary formulas (total checks, pass count, fail count, warn count)
- Rows 10+: Individual checks organized in sections (A/B/C/D/E)

**42 checks across sections:**
- **Section A** (Pillar Distribution): Counts per pillar vs. target ranges
- **Section B** (Account Strategy): Competitor Comparison never from Brand, etc.
- **Section C** (Media Requirements): Feature Showcase must have Video/GIF, Tutorial same
- **Section D** (Bonus Pool): 45 tweets exist, 15 per bonus pillar
- **Section E** (Summary totals)

**Health Score formula:** `=(PASS_count / (PASS_count + FAIL_count)) * 100`
- Target: ≥90%
- Expected warnings (not failures): "P0 media tasks still TODO", "P1 media tasks still TODO"

## Media Queue

**30 rows, P0 + P1 priority media tasks.**

Each row:
- Task ID (P0-01, P0-02, ..., P1-15)
- Priority (P0 = must-have before Week 1, P1 = nice-to-have)
- Description (what to record/design)
- Linked Tweet (Week X, Day Y, Slot Z reference)
- Status (TODO / In Progress / Done)
- Owner
- Due Date

**⚠️ Rows 10 and 13 of Media Queue reference specific tweets by week/day.** If you change which tweets need video media, update these rows or QA Check fails.

## Bonus Content Pool

**45 rows, 15 per bonus pillar** (Community Question, Tips & Craft, Indirect Insight).

Columns:
- Pillar (dropdown)
- Tweet Text (pre-filled)
- Account (Personal/Brand)
- Used (checkbox — mark when posted)
- Used Date

## Formula Architecture

**~211 formulas total across workbook.**

**Key patterns:**
- **COUNTIFS** for pillar counts: `=COUNTIFS('Daily Tracker'!E:E, "Build-in-Public")`
- **SUMPRODUCT** for conditional matching: validating pillar + account combinations
- **Cross-sheet refs:** QA Check reads Daily Tracker + Bonus Content Pool
- **Self-referential IFs in QA Check:** `=IF(D{row}=0, "PASS", "FAIL")` — these break if rows get shifted by `insert_rows()`

**Common bug:** After `sheet.insert_rows(N)` in openpyxl, formulas referencing rows ≥N do NOT update automatically. Any formula pointing to a shifted row must be manually rewritten.

## Data Validation Dropdowns

Applied to these columns:
- Daily Tracker E (Pillar): 9 pillars list
- Daily Tracker G (Account): Personal / @Brand / Both
- Daily Tracker H (Media Type): None / Image / GIF / Video / Thread
- Daily Tracker J (Status): Draft / Scheduled / Posted / Skipped
- Bonus Content Pool A (Pillar): 3 bonus pillars
- Media Queue Priority: P0 / P1
- Media Queue Status: TODO / In Progress / Done

## Conditional Formatting

- Pillar cells: background color per pillar (9 colors)
- Status cells: red/yellow/green scheme
- Health Score: green ≥90%, yellow 70-89%, red <70%
- Metrics columns: gradient data bars

## Script Execution Order

Each script modifies the file from the previous step:

```
01_scaffold.py        → creates workbook, 6 base sheets, Week 1 tweets
02_fill_weeks.py      → fills Weeks 2-12 tweets into Daily Tracker
03_accounts_narrative.py → adds Account column + opening narrative tweets
04_media.py           → adds Media Queue sheet + cross-refs
05_qa_check.py        → adds QA Check sheet (42 formulas)
06_bonus_pool.py      → adds 3 bonus pillars to dropdown, Bonus Content Pool sheet
```

## Verification Commands

```bash
# Formula recalc (openpyxl doesn't recalc on save)
python3 /sessions/<session>/mnt/.claude/skills/xlsx/scripts/recalc.py <output.xlsx>
# Expected: "total_errors": 0, ~211 formulas

# Quick structure check
python3 -c "
from openpyxl import load_workbook
wb = load_workbook('<output.xlsx>')
print('Sheets:', wb.sheetnames)
dt = wb['Daily Tracker']
print('Daily Tracker rows:', dt.max_row)
"
```

## Common Structure Gotchas

1. **Merged cells block `insert_cols`/`insert_rows`.** Unmerge first, insert, re-merge. See pattern in `03_accounts_narrative.py`.
2. **StyleProxy errors** on conditional font assignment: use if/else block, not ternary in assignment.
3. **Off-by-N after insert_rows:** Manually update every formula that references a shifted row.
4. **Data validation doesn't follow inserted rows** — may need to re-apply after structural changes.
