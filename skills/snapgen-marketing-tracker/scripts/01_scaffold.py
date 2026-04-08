"""Build Screenify 90-Day Marketing Tracker Excel file."""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.worksheet.table import Table, TableStyleInfo
from datetime import datetime, timedelta

wb = Workbook()

# Styles
HEADER_FONT = Font(name='Arial', bold=True, color='FFFFFF', size=11)
HEADER_FILL = PatternFill('solid', start_color='1F4E78')
SUBHEADER_FONT = Font(name='Arial', bold=True, size=10)
SUBHEADER_FILL = PatternFill('solid', start_color='D9E1F2')
BODY_FONT = Font(name='Arial', size=10)
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
LEFT = Alignment(horizontal='left', vertical='center', wrap_text=True)
LEFT_TOP = Alignment(horizontal='left', vertical='top', wrap_text=True)
THIN = Side(border_style='thin', color='BFBFBF')
BORDER = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)

PILLAR_COLORS = {
    'Build-in-Public': 'FFF2CC',
    'Feature Showcase': 'DEEBF7',
    'Tutorial': 'E2EFDA',
    'Behind-the-Scenes': 'FCE4D6',
    'Customer Stories': 'EDEDED',
    'Competitor Comparison': 'F4CCCC',
}

def apply_header(ws, row, headers, widths=None):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = CENTER
        c.border = BORDER
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[row].height = 28

# ============================================================
# Sheet 1: README
# ============================================================
ws = wb.active
ws.title = 'README'
ws.column_dimensions['A'].width = 100

readme = [
    ('SCREENIFY STUDIO — 90-DAY MARKETING TRACKER', 'title'),
    ('', ''),
    ('Start date: 2026-04-06 (Monday)  |  End date: 2026-07-04', 'info'),
    ('North Star: First 50 paying users ($500-1500 MRR) by Day 90', 'info'),
    ('', ''),
    ('HOW TO USE THIS TRACKER', 'h1'),
    ('', ''),
    ('1. DAILY TRACKER — Your main sheet. Every day has 3 tweet slots + tasks + quick metrics.', 'body'),
    ('   Fill in tweet content, mark Status (Draft/Scheduled/Posted), update impressions next day.', 'body'),
    ('', ''),
    ('2. TWEET LIBRARY — 60+ templates. Filter by Pillar. Copy template → paste into Daily Tracker.', 'body'),
    ('   When you use a template, mark "Used Count" +1 so you don\'t repeat too often.', 'body'),
    ('', ''),
    ('3. WEEKLY CALENDAR — Birds-eye view of 12 weeks. Theme per week + top 3 priorities.', 'body'),
    ('', ''),
    ('4. METRICS DASHBOARD — Weekly KPIs with traffic light colors. Update every Friday.', 'body'),
    ('   Green = on track, Yellow = at risk, Red = pivot trigger.', 'body'),
    ('', ''),
    ('5. OUTREACH CRM — Every person you DM/email. Track status, last contact, response.', 'body'),
    ('', ''),
    ('6. ASSET LIBRARY — 15 reusable images/videos. Build once, reuse 10x.', 'body'),
    ('', ''),
    ('7. WEEKLY REVIEW — Fill in every Friday. 15 min reflection → compound learning.', 'body'),
    ('', ''),
    ('DAILY ROUTINE (~2.5h)', 'h1'),
    ('', ''),
    ('08:00-08:30  Draft 3 tweets (pull from Library, customize)', 'body'),
    ('08:30-09:00  Engage communities (reply to 10-15 tweets in your niche)', 'body'),
    ('09:00        Post Tweet #1 (hook/build-in-public)', 'body'),
    ('12:00        Post Tweet #2 (feature/demo)  +  30 min outreach DMs', 'body'),
    ('18:00        Post Tweet #3 (engagement/story)  +  respond to replies', 'body'),
    ('19:00-20:00  Long-form content (blog draft / YouTube edit / Thread)', 'body'),
    ('', ''),
    ('COLOR CODE', 'h1'),
    ('', ''),
    ('  Yellow = Build-in-Public (20%)       Blue = Feature Showcase (30%)', 'body'),
    ('  Green = Tutorial (25%)                Orange = Behind-the-Scenes (15%)', 'body'),
    ('  Gray = Customer Stories (10%)         Red = Competitor Comparison (10%)', 'body'),
    ('', ''),
    ('RED FLAGS — When to pivot', 'h1'),
    ('', ''),
    ('• Week 4: <100 followers, <10 waitlist → rewrite hero copy, double down on 1 channel', 'body'),
    ('• Week 8: <300 followers, <50 waitlist → skip PH launch, keep building audience', 'body'),
    ('• Week 12: <5 paying users → pricing/ICP problem, not marketing', 'body'),
]

row = 1
for text, style in readme:
    c = ws.cell(row=row, column=1, value=text)
    if style == 'title':
        c.font = Font(name='Arial', bold=True, size=18, color='1F4E78')
        ws.row_dimensions[row].height = 30
    elif style == 'h1':
        c.font = Font(name='Arial', bold=True, size=13, color='1F4E78')
        c.fill = PatternFill('solid', start_color='D9E1F2')
        ws.row_dimensions[row].height = 22
    elif style == 'info':
        c.font = Font(name='Arial', bold=True, size=11, color='C00000')
    else:
        c.font = BODY_FONT
    c.alignment = LEFT
    row += 1

# ============================================================
# Sheet 2: Daily Tracker (90 days)
# ============================================================
ws = wb.create_sheet('Daily Tracker')
headers = ['Day', 'Date', 'Weekday', 'Week', 'Theme',
           'Tweet 1 (9AM)', 'T1 Pillar', 'T1 Status', 'T1 Impressions',
           'Tweet 2 (12PM)', 'T2 Pillar', 'T2 Status', 'T2 Impressions',
           'Tweet 3 (6PM)', 'T3 Pillar', 'T3 Status', 'T3 Impressions',
           'Long-form Task', 'Outreach DMs Sent', 'Followers EOD', 'Waitlist EOD',
           'Notes / Wins / Blockers']
widths = [5, 11, 10, 6, 24, 32, 14, 11, 11, 32, 14, 11, 11, 32, 14, 11, 11, 28, 11, 11, 11, 40]
apply_header(ws, 1, headers, widths)
ws.freeze_panes = 'F2'

# Week themes
week_themes = {
    1: 'Beta Foundation — Recruit',
    2: 'Beta Foundation — Feedback',
    3: 'Landing Surgery + SEO Seeds',
    4: 'Content Engine Ramp',
    5: 'Product Hunt Prep',
    6: 'Audience Expansion',
    7: 'Launch Countdown (2 weeks)',
    8: 'Launch Week Prep',
    9: 'PRODUCT HUNT LAUNCH',
    10: 'Post-Launch Momentum',
    11: 'Conversion Optimization',
    12: 'Scale What Works',
}

# Long-form tasks by day of week
lf_tasks = {
    0: 'Blog draft (2h) — SEO post',
    1: 'YouTube edit — demo video',
    2: 'IH/Reddit long post',
    3: 'Thread writing (viral)',
    4: 'Weekly review + planning',
    5: 'REST — optional batch content',
    6: 'REST — optional batch content',
}

start_date = datetime(2026, 4, 6)
for d in range(90):
    date = start_date + timedelta(days=d)
    row = d + 2
    week = (d // 7) + 1
    weekday = date.strftime('%A')
    is_weekend = date.weekday() >= 5

    ws.cell(row=row, column=1, value=d + 1).alignment = CENTER
    ws.cell(row=row, column=2, value=date.strftime('%Y-%m-%d')).alignment = CENTER
    ws.cell(row=row, column=3, value=weekday).alignment = CENTER
    ws.cell(row=row, column=4, value=week).alignment = CENTER
    ws.cell(row=row, column=5, value=week_themes.get(week, '')).alignment = LEFT
    ws.cell(row=row, column=18, value=lf_tasks.get(date.weekday(), '')).alignment = LEFT

    # Default statuses to dropdown-friendly blank
    for col in [8, 12, 16]:
        ws.cell(row=row, column=col, value='Draft').alignment = CENTER

    # Default impressions to 0
    for col in [9, 13, 17, 19, 20, 21]:
        ws.cell(row=row, column=col, value=0).alignment = CENTER

    # Apply borders and wrap
    for col in range(1, 23):
        c = ws.cell(row=row, column=col)
        c.font = BODY_FONT
        c.border = BORDER
        if col in [6, 10, 14, 18, 22]:
            c.alignment = LEFT_TOP

    # Weekend row highlight
    if is_weekend:
        for col in range(1, 23):
            ws.cell(row=row, column=col).fill = PatternFill('solid', start_color='F2F2F2')

    # Week separator row color
    if d % 7 == 0 and d > 0:
        for col in range(1, 23):
            ws.cell(row=row, column=col).border = Border(top=Side(border_style='medium', color='1F4E78'), bottom=THIN, left=THIN, right=THIN)

    ws.row_dimensions[row].height = 55

# Add data validation for Status columns
from openpyxl.worksheet.datavalidation import DataValidation
dv_status = DataValidation(type='list', formula1='"Draft,Scheduled,Posted,Skipped"', allow_blank=True)
dv_status.add(f'H2:H91')
dv_status.add(f'L2:L91')
dv_status.add(f'P2:P91')
ws.add_data_validation(dv_status)

dv_pillar = DataValidation(type='list', formula1='"Build-in-Public,Feature Showcase,Tutorial,Behind-the-Scenes,Customer Stories,Competitor Comparison"', allow_blank=True)
dv_pillar.add(f'G2:G91')
dv_pillar.add(f'K2:K91')
dv_pillar.add(f'O2:O91')
ws.add_data_validation(dv_pillar)

# ============================================================
# Sheet 3: Tweet Library
# ============================================================
ws = wb.create_sheet('Tweet Library')
headers = ['ID', 'Pillar', 'Hook Type', 'Template', 'Pair With (Asset)', 'Used Count', 'Best Performer?', 'Notes']
widths = [6, 20, 18, 70, 28, 11, 14, 28]
apply_header(ws, 1, headers, widths)
ws.freeze_panes = 'A2'

templates = [
    # Build-in-Public (12)
    ('BIP', 'Build-in-Public', 'Milestone', 'Day {N}/90 building Screenify.\n\nToday: [what you shipped]\nMRR: $[X]\nUsers: [N]\n\nNext: [what\'s next]', 'Screenshot of Stripe/LS dashboard', 'Proven viral format'),
    ('BIP', 'Build-in-Public', 'Fail + Learn', 'I thought [assumption].\n\nI was wrong.\n\nHere\'s what actually happened: [story in 3 lines]', 'Screenshot of failed metric/bug', 'Vulnerability = engagement'),
    ('BIP', 'Build-in-Public', 'Stat drop', '1 month of building in public:\n\n→ [N] followers\n→ [N] waitlist signups\n→ $[X] MRR\n→ [N] beta users\n\nLearnings in 🧵', 'Analytics screenshot', 'Good for week/month recap'),
    ('BIP', 'Build-in-Public', 'Decision', 'I just killed [feature].\n\nIt took 3 weeks to build.\n\nHere\'s why: [1-line reason]\n\nBetter decisions > sunk cost.', 'Photo of whiteboard/deletion', 'Shows judgment'),
    ('BIP', 'Build-in-Public', 'Money', 'First paying customer 🎉\n\n$[X] — not much, but it\'s real.\n\n[1-line about who they are]\n\nBack to building.', 'Stripe/LS notification screenshot', 'High engagement'),
    ('BIP', 'Build-in-Public', 'Open question', 'Pricing dilemma:\n\nOption A: $9/mo Pro, $19/mo Pro+\nOption B: $89 lifetime, $149 lifetime+\n\nWhich converts better for a creator tool?\n\nRoast me.', 'Pricing table mockup', 'Get feedback + engagement'),
    ('BIP', 'Build-in-Public', 'Time-lapse', '4 months ago: empty Figma\nToday: [current product state]\n\nShipping fast only matters if you ship right.', 'Before/after screenshots', 'Visual progress'),
    ('BIP', 'Build-in-Public', 'Grind', 'Shipped 3 features today.\nSlept 5 hours.\nDrank 4 coffees.\n\nThis is the part nobody posts about.', 'Messy desk photo', 'Relatable hustle'),
    ('BIP', 'Build-in-Public', 'Metrics', 'Week {N} numbers:\n\nRevenue: $[X] (+[Y]%)\nUsers: [N] (+[M])\nChurn: [Z]%\nTop feature used: [feature]\n\nWhat\'s working: [1 thing]\nWhat\'s not: [1 thing]', 'Dashboard screenshot', 'Weekly cadence'),
    ('BIP', 'Build-in-Public', 'Lesson', 'Biggest lesson from month 1:\n\n[1 specific lesson, not generic]\n\nIf I could restart, I\'d [action].', 'Simple quote card', 'End-of-period reflection'),
    ('BIP', 'Build-in-Public', 'Competitor', 'Loom raised $130M.\nI have $0 and a laptop.\n\nHere\'s my unfair advantage: [1 thing]', 'David vs Goliath meme', 'Positioning piece'),
    ('BIP', 'Build-in-Public', 'Reverse', '3 things I\'m NOT doing:\n\n→ Not hiring\n→ Not raising\n→ Not doing paid ads\n\n3 things I AM doing:\n\n→ [action]\n→ [action]\n→ [action]', 'Minimalist text card', 'Contrarian takes'),

    # Feature Showcase (15)
    ('FS', 'Feature Showcase', 'Problem/Solution', 'Recording a demo shouldn\'t take 3 takes.\n\nScreenify\'s [feature] does [benefit] in 1 click.\n\n[Watch demo ↓]', '15-sec demo video', 'Core product messaging'),
    ('FS', 'Feature Showcase', 'Before/After', 'Before Screenify: [pain point]\nAfter Screenify: [outcome]\n\n[video showing transformation]', 'Before/after split video', 'Instant value demo'),
    ('FS', 'Feature Showcase', 'Speed', '3D camera movements used to require After Effects.\n\nNow: 1 click in Screenify.\n\n[demo video]', 'Template apply demo', 'Hero feature'),
    ('FS', 'Feature Showcase', 'Surprise reveal', 'What if your screen recording could do THIS?\n\n[video of zoom/callout/3D effect]\n\nBuilt into Screenify. No plugin needed.', 'Wow-factor demo', 'Curiosity hook'),
    ('FS', 'Feature Showcase', 'Tutorial tease', 'How I make my demos look like movie trailers:\n\n1. Record screen\n2. Apply [template]\n3. Export\n\nThat\'s it. Demo ↓', '30-sec tutorial', 'Actionable value'),
    ('FS', 'Feature Showcase', 'Numbers', '30+ cinematic camera templates.\n8 callout styles.\n6 reveal presets.\n\nAll in Screenify. No After Effects.\n\n[demo video]', 'Template grid overview', 'Feature density'),
    ('FS', 'Feature Showcase', 'AI angle', 'Whisper running on-device = your voice never leaves your Mac.\n\nScreenify\'s captions:\n→ 99% accurate\n→ 50+ languages\n→ 100% local\n\n[demo]', 'Caption demo video', 'Privacy + AI combo'),
    ('FS', 'Feature Showcase', 'Export speed', 'Exported a 5-min 4K video in 90 seconds.\n\nScreenify uses Metal GPU — 2x faster than Standard export.\n\n[speed comparison video]', 'Export timer comparison', 'Performance flex'),
    ('FS', 'Feature Showcase', 'Smart feature', 'Smart Auto-Zoom automatically zooms on your clicks.\n\nNo more manual keyframing.\n\n[demo]', 'Auto-zoom demo', 'AI magic moment'),
    ('FS', 'Feature Showcase', 'Callout', '8 highlight styles.\n1 click to apply.\n\nYour viewers will never miss what you point at again.\n\n[callout demo]', 'Callout styles showcase', 'Sprint 86 feature'),
    ('FS', 'Feature Showcase', 'Template picker', 'Picked the wrong camera angle? Try all 30+ in 5 seconds.\n\nScreenify\'s template preview.\n\n[demo]', 'Template modal demo', 'UX detail'),
    ('FS', 'Feature Showcase', 'Comparison', 'Same recording.\n\n→ Raw: boring\n→ Screen.Studio: polished\n→ Screenify: cinematic\n\n[3-way comparison]', '3-column video', 'Competitive positioning'),
    ('FS', 'Feature Showcase', 'Hidden gem', 'Hidden Screenify feature nobody talks about:\n\n[feature name] — it [benefit].\n\n[demo]', 'Unknown feature demo', 'Discovery hook'),
    ('FS', 'Feature Showcase', 'Library', '150+ wallpapers bundled.\n30+ music tracks.\n20+ cursor styles.\n\nAll offline, all included.\n\n[library tour]', 'Library grid tour', 'Value density'),
    ('FS', 'Feature Showcase', 'Pro tip', 'Pro tip: combine [Feature A] + [Feature B] for [outcome].\n\n[demo]', 'Combo technique demo', 'Power user angle'),

    # Tutorial (12)
    ('TUT', 'Tutorial', 'How-to', 'How to record a demo that sells (in 60 seconds):\n\n1. [Step]\n2. [Step]\n3. [Step]\n\n[video walkthrough]', '60-sec tutorial video', 'Educational hook'),
    ('TUT', 'Tutorial', 'Thread', '5 screen recording mistakes killing your demos:\n\n1/ [mistake]\n2/ [mistake]\n3/ [mistake]\n4/ [mistake]\n5/ [mistake]\n\nFix 1: [solution]\n🧵', 'Carousel or thread', 'Listicle viral format'),
    ('TUT', 'Tutorial', 'Before you record', 'Checklist before you hit record:\n\n☐ Close notifications\n☐ Set resolution to 1920x1080\n☐ Plan your clicks\n☐ Script your voiceover\n☐ [etc]\n\nSave this.', 'Checklist graphic', 'Shareable reference'),
    ('TUT', 'Tutorial', 'Editing', 'How I edit a 5-min tutorial in 10 minutes:\n\n[video showing workflow]', 'Speed-edit video', 'Efficiency angle'),
    ('TUT', 'Tutorial', 'Voice', 'Better voiceovers in 3 settings:\n\n1. [setting]\n2. [setting]\n3. [setting]\n\n[demo]', 'Voice comparison A/B', 'Audio quality'),
    ('TUT', 'Tutorial', 'Demo structure', 'Anatomy of a demo video that converts:\n\nHook (3s) → Problem (10s) → Solution (30s) → CTA (5s)\n\n[annotated example]', 'Annotated demo video', 'Marketing framework'),
    ('TUT', 'Tutorial', 'Use case', 'Recording a tutorial for YouTube?\n\nHere\'s my exact Screenify setup:\n\n[settings screenshot + explanation]', 'Settings screenshot', 'Creator-specific'),
    ('TUT', 'Tutorial', 'Use case', 'Recording a Loom replacement for your team?\n\nHere\'s the Screenify preset:\n\n[settings]', 'Settings screenshot', 'Biz user-specific'),
    ('TUT', 'Tutorial', 'Workflow', 'My 30-second product demo workflow:\n\nRecord → Auto-zoom → Template → Export\n\nTotal time: [X]s\n\n[time-lapse]', 'Time-lapse workflow', 'Show, don\'t tell'),
    ('TUT', 'Tutorial', 'Advanced', 'Advanced: Using keyframes for custom 3D movements.\n\n[tutorial video]', 'Keyframe tutorial', 'Power user audience'),
    ('TUT', 'Tutorial', 'Troubleshoot', 'If your exported video is choppy, check these 3 things:\n\n1. [thing]\n2. [thing]\n3. [thing]', 'Diagnostic flowchart', 'Support content'),
    ('TUT', 'Tutorial', 'Shortcut', 'Keyboard shortcuts I use daily in Screenify:\n\n⌘R — Record\n⌘E — Export\n[etc]\n\nSave this.', 'Shortcut cheat sheet', 'Shareable reference'),

    # Behind-the-Scenes (9)
    ('BTS', 'Behind-the-Scenes', 'Build log', 'Today I implemented [feature].\n\nHardest part: [technical challenge]\n\n[screenshot of code/design]', 'Code or Figma screenshot', 'Dev audience'),
    ('BTS', 'Behind-the-Scenes', 'Design', 'Redesigned the [UI component] for the 4th time.\n\nBefore/After:\n\n[images]\n\nLesson: [insight]', 'Before/after design', 'Design iteration'),
    ('BTS', 'Behind-the-Scenes', 'Bug hunt', 'Spent 3 hours debugging this:\n\n[screenshot]\n\nTurns out: [1-line cause]\n\nProgramming.', 'Bug screenshot', 'Dev solidarity'),
    ('BTS', 'Behind-the-Scenes', 'Tool stack', 'My solo founder stack in 2026:\n\nCode: Tauri + React\nDesign: Figma\nAnalytics: PostHog\nPayments: Lemon Squeezy\n\nTotal: $[X]/mo', 'Stack diagram', 'Tool recommendations'),
    ('BTS', 'Behind-the-Scenes', 'Inspiration', 'This [product/tool] inspired Screenify\'s [feature].\n\n[comparison image]\n\nGood artists borrow...', 'Inspiration collage', 'Creative process'),
    ('BTS', 'Behind-the-Scenes', 'Routine', 'Solo founder daily routine:\n\n6am: Wake\n7am: Code\n11am: DMs\n1pm: Lunch\n2pm: Design\n6pm: Family\n9pm: Ship\n\nRepeat.', 'Schedule graphic', 'Lifestyle angle'),
    ('BTS', 'Behind-the-Scenes', 'Workspace', '[Photo of desk/setup]\n\nWhere the magic happens.', 'Desk photo', 'Personal connection'),
    ('BTS', 'Behind-the-Scenes', 'Throwback', '4 months ago, Screenify was just a Figma file.\n\nToday: [current state]\n\nMoral: just start.', 'Figma → product', 'Inspiration'),
    ('BTS', 'Behind-the-Scenes', 'Tech choice', 'Why I chose Tauri over Electron:\n\n→ [reason 1]\n→ [reason 2]\n→ [reason 3]\n\nTradeoffs: [tradeoff]', 'Size comparison', 'Dev thought leadership'),

    # Customer Stories (6)
    ('CS', 'Customer Stories', 'Testimonial', '"[quote from user]"\n\n— [name], [role]\n\nThat\'s why I build.', 'Quote card with avatar', 'Social proof'),
    ('CS', 'Customer Stories', 'Use case', '[Name] uses Screenify to [use case].\n\nHer workflow: [workflow]\n\nResult: [metric improvement]', 'User workflow video', 'Specific use case'),
    ('CS', 'Customer Stories', 'Onboarding', 'First user today: [name].\n\nShe said: "[specific feedback]"\n\nShipped the fix in 2 hours.', 'User chat screenshot', 'Responsive dev'),
    ('CS', 'Customer Stories', 'Feature req', 'User requested [feature].\n\nBuilt it this weekend.\n\nHere it is: [demo]', 'Request → ship video', 'Customer-driven'),
    ('CS', 'Customer Stories', 'Surprise', 'User shared this [video/use case] made with Screenify.\n\n[embed/link]\n\nDidn\'t expect this use case.', 'User-generated content', 'UGC amplification'),
    ('CS', 'Customer Stories', 'Thank you', 'Thank you to the [N] early users who [action].\n\nYour feedback shaped Screenify.\n\nSpecial thanks: @[users]', 'Thank you card', 'Community building'),

    # Competitor Comparison (6)
    ('COMP', 'Competitor Comparison', 'Price', 'Loom: $15/user/month (and going up)\nScreenify: $9/month (one flat fee)\n\nWe\'re 40% cheaper. Here\'s why:\n\n[reason]', 'Pricing comparison', 'Price positioning'),
    ('COMP', 'Competitor Comparison', 'Feature', 'Feature Loom doesn\'t have: [feature]\n\n[demo]\n\nWhy we built it: [reason]', 'Unique feature demo', 'Differentiation'),
    ('COMP', 'Competitor Comparison', 'Honest', 'When to use Screen.Studio: [use case]\nWhen to use Screenify: [use case]\n\nBoth are great. We\'re better at [X].', 'Venn diagram', 'Honest positioning'),
    ('COMP', 'Competitor Comparison', 'Gap', 'Screen.Studio is Mac-only.\nLoom has no cinematic editing.\nTella is web-only.\n\nScreenify: all 3. Here\'s proof: [demo]', 'Comparison matrix', 'Market gap'),
    ('COMP', 'Competitor Comparison', 'Switcher', 'Switched from Loom to Screenify? Here\'s why [N] people did:\n\n[thread with reasons]', 'Quotes carousel', 'Social proof + pos'),
    ('COMP', 'Competitor Comparison', 'Bold claim', 'Screenify is the only screen recorder with:\n\n✓ 30+ 3D camera templates\n✓ On-device AI captions\n✓ 2x faster GPU export\n✓ Offline-first\n\n[proof video]', '4-feature proof video', 'Bold positioning'),
]

for i, (id_prefix, pillar, hook, template, asset, notes) in enumerate(templates, start=2):
    ws.cell(row=i, column=1, value=f'{id_prefix}-{i-1:02d}').alignment = CENTER
    ws.cell(row=i, column=2, value=pillar).alignment = LEFT
    ws.cell(row=i, column=3, value=hook).alignment = LEFT
    ws.cell(row=i, column=4, value=template).alignment = LEFT_TOP
    ws.cell(row=i, column=5, value=asset).alignment = LEFT_TOP
    ws.cell(row=i, column=6, value=0).alignment = CENTER
    ws.cell(row=i, column=7, value='').alignment = CENTER
    ws.cell(row=i, column=8, value=notes).alignment = LEFT_TOP

    # Color by pillar
    fill = PatternFill('solid', start_color=PILLAR_COLORS[pillar])
    for col in range(1, 9):
        c = ws.cell(row=i, column=col)
        c.font = BODY_FONT
        c.fill = fill
        c.border = BORDER

    # Row height based on template length
    lines = template.count('\n') + 1
    ws.row_dimensions[i].height = max(50, lines * 14)

ws.freeze_panes = 'A2'

# ============================================================
# Sheet 4: Weekly Calendar
# ============================================================
ws = wb.create_sheet('Weekly Calendar')
headers = ['Week', 'Dates', 'Theme', 'Top 3 Priorities', 'PH Stage', 'Beta Users Goal', 'Followers Goal', 'Waitlist Goal', 'MRR Goal', 'Status']
widths = [6, 22, 32, 50, 16, 12, 12, 12, 10, 12]
apply_header(ws, 1, headers, widths)
ws.freeze_panes = 'A2'

week_plan = [
    (1, 'Apr 6-12', 'Beta Foundation — Recruit', '1. DM 20 creators for beta\n2. Post beta recruitment on IH+Reddit\n3. Set up Twitter bio + pin tweet', '—', 5, 30, 30, 0),
    (2, 'Apr 13-19', 'Beta Foundation — Feedback', '1. Ship 2 fixes from beta feedback\n2. Collect 3 testimonials\n3. First case study draft', '—', 10, 60, 60, 0),
    (3, 'Apr 20-26', 'Landing Surgery + SEO', '1. Rewrite hero copy (add Loom comp)\n2. Publish 2 SEO posts\n3. Trim landing sections', '—', 15, 100, 100, 0),
    (4, 'Apr 27-May 3', 'Content Engine Ramp', '1. First YouTube tutorial\n2. Publish 2 more SEO posts\n3. First paying customer goal', '—', 20, 150, 150, 50),
    (5, 'May 4-10', 'Product Hunt Prep', '1. Design PH assets (gallery, gif)\n2. Build hunter list (50 names)\n3. Draft PH copy', 'Prep', 25, 220, 220, 150),
    (6, 'May 11-17', 'Audience Expansion', '1. Guest post on IH\n2. 2 newsletter pitches\n3. Comment 30 creator posts', 'Prep', 30, 320, 320, 300),
    (7, 'May 18-24', 'Launch Countdown', '1. Finalize PH assets\n2. Pre-launch email blast\n3. Schedule all launch content', 'T-2w', 35, 450, 450, 450),
    (8, 'May 25-31', 'Launch Week Prep', '1. Final PH rehearsal\n2. Line up 20 supporters\n3. Write launch day schedule', 'T-1w', 40, 600, 600, 600),
    (9, 'Jun 1-7', 'PRODUCT HUNT LAUNCH 🚀', '1. Launch day (Tue 12:01am PST)\n2. Respond to every comment\n3. Amplify everywhere', 'LAUNCH', 60, 900, 900, 900),
    (10, 'Jun 8-14', 'Post-Launch Momentum', '1. Case studies from PH users\n2. YouTube review outreach\n3. Pricing A/B test', 'Post', 80, 1200, 1100, 1200),
    (11, 'Jun 15-21', 'Conversion Optimization', '1. Email nurture sequence live\n2. Pricing page rewrite\n3. Landing A/B test', 'Post', 100, 1500, 1300, 1400),
    (12, 'Jun 22-28', 'Scale What Works', '1. Double down on top channel\n2. Plan 90-day retrospective\n3. Next quarter roadmap', 'Post', 120, 1800, 1500, 1500),
]

for i, (w, dates, theme, priorities, ph, users, fol, wl, mrr) in enumerate(week_plan, start=2):
    ws.cell(row=i, column=1, value=w).alignment = CENTER
    ws.cell(row=i, column=2, value=dates).alignment = CENTER
    ws.cell(row=i, column=3, value=theme).alignment = LEFT
    ws.cell(row=i, column=4, value=priorities).alignment = LEFT_TOP
    ws.cell(row=i, column=5, value=ph).alignment = CENTER
    ws.cell(row=i, column=6, value=users).alignment = CENTER
    ws.cell(row=i, column=7, value=fol).alignment = CENTER
    ws.cell(row=i, column=8, value=wl).alignment = CENTER
    ws.cell(row=i, column=9, value=mrr).alignment = CENTER
    ws.cell(row=i, column=10, value='Not Started').alignment = CENTER

    for col in range(1, 11):
        c = ws.cell(row=i, column=col)
        c.font = BODY_FONT
        c.border = BORDER

    # Highlight launch week
    if w == 9:
        for col in range(1, 11):
            ws.cell(row=i, column=col).fill = PatternFill('solid', start_color='FFF2CC')

    ws.row_dimensions[i].height = 70

dv_status = DataValidation(type='list', formula1='"Not Started,In Progress,On Track,At Risk,Done"', allow_blank=True)
dv_status.add(f'J2:J13')
ws.add_data_validation(dv_status)

# ============================================================
# Sheet 5: Metrics Dashboard
# ============================================================
ws = wb.create_sheet('Metrics Dashboard')
headers = ['Week', 'Dates', 'Followers (X)', 'F Target', 'F Delta', 'Waitlist', 'WL Target', 'WL Delta',
           'Paying Users', 'PU Target', 'MRR ($)', 'MRR Target', 'Tweets Posted', 'Impressions', 'Avg Impressions/Tweet',
           'DMs Sent', 'DM Response Rate (%)', 'Blog Posts', 'YouTube Videos', 'Status']
widths = [6, 14, 11, 9, 9, 9, 9, 9, 11, 9, 10, 10, 11, 12, 15, 9, 15, 10, 12, 12]
apply_header(ws, 1, headers, widths)
ws.freeze_panes = 'C2'

targets = [(30,30,0,0), (60,60,0,0), (100,100,0,0), (150,150,1,50), (220,220,3,150), (320,320,6,300),
           (450,450,9,450), (600,600,12,600), (900,900,18,900), (1200,1100,24,1200), (1500,1300,28,1400), (1800,1500,30,1500)]

for i, (w, dates, theme, _, _, _, _, _, _) in enumerate(week_plan, start=2):
    f_t, wl_t, pu_t, mrr_t = targets[i-2]
    ws.cell(row=i, column=1, value=w).alignment = CENTER
    ws.cell(row=i, column=2, value=dates).alignment = CENTER
    ws.cell(row=i, column=3, value=0).alignment = CENTER  # actual followers
    ws.cell(row=i, column=4, value=f_t).alignment = CENTER
    ws.cell(row=i, column=5, value=f'=C{i}-D{i}').alignment = CENTER
    ws.cell(row=i, column=6, value=0).alignment = CENTER
    ws.cell(row=i, column=7, value=wl_t).alignment = CENTER
    ws.cell(row=i, column=8, value=f'=F{i}-G{i}').alignment = CENTER
    ws.cell(row=i, column=9, value=0).alignment = CENTER
    ws.cell(row=i, column=10, value=pu_t).alignment = CENTER
    ws.cell(row=i, column=11, value=0).alignment = CENTER
    ws.cell(row=i, column=12, value=mrr_t).alignment = CENTER
    ws.cell(row=i, column=13, value=0).alignment = CENTER
    ws.cell(row=i, column=14, value=0).alignment = CENTER
    ws.cell(row=i, column=15, value=f'=IF(M{i}=0,0,N{i}/M{i})').alignment = CENTER
    ws.cell(row=i, column=16, value=0).alignment = CENTER
    ws.cell(row=i, column=17, value=0).alignment = CENTER
    ws.cell(row=i, column=18, value=0).alignment = CENTER
    ws.cell(row=i, column=19, value=0).alignment = CENTER
    ws.cell(row=i, column=20, value=f'=IF(AND(C{i}>=D{i}*0.9,F{i}>=G{i}*0.9),"On Track",IF(AND(C{i}>=D{i}*0.7,F{i}>=G{i}*0.7),"At Risk","Behind"))').alignment = CENTER

    for col in range(1, 21):
        c = ws.cell(row=i, column=col)
        c.font = BODY_FONT
        c.border = BORDER

# Conditional formatting on Status column
from openpyxl.styles import Font as F
ws.conditional_formatting.add('T2:T13', CellIsRule(operator='equal', formula=['"On Track"'], fill=PatternFill('solid', start_color='C6EFCE')))
ws.conditional_formatting.add('T2:T13', CellIsRule(operator='equal', formula=['"At Risk"'], fill=PatternFill('solid', start_color='FFEB9C')))
ws.conditional_formatting.add('T2:T13', CellIsRule(operator='equal', formula=['"Behind"'], fill=PatternFill('solid', start_color='FFC7CE')))

# Conditional formatting on Delta columns (green if >=0, red if <0)
for col_letter in ['E', 'H']:
    ws.conditional_formatting.add(f'{col_letter}2:{col_letter}13', CellIsRule(operator='greaterThanOrEqual', formula=['0'], font=Font(name='Arial', size=10, color='006100', bold=True)))
    ws.conditional_formatting.add(f'{col_letter}2:{col_letter}13', CellIsRule(operator='lessThan', formula=['0'], font=Font(name='Arial', size=10, color='9C0006', bold=True)))

# ============================================================
# Sheet 6: Outreach CRM
# ============================================================
ws = wb.create_sheet('Outreach CRM')
headers = ['#', 'Name', 'Handle/Email', 'Platform', 'Category', 'Audience Size', 'Relevance (1-5)', 'Status', 'Last Contact', 'Response?', 'Outcome', 'Notes']
widths = [5, 22, 24, 12, 18, 13, 14, 14, 13, 11, 22, 30]
apply_header(ws, 1, headers, widths)
ws.freeze_panes = 'A2'

# Pre-fill 100 rows
for i in range(2, 102):
    ws.cell(row=i, column=1, value=i-1).alignment = CENTER
    ws.cell(row=i, column=8, value='Not Contacted').alignment = CENTER
    ws.cell(row=i, column=10, value='No').alignment = CENTER
    for col in range(1, 13):
        c = ws.cell(row=i, column=col)
        c.font = BODY_FONT
        c.border = BORDER
    ws.row_dimensions[i].height = 22

dv_platform = DataValidation(type='list', formula1='"Twitter/X,YouTube,IndieHackers,Reddit,LinkedIn,Newsletter,Email,Other"', allow_blank=True)
dv_platform.add('D2:D101')
ws.add_data_validation(dv_platform)

dv_cat = DataValidation(type='list', formula1='"Beta Tester,YouTuber,Newsletter,Influencer,PH Supporter,Customer Lead,Partner"', allow_blank=True)
dv_cat.add('E2:E101')
ws.add_data_validation(dv_cat)

dv_status = DataValidation(type='list', formula1='"Not Contacted,DM Sent,Replied,In Talks,Converted,Dead"', allow_blank=True)
dv_status.add('H2:H101')
ws.add_data_validation(dv_status)

dv_yn = DataValidation(type='list', formula1='"Yes,No,Pending"', allow_blank=True)
dv_yn.add('J2:J101')
ws.add_data_validation(dv_yn)

dv_score = DataValidation(type='list', formula1='"1,2,3,4,5"', allow_blank=True)
dv_score.add('G2:G101')
ws.add_data_validation(dv_score)

# ============================================================
# Sheet 7: Asset Library
# ============================================================
ws = wb.create_sheet('Asset Library')
headers = ['#', 'Asset Name', 'Type', 'Description', 'File Location / Link', 'Status', 'Times Reused', 'Best Tweet ID', 'Notes']
widths = [5, 32, 12, 45, 30, 14, 13, 13, 30]
apply_header(ws, 1, headers, widths)
ws.freeze_panes = 'A2'

assets = [
    ('Screen recorder demo (15s)', 'Video', 'Raw → Edit → Export showcase, 15 seconds, vertical + horizontal versions'),
    ('3D camera templates showcase (30s)', 'Video', 'Grid of 4 templates applied to same recording'),
    ('Callout styles showcase (20s)', 'Video', 'All 8 callout styles applied in sequence'),
    ('Auto-zoom demo (15s)', 'Video', 'Before/after auto-zoom on click points'),
    ('AI captions demo (20s)', 'Video', 'Voice → captions with 50+ language switcher'),
    ('Metal export speed comparison (20s)', 'Video', 'Split-screen timer: Metal vs Standard export'),
    ('Before/After cinematic (30s)', 'Video', 'Raw boring recording → full Screenify treatment'),
    ('Loom vs Screenify comparison (30s)', 'Video', 'Same recording in both tools side-by-side'),
    ('Pricing comparison card', 'Image', 'Visual: Loom $15 vs Screen.Studio $89 vs Screenify $9'),
    ('Feature matrix graphic', 'Image', 'Grid showing Screenify unique features vs competitors'),
    ('Progress dashboard screenshot', 'Image', 'Analytics/PostHog dashboard for build-in-public posts'),
    ('Solo founder desk photo', 'Image', 'Personal workspace photo for BTS posts'),
    ('Template gallery overview', 'Image', 'Full grid of all 30+ camera templates'),
    ('Quote/testimonial card template', 'Image', 'Designed template for customer quotes'),
    ('Keyboard shortcuts cheat sheet', 'Image', 'Shareable reference graphic'),
]

for i, (name, typ, desc) in enumerate(assets, start=2):
    ws.cell(row=i, column=1, value=i-1).alignment = CENTER
    ws.cell(row=i, column=2, value=name).alignment = LEFT
    ws.cell(row=i, column=3, value=typ).alignment = CENTER
    ws.cell(row=i, column=4, value=desc).alignment = LEFT_TOP
    ws.cell(row=i, column=5, value='').alignment = LEFT
    ws.cell(row=i, column=6, value='To Create').alignment = CENTER
    ws.cell(row=i, column=7, value=0).alignment = CENTER
    ws.cell(row=i, column=8, value='').alignment = CENTER
    ws.cell(row=i, column=9, value='').alignment = LEFT_TOP

    for col in range(1, 10):
        c = ws.cell(row=i, column=col)
        c.font = BODY_FONT
        c.border = BORDER
    ws.row_dimensions[i].height = 35

dv_astatus = DataValidation(type='list', formula1='"To Create,In Progress,Done,Needs Update"', allow_blank=True)
dv_astatus.add('F2:F16')
ws.add_data_validation(dv_astatus)

# ============================================================
# Sheet 8: Weekly Review
# ============================================================
ws = wb.create_sheet('Weekly Review')
ws.column_dimensions['A'].width = 6
ws.column_dimensions['B'].width = 25
for col in 'CDEFGHIJKLMN':
    ws.column_dimensions[col].width = 18

# Header row
ws.cell(row=1, column=1, value='Week').font = HEADER_FONT
ws.cell(row=1, column=1).fill = HEADER_FILL
ws.cell(row=1, column=1).alignment = CENTER
ws.cell(row=1, column=2, value='Category').font = HEADER_FONT
ws.cell(row=1, column=2).fill = HEADER_FILL
ws.cell(row=1, column=2).alignment = CENTER

for w in range(1, 13):
    c = ws.cell(row=1, column=2+w, value=f'W{w}')
    c.font = HEADER_FONT
    c.fill = HEADER_FILL
    c.alignment = CENTER

# Review categories (rows)
review_cats = [
    'What worked (top 3)',
    'What didn\'t work',
    'Biggest win',
    'Biggest blocker',
    'Lessons learned',
    'Next week focus',
    'Energy level (1-10)',
    'Revenue this week ($)',
    'New users this week',
    'Top-performing tweet',
]

for i, cat in enumerate(review_cats, start=2):
    ws.cell(row=i, column=2, value=cat).font = SUBHEADER_FONT
    ws.cell(row=i, column=2).fill = SUBHEADER_FILL
    ws.cell(row=i, column=2).alignment = LEFT
    ws.cell(row=i, column=2).border = BORDER
    for w in range(1, 13):
        c = ws.cell(row=i, column=2+w, value='')
        c.font = BODY_FONT
        c.border = BORDER
        c.alignment = LEFT_TOP
    ws.row_dimensions[i].height = 60

ws.row_dimensions[1].height = 28
ws.freeze_panes = 'C2'

# Save
output = '/sessions/gracious-jolly-dijkstra/mnt/Screenify Studio Cowork/Screenify-90-Day-Tracker.xlsx'
wb.save(output)
print(f'Saved: {output}')
print(f'Sheets: {wb.sheetnames}')
