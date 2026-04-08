"""
Patch v5: Add 3 new pillars + Bonus Content Pool sheet.
- New pillars: Community Question, Tips & Craft, Indirect Insight
- Don't touch existing 180 tweets
- Add Bonus Content Pool sheet with ~45 pre-written evergreen tweets
- Update Daily Tracker pillar dropdowns (9 options now)
- Update Content Mix Rules with new ratio
- Update QA Check with new rules for bonus pillars
"""
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule

FILE = "mnt/Screenify Studio Cowork/Screenify-90-Day-Tracker.xlsx"
wb = load_workbook(FILE)

thin = Side(border_style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

# ============================================================
# STEP 1: Update Pillar Dropdowns in Daily Tracker
# ============================================================
ws = wb['Daily Tracker']

# New 9-pillar list
NEW_PILLARS = (
    "Build-in-Public,Feature Showcase,Tutorial,Behind-the-Scenes,"
    "Customer Stories,Competitor Comparison,Community Question,"
    "Tips & Craft,Indirect Insight"
)

# Remove old pillar data validations
dvs_to_remove = []
for dv in ws.data_validations.dataValidation:
    if dv.formula1 and "Build-in-Public" in str(dv.formula1):
        dvs_to_remove.append(dv)
for dv in dvs_to_remove:
    ws.data_validations.dataValidation.remove(dv)

# Re-add with 9 pillars
dv_pillar = DataValidation(type="list", formula1=f'"{NEW_PILLARS}"', allow_blank=True)
ws.add_data_validation(dv_pillar)
# Pillar columns: G (T1=7), O (T2=15), W (T3=23)
for col_letter in ["G", "O", "W"]:
    dv_pillar.add(f"{col_letter}3:{col_letter}94")

# ============================================================
# STEP 2: Create Bonus Content Pool sheet
# ============================================================
if "Bonus Content Pool" in wb.sheetnames:
    del wb["Bonus Content Pool"]
bp = wb.create_sheet("Bonus Content Pool")

# Headers
headers = ["#", "Pillar", "Priority", "Tweet Text", "Media Type", "Channel", "Posted As", "Status", "Date Posted", "Notes"]
widths = [5, 18, 10, 60, 14, 22, 16, 12, 12, 25]

for i, (h, w) in enumerate(zip(headers, widths), 1):
    cell = bp.cell(row=1, column=i)
    cell.value = h
    cell.font = Font(bold=True, color="FFFFFF", size=11)
    cell.fill = PatternFill("solid", fgColor="7030A0")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = BORDER
    bp.column_dimensions[cell.column_letter].width = w

bp.row_dimensions[1].height = 32

# Pre-filled bonus tweets
# Format: (pillar, priority, text, media_type, channel, posted_as, notes)
bonus_tweets = [
    # ============ COMMUNITY QUESTION (15) ============
    ("Community Question", "P0",
     "Hey founders, quick question:\n\nWhat tools are you using to record demo videos?\n\nLoom? QuickTime? Something else?\n\nCurious what the stack looks like for solo builders.",
     "None", "Twitter+Threads+IH", "Personal",
     "Reply to every comment. Pin best reply."),
    ("Community Question", "P0",
     "Solo founders — honest question:\n\nHow many hours/week do you spend on content vs shipping?\n\n• < 5h\n• 5-10h\n• 10-20h\n• 20+h\n\nShare your ratio.",
     "None", "Twitter+Threads", "Personal",
     "Poll-style. High engagement expected."),
    ("Community Question", "P0",
     "What's the ONE thing your screen recorder can't do that you wish it could?\n\nDrop it below. I'm collecting.",
     "None", "Twitter+Threads+IH+Reddit", "Personal",
     "User research disguised as tweet. Save responses to product backlog."),
    ("Community Question", "P1",
     "Demo video length — what's your sweet spot?\n\n• < 30 seconds\n• 30-60 seconds\n• 60-120 seconds\n• 2+ minutes\n\nShare your hit rate.",
     "None", "Twitter+Threads+LinkedIn", "Personal",
     "Good for LinkedIn crosspost."),
    ("Community Question", "P1",
     "Mac users: when recording your screen, do you prefer...\n\n• Native apps (Screenify, QuickTime)\n• Electron apps (Loom, Zight)\n• Browser extensions\n\nWhy?",
     "None", "Twitter+Threads", "Personal",
     "Native app advocacy. Honest answers."),
    ("Community Question", "P1",
     "Indie hackers — what convinced you to switch from your old screen recorder?\n\nPrice? Features? Annoyance? Curious.",
     "None", "Twitter+Threads+IH", "Personal",
     "Competitor intel."),
    ("Community Question", "P1",
     "Honest poll for product marketers:\n\nHow do you actually measure demo video ROI?\n\n• View count\n• Signup attribution\n• Sales demos watched\n• Gut feeling\n\nMixed reactions welcome.",
     "None", "Twitter+Threads+LinkedIn", "Personal",
     "Push on LinkedIn for B2B reach."),
    ("Community Question", "P1",
     "Question for the build-in-public crowd:\n\nHelpful or cringe?\n\nI'm leaning helpful but want unfiltered takes.",
     "None", "Twitter+Threads", "Personal",
     "Meta-discussion. Can generate debate."),
    ("Community Question", "P1",
     "Shipping features vs shipping content — which drains you more?\n\nFor me it's content. You?",
     "None", "Twitter+Threads", "Personal",
     "Relatable. Invites self-disclosure."),
    ("Community Question", "P2",
     "Founders at your first $100 MRR: how many followers did you have?\n\nI want the full range. No judgment.",
     "None", "Twitter+Threads+IH", "Personal",
     "Reveals audience = revenue correlation."),
    ("Community Question", "P2",
     "Recording workflow poll:\n\n• Raw record, post unedited\n• Script → record → light edit\n• Fully scripted + heavy edit\n\nWhich ships most videos?",
     "None", "Twitter+Threads", "Personal",
     ""),
    ("Community Question", "P2",
     "Background music in demo videos:\n\n• Always\n• Sometimes\n• Never\n\nWhat's your rule?",
     "None", "Twitter+Threads", "Personal",
     "Low-cost engagement tweet."),
    ("Community Question", "P2",
     "What's the WORST piece of marketing advice you ever got?\n\nI'll start: 'Post every day, volume wins.'\n\nNope. Quality wins.",
     "None", "Twitter+Threads+LinkedIn", "Personal",
     "Starter tweet with hot take invites replies."),
    ("Community Question", "P2",
     "Product Hunt launchers: what's the ONE thing you'd do differently next time?\n\nI'm prepping my launch. Learning from your scars.",
     "None", "Twitter+Threads+IH", "Personal",
     "Ask before Week 5 PH prep."),
    ("Community Question", "P2",
     "Curious — what's your 'I can't believe this tool costs $X/mo' rant?\n\nMine is video hosting. $40/mo for 20 videos. Absurd.",
     "None", "Twitter+Threads+IH", "Personal",
     "Vent tweet. Invites commiseration."),

    # ============ TIPS & CRAFT (15) ============
    ("Tips & Craft", "P0",
     "3 mistakes I made recording my first demo video:\n\n1. Showing every feature (nobody cares)\n2. No cursor highlighting\n3. Starting with the UI tour\n\nFix: Show the outcome first, then how.",
     "Thread+Images", "Twitter+Threads+LinkedIn", "Personal",
     "Authority content. Thread with 3 cards."),
    ("Tips & Craft", "P0",
     "The 10-second rule for demos:\n\nIf the viewer can't tell what your product does in 10 seconds, they won't watch the other 50.\n\nStart with the outcome. Every time.",
     "None", "Twitter+Threads+LinkedIn", "Personal",
     "Short-form wisdom tweet."),
    ("Tips & Craft", "P0",
     "Why your demo video feels flat:\n\nYou're showing WHAT the tool does.\n\nShow WHY it matters.\n\n'Here's our timeline' ❌\n'Here's how we cut editing time in half' ✅",
     "None", "Twitter+Threads+LinkedIn", "Personal",
     "Common mistake reframe."),
    ("Tips & Craft", "P0",
     "5 ways to make your screen recordings look cinematic:\n\n1. Auto-zoom on the cursor\n2. Background wallpaper (not your messy desktop)\n3. Rounded corners on windows\n4. Smooth cursor movement\n5. Background music (subtle)",
     "Thread+Images", "Twitter+Threads+LinkedIn", "Personal",
     "Listicle. Good for LinkedIn."),
    ("Tips & Craft", "P1",
     "Cursor movement = storytelling.\n\nJerky cursor = amateur.\nSmooth cursor = polished.\nZoomed cursor = professional.\n\nThis one detail separates $0 demos from $100k demos.",
     "GIF", "Twitter+Threads+LinkedIn", "Personal",
     "GIF showing before/after cursor smoothing."),
    ("Tips & Craft", "P1",
     "Stop using screenshots for demos.\n\nGIFs convert 2-3x better.\n\nWhy? Motion grabs attention. Static images get scrolled past.\n\n(Rule of thumb: <15s, <15MB, loop cleanly)",
     "GIF", "Twitter+Threads+LinkedIn", "Personal",
     "Meta-demo with actual GIF."),
    ("Tips & Craft", "P1",
     "The 'beginner's demo' formula:\n\n1. State the problem (5s)\n2. Show the solution (20s)\n3. End with a CTA (5s)\n\nThat's it. Don't overthink it.",
     "None", "Twitter+Threads+LinkedIn", "Personal",
     "Formula tweet. High saves."),
    ("Tips & Craft", "P1",
     "Why your demo is too long:\n\nYou're explaining what viewers can infer.\n\nCut every sentence that describes what they just saw.\n\nShow, don't narrate.",
     "None", "Twitter+Threads", "Personal",
     "Writing principle applied to video."),
    ("Tips & Craft", "P1",
     "Recording voice-over: my home studio setup ($50 total)\n\n• USB mic (Samson Q2U, $60)\n• Blanket around me (free)\n• Record after 10pm (quiet)\n\nThat's the whole stack.",
     "Screenshot", "Twitter+Threads+LinkedIn", "Personal",
     "Minimalist gear post."),
    ("Tips & Craft", "P2",
     "Background music in demos:\n\n✅ Instrumental, low BPM, -20dB\n❌ Lyrics, upbeat, -6dB\n\nMusic should support the voice, not compete with it.",
     "None", "Twitter+Threads+LinkedIn", "Personal",
     ""),
    ("Tips & Craft", "P2",
     "How to record demos without showing sensitive data:\n\n1. Use a burner account\n2. Seed fake but realistic data\n3. Blur after recording (last resort)\n\nNever #3 alone — it screams 'unprepared'.",
     "None", "Twitter+Threads+LinkedIn", "Personal",
     ""),
    ("Tips & Craft", "P2",
     "Thumbnail rules for demo videos:\n\n• Face (if founder-led): +30% CTR\n• Big text (3-5 words)\n• Emotion (surprised, happy, confused)\n• Contrast colors\n\nNot doing these = half the clicks.",
     "Thread+Images", "Twitter+Threads+LinkedIn", "Personal",
     "YouTube marketing advice."),
    ("Tips & Craft", "P2",
     "The 3-layer rule for demo videos:\n\nLayer 1: Screen (primary)\nLayer 2: Cursor (focus)\nLayer 3: Webcam (trust)\n\nAll 3 together = 2x more conversion than screen-only.",
     "None", "Twitter+Threads+LinkedIn", "Personal",
     ""),
    ("Tips & Craft", "P2",
     "Color grading for screen recordings?\n\nUsually no.\n\nBut if you add it:\n• Warm tones for friendly products\n• Cool tones for serious products\n• Never saturate your UI beyond true colors\n\nSubtlety wins.",
     "None", "Twitter+Threads+LinkedIn", "Personal",
     ""),
    ("Tips & Craft", "P2",
     "Why I always zoom in on demo videos:\n\nViewers watch on phones.\nYour UI is designed for desktop.\nIf you don't zoom, they can't read.\n\nAttention economics 101.",
     "GIF", "Twitter+Threads+LinkedIn", "Personal",
     "Fundamental principle."),

    # ============ INDIRECT INSIGHT (15) ============
    ("Indirect Insight", "P0",
     "Solo founders underestimate video as a growth channel.\n\nWhy? Because video feels expensive.\n\nIt isn't anymore. Screen + voice + 5 minutes = more distribution than a 2000-word blog post.\n\nWe're under-indexing.",
     "None", "Twitter+Threads+LinkedIn", "Personal",
     "Trend observation."),
    ("Indirect Insight", "P0",
     "4 months of silent building taught me this:\n\nPacing matters more than speed.\n\nShip 1 great feature per week → compound trust.\nShip 7 mediocre features → compound regret.\n\nSlow is smooth. Smooth is fast.",
     "None", "Twitter+Threads+LinkedIn", "Personal",
     "Personal lesson. Connects to your backstory."),
    ("Indirect Insight", "P0",
     "Content compounds. Code doesn't.\n\n1 great tweet → referenced for months.\n1 great feature → shipped once, forgotten.\n\nContent is the solo founder's unfair advantage.",
     "None", "Twitter+Threads+LinkedIn", "Personal",
     "Provocative take."),
    ("Indirect Insight", "P1",
     "Build in public vs stealth mode:\n\nBIP wins followers, loses surprise.\nStealth wins launches, loses momentum.\n\nReal answer: hybrid. Build quietly. Launch loudly. Grow publicly.\n\nThat's what I'm doing.",
     "None", "Twitter+Threads+LinkedIn+IH", "Personal",
     "Trade-off essay."),
    ("Indirect Insight", "P1",
     "The only unfair advantage solo founders have:\n\nNot speed. Not focus. Not grit.\n\nIt's tight feedback loops.\n\nUser emails you → you ship → you email back.\n\n24 hours. That's our moat.",
     "None", "Twitter+Threads+LinkedIn+IH", "Personal",
     "Reframe common wisdom."),
    ("Indirect Insight", "P1",
     "Why email newsletters beat Twitter followers:\n\n• Twitter: you rent\n• Email: you own\n• Twitter: algorithm decides reach\n• Email: you decide\n\n1 email subscriber ~ 10 Twitter followers (in actual value).",
     "None", "Twitter+Threads+LinkedIn", "Personal",
     "Contrarian to Twitter-first advice."),
    ("Indirect Insight", "P1",
     "Shipping daily vs shipping meaningful:\n\nFalse binary.\n\nShip daily to NOT FORGET momentum.\nShip meaningful to NOT WASTE momentum.\n\nBoth. Not either.",
     "None", "Twitter+Threads+LinkedIn+IH", "Personal",
     "Philosophy tweet."),
    ("Indirect Insight", "P1",
     "The hidden cost of scattered tools:\n\nI audited my stack last week.\n\n47 tools.\n$890/month.\n\nI use 8 of them daily.\n\nSolo founders: consolidate or bleed out.",
     "Chart", "Twitter+Threads+LinkedIn+IH", "Personal",
     "Relatable pain. Chart of tool count."),
    ("Indirect Insight", "P1",
     "Pricing psychology lesson from Screenify:\n\n$9/mo felt cheap → 'is it even good?'\n$19/mo felt respected → 'this is serious'\n\nRaised prices, conversions went UP.\n\nStop pricing from fear.",
     "None", "Twitter+Threads+LinkedIn+IH", "Personal",
     "Wait until you have this data."),
    ("Indirect Insight", "P2",
     "Marketing-first vs product-first for solo founders:\n\nProduct-first: build too long, launch to silence.\nMarketing-first: launch too early, can't retain.\n\nAnswer: 60/40 product, 40/60 after V1 ships.\n\nI'm learning this live.",
     "None", "Twitter+Threads+LinkedIn+IH", "Personal",
     ""),
    ("Indirect Insight", "P2",
     "Talking to users > reading feedback.\n\nWritten feedback = polite.\nVoice feedback = honest.\n\n10 minutes on Zoom > 50 tickets in Intercom.\n\nAlways.",
     "None", "Twitter+Threads+LinkedIn", "Personal",
     ""),
    ("Indirect Insight", "P2",
     "Burnout warning signs I missed (month 3):\n\n• Shipping without joy\n• Checking metrics obsessively\n• Dreading Mondays\n• 'Just one more feature' thinking\n\nRest isn't lazy. It's maintenance.",
     "None", "Twitter+Threads+LinkedIn+IH", "Personal",
     "Vulnerable post. Builds trust."),
    ("Indirect Insight", "P2",
     "I tracked my productivity by hour for 30 days.\n\nFindings:\n• 6-9am: 60% of my real output\n• 2-4pm: 90% of my fake output\n• 9pm+: emotional decisions I regretted\n\nSchedule accordingly.",
     "Chart", "Twitter+Threads+LinkedIn+IH", "Personal",
     "Data-driven self-reflection."),
    ("Indirect Insight", "P2",
     "My honest MRR chart:\n\n• Month 1: $0\n• Month 2: $0\n• Month 3: $47\n• Month 4: $218\n• Month 5: $503 (now)\n\nBumpy. Not exponential. Real.",
     "Chart", "Twitter+Threads+LinkedIn+IH", "Personal",
     "Update numbers to match reality."),
    ("Indirect Insight", "P2",
     "The solo founder math nobody talks about:\n\nTime to build: weeks\nTime to distribute: months\nTime to compound: years\n\nMost founders quit at month 4.\nThat's exactly when compounding starts.",
     "None", "Twitter+Threads+LinkedIn+IH", "Personal",
     "Motivation + reality check."),
]

# Pillar color coding (match Daily Tracker)
pillar_colors = {
    "Community Question": "E1D5E7",    # light purple
    "Tips & Craft": "D5E8D4",          # light green
    "Indirect Insight": "FFE6CC",      # light orange
}

priority_fills = {"P0": "FFC7CE", "P1": "FFEB9C", "P2": "D9E1F2"}

row = 2
for i, (pillar, priority, text, media, channel, posted_as, notes) in enumerate(bonus_tweets, 1):
    bp.cell(row=row, column=1).value = i
    bp.cell(row=row, column=2).value = pillar
    bp.cell(row=row, column=3).value = priority
    bp.cell(row=row, column=4).value = text
    bp.cell(row=row, column=5).value = media
    bp.cell(row=row, column=6).value = channel
    bp.cell(row=row, column=7).value = posted_as
    bp.cell(row=row, column=8).value = "Draft"
    bp.cell(row=row, column=9).value = ""
    bp.cell(row=row, column=10).value = notes

    # Pillar color
    if pillar in pillar_colors:
        bp.cell(row=row, column=2).fill = PatternFill("solid", fgColor=pillar_colors[pillar])
        bp.cell(row=row, column=2).font = Font(bold=True, size=10)

    # Priority color
    if priority in priority_fills:
        bp.cell(row=row, column=3).fill = PatternFill("solid", fgColor=priority_fills[priority])
        bp.cell(row=row, column=3).font = Font(bold=True, size=10)

    # Alignment
    bp.cell(row=row, column=1).alignment = Alignment(horizontal="center", vertical="center")
    bp.cell(row=row, column=2).alignment = Alignment(horizontal="center", vertical="center")
    bp.cell(row=row, column=3).alignment = Alignment(horizontal="center", vertical="center")
    bp.cell(row=row, column=4).alignment = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)
    for c in range(5, 11):
        bp.cell(row=row, column=c).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Borders
    for c in range(1, 11):
        bp.cell(row=row, column=c).border = BORDER
        if c != 2 and c != 3:
            bp.cell(row=row, column=c).font = Font(size=10)

    bp.row_dimensions[row].height = 84

    row += 1

last_content_row = row - 1

# Data validations on Bonus Content Pool
dv_pillar_bp = DataValidation(type="list", formula1=f'"{NEW_PILLARS}"', allow_blank=True)
bp.add_data_validation(dv_pillar_bp)
dv_pillar_bp.add(f"B2:B200")

dv_prio = DataValidation(type="list", formula1='"P0,P1,P2"', allow_blank=True)
bp.add_data_validation(dv_prio)
dv_prio.add(f"C2:C200")

dv_media = DataValidation(type="list", formula1='"None,Screenshot,GIF,Video,Thread+Images,Chart"', allow_blank=True)
bp.add_data_validation(dv_media)
dv_media.add(f"E2:E200")

dv_channel = DataValidation(type="list",
    formula1='"Twitter,Twitter+Threads,Twitter+LinkedIn,Twitter+Threads+LinkedIn,Twitter+Threads+IH,Twitter+Threads+Reddit,Twitter+Threads+LinkedIn+IH,Twitter+Threads+LinkedIn+IH+Reddit,Reddit,IH,LinkedIn,Threads"',
    allow_blank=True)
bp.add_data_validation(dv_channel)
dv_channel.add(f"F2:F200")

dv_posted = DataValidation(type="list", formula1='"Personal,@ScreenifyStudio,Both (RT)"', allow_blank=True)
bp.add_data_validation(dv_posted)
dv_posted.add(f"G2:G200")

dv_status = DataValidation(type="list", formula1='"Draft,Ready,Posted,Archived"', allow_blank=True)
bp.add_data_validation(dv_status)
dv_status.add(f"H2:H200")

# Conditional formatting for Status
bp.conditional_formatting.add(f"H2:H{last_content_row}", CellIsRule(operator="equal", formula=['"Posted"'], fill=PatternFill("solid", fgColor="C6EFCE"), font=Font(bold=True, color="006100")))
bp.conditional_formatting.add(f"H2:H{last_content_row}", CellIsRule(operator="equal", formula=['"Ready"'], fill=PatternFill("solid", fgColor="FFEB9C"), font=Font(bold=True, color="9C5700")))
bp.conditional_formatting.add(f"H2:H{last_content_row}", CellIsRule(operator="equal", formula=['"Archived"'], fill=PatternFill("solid", fgColor="E7E6E6"), font=Font(color="595959")))

# Freeze header
bp.freeze_panes = "A2"

# Auto filter
bp.auto_filter.ref = f"A1:J{last_content_row}"

# Info section at bottom
info_row = last_content_row + 3
info_cell = bp.cell(row=info_row, column=1)
info_cell.value = "💡 HOW TO USE BONUS CONTENT POOL"
info_cell.font = Font(bold=True, size=12, color="FFFFFF")
info_cell.fill = PatternFill("solid", fgColor="7030A0")
bp.merge_cells(start_row=info_row, start_column=1, end_row=info_row, end_column=10)
info_cell.alignment = Alignment(vertical="center", horizontal="left", indent=1)
bp.row_dimensions[info_row].height = 28

info_lines = [
    "• These are EVERGREEN tweets — post anytime, not tied to specific dates.",
    "• Daily Tracker has 3 scheduled slots. Bonus Pool is for extras (post 4th or 5th tweet on high-energy days).",
    "• Rule of thumb: 1-2 Community Questions + 1-2 Tips & Craft per week, alongside your scheduled content.",
    "• Flow: pick a draft → edit/personalize → set Status to Ready → post → mark Posted + add Date Posted.",
    "• Archive used tweets (don't delete) so you can measure which pillars drove most engagement over 90 days.",
    "",
    "PILLAR PURPOSES:",
    "  • Community Question — spark replies, do user research, appear in people's feeds via engagement.",
    "  • Tips & Craft — build authority as the screen-recording/demo-video expert. Attracts adjacent audience.",
    "  • Indirect Insight — solo founder life, content/marketing wisdom. Reaches people who don't yet know Screenify.",
    "",
    "POSTING RHYTHM SUGGESTION:",
    "  • Monday: 1 Community Question (kicks week with engagement)",
    "  • Wednesday: 1 Tips & Craft (midweek authority content)",
    "  • Friday: 1 Indirect Insight (reflection / weekly wrap-up)",
    "",
    "MEDIA NOTES:",
    "  • Community Questions → usually text-only (faster to post, replies > media).",
    "  • Tips & Craft → add GIF when demonstrating something visual. Text-only is OK too.",
    "  • Indirect Insight → text-only essays work best. Add Chart only when citing data.",
]

for i, line in enumerate(info_lines, 1):
    r = info_row + i
    cell = bp.cell(row=r, column=1)
    cell.value = line
    bp.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
    if line.strip().upper() == line.strip() and len(line.strip()) > 3 and not line.startswith("  "):
        cell.font = Font(bold=True, size=11, color="1F4E79")
    else:
        cell.font = Font(size=10)
    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=2)
    bp.row_dimensions[r].height = 20

# ============================================================
# STEP 3: Update Content Mix Rules sheet
# ============================================================
mix_ws = wb['Content Mix Rules']
add_row = mix_ws.max_row + 2

new_section = [
    ("UPDATED PILLAR MIX — 9 PILLARS (v2, adds Community/Tips/Indirect)", "header"),
    ("", "blank"),
    ("Build-in-Public ............ 25%  (your story, metrics, milestones)", "body"),
    ("Feature Showcase ........... 15%  (product demos)", "body"),
    ("Tutorial ................... 10%  (how-to Screenify)", "body"),
    ("Behind-the-Scenes .......... 10%  (desk photos, bug moments)", "body"),
    ("Customer Stories ........... 10%  (testimonials, DMs)", "body"),
    ("Competitor Comparison ...... 5%   (vs Loom/Descript)", "body"),
    ("Community Question ......... 10%  (open questions, polls) ← NEW", "body"),
    ("Tips & Craft ............... 10%  (demo/video craft, not Screenify)  ← NEW", "body"),
    ("Indirect Insight ........... 5%   (solo founder life, marketing)   ← NEW", "body"),
    ("", "blank"),
    ("WHY ADD 3 NEW PILLARS?", "subheader"),
    ("", "blank"),
    ("Original 6 pillars were 100% product-centric → self-promotional, hard to grow organically.", "body"),
    ("New 3 pillars attract WIDER audience who don't yet know Screenify.", "body"),
    ("Formula (Levels/Marc Lou/Tony Dinh): 40% personal journey + 20% product + 40% tips/questions/indirect.", "body"),
    ("", "blank"),
    ("COMMUNITY QUESTION — playbook", "subheader"),
    ("", "blank"),
    ("  • Ask genuine questions you actually want answered.", "body"),
    ("  • End with 'Drop below' / 'Curious' / 'Share your take' to explicitly invite replies.", "body"),
    ("  • Reply to EVERY comment within 4h. Algorithm rewards conversation.", "body"),
    ("  • Use polls when you want votes (4 options max). Use open-ended when you want stories.", "body"),
    ("  • Save responses to a 'User Research' doc → feeds product roadmap.", "body"),
    ("", "blank"),
    ("TIPS & CRAFT — playbook", "subheader"),
    ("", "blank"),
    ("  • Topic: demo videos, screen recording craft, webcam framing, cursor movement, editing.", "body"),
    ("  • DON'T plug Screenify. Authority content > sales pitch.", "body"),
    ("  • Format: short formulas, listicles, before/after, contrarian takes.", "body"),
    ("  • Cross-post to LinkedIn — tips content performs 3-5x better there than on Twitter.", "body"),
    ("  • These tweets compound: high saves + bookmarks → evergreen traffic.", "body"),
    ("", "blank"),
    ("INDIRECT INSIGHT — playbook", "subheader"),
    ("", "blank"),
    ("  • Topic: solo founder life, content strategy, marketing principles, productivity, pricing.", "body"),
    ("  • Don't mention Screenify at all. These are thought-leadership tweets.", "body"),
    ("  • Best for: late afternoon / evening slot when audience is reflective.", "body"),
    ("  • Cross-post: Twitter + Threads + LinkedIn + IndieHackers. Maximum reach.", "body"),
    ("  • These tweets bring NEW followers who later convert to product users.", "body"),
    ("", "blank"),
    ("WHEN TO POST FROM BONUS POOL", "subheader"),
    ("", "blank"),
    ("  • High-energy days (inspiration hits): add 4th or 5th tweet from pool.", "body"),
    ("  • Quiet days in Daily Tracker: pull 1 bonus tweet to maintain posting rhythm.", "body"),
    ("  • Replying to a trending topic: grab a relevant Tips/Indirect tweet as quote-tweet.", "body"),
    ("  • NEVER post bonus and scheduled within 2 hours — spreads out reach.", "body"),
]

row = add_row
for text, style in new_section:
    cell = mix_ws.cell(row=row, column=1)
    cell.value = text
    if style == "header":
        cell.font = Font(bold=True, size=13, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="7030A0")
        mix_ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        mix_ws.row_dimensions[row].height = 26
        cell.alignment = Alignment(vertical="center", horizontal="left", indent=1)
    elif style == "subheader":
        cell.font = Font(bold=True, size=11, color="1F4E79")
        mix_ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        cell.alignment = Alignment(vertical="center", horizontal="left", indent=1)
    elif style == "body":
        cell.font = Font(size=10, name="Courier New" if "........" in text else "Calibri")
        mix_ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        cell.alignment = Alignment(vertical="center", horizontal="left", wrap_text=True, indent=2)
    row += 1

# ============================================================
# STEP 4: Add QA checks for new pillars
# ============================================================
qa = wb['QA Check']

# Find the Rules section end (Section C) — look for last PASS/FAIL row with "Rule:" prefix
# We need to extend Section C with new rules
# Find Section C boundaries
rules_end_row = None
for r in range(1, 120):
    v = qa.cell(row=r, column=2).value
    if v and isinstance(v, str) and v.startswith("Rule: Tweets posted"):
        rules_end_row = r
        break

if rules_end_row:
    # Insert 2 new rules right after last existing rule
    # Insert 2 rows
    qa.insert_rows(rules_end_row + 1, 2)

    new_rules = [
        (
            "Rule: Community Question tweets from Personal only",
            "0",
            (
                '=COUNTIFS(\'Daily Tracker\'!G3:G94,"Community Question",\'Daily Tracker\'!K3:K94,"@ScreenifyStudio")+'
                'COUNTIFS(\'Daily Tracker\'!O3:O94,"Community Question",\'Daily Tracker\'!S3:S94,"@ScreenifyStudio")+'
                'COUNTIFS(\'Daily Tracker\'!W3:W94,"Community Question",\'Daily Tracker\'!AA3:AA94,"@ScreenifyStudio")'
            ),
            'Community Questions must be Personal (not from brand account — brand asking questions feels corporate/fake)'
        ),
        (
            "Rule: Indirect Insight tweets from Personal only",
            "0",
            (
                '=COUNTIFS(\'Daily Tracker\'!G3:G94,"Indirect Insight",\'Daily Tracker\'!K3:K94,"@ScreenifyStudio")+'
                'COUNTIFS(\'Daily Tracker\'!O3:O94,"Indirect Insight",\'Daily Tracker\'!S3:S94,"@ScreenifyStudio")+'
                'COUNTIFS(\'Daily Tracker\'!W3:W94,"Indirect Insight",\'Daily Tracker\'!AA3:AA94,"@ScreenifyStudio")'
            ),
            'Indirect Insight = thought leadership → Personal voice only (brand accounts shouldn\'t share opinions)'
        ),
    ]

    for i, (check_name, expected, actual, detail) in enumerate(new_rules):
        r = rules_end_row + 1 + i
        qa.cell(row=r, column=1).value = f"C{5 + i}"
        qa.cell(row=r, column=2).value = check_name
        qa.cell(row=r, column=3).value = int(expected)
        qa.cell(row=r, column=4).value = actual
        qa.cell(row=r, column=5).value = f'=IF(D{r}=C{r},"PASS","FAIL")'
        qa.cell(row=r, column=6).value = f'=IF(D{r}=C{r},"OK",D{r}&" violations: {detail}")'
        for c in range(1, 7):
            qa.cell(row=r, column=c).border = BORDER
            qa.cell(row=r, column=c).font = Font(size=10)
            if c in [1, 3, 4, 5]:
                qa.cell(row=r, column=c).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                qa.cell(row=r, column=c).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        qa.row_dimensions[r].height = 28

wb.save(FILE)

# Print summary
comm_count = sum(1 for t in bonus_tweets if t[0] == "Community Question")
tips_count = sum(1 for t in bonus_tweets if t[0] == "Tips & Craft")
indirect_count = sum(1 for t in bonus_tweets if t[0] == "Indirect Insight")
p0_count = sum(1 for t in bonus_tweets if t[1] == "P0")
p1_count = sum(1 for t in bonus_tweets if t[1] == "P1")
p2_count = sum(1 for t in bonus_tweets if t[1] == "P2")

print(f"Patch v5 applied.")
print(f"- 3 new pillars added to Daily Tracker dropdown (9 total)")
print(f"- 'Bonus Content Pool' sheet created with {len(bonus_tweets)} evergreen tweets:")
print(f"  • Community Question: {comm_count}")
print(f"  • Tips & Craft: {tips_count}")
print(f"  • Indirect Insight: {indirect_count}")
print(f"  • Priority: {p0_count} P0 / {p1_count} P1 / {p2_count} P2")
print(f"- Content Mix Rules updated with v2 ratios + playbooks for 3 new pillars")
print(f"- QA Check: 2 new rules added (Community/Indirect must be Personal)")
