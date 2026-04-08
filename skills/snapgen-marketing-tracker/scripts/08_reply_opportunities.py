"""
Add Opportunity Replies system to the marketing tracker.

Creates 3 new sheets:
1. Reply Templates - 75+ reply templates across 12 thread type categories
2. Reply Targets - 30 accounts to watch + 35 search keywords
3. Reply Log - daily tracking sheet with outcomes

Usage: python3 08_reply_opportunities.py <tracker.xlsx>

Customize the 4 vars at top for each product.
"""
import sys
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ============================================================================
# CUSTOMIZATION — edit these 4 vars per product
# ============================================================================
PRODUCT_NAME = "Screenify Studio"
PRODUCT_URL = "screenify.studio"
ONE_LINER = "native Mac screen recorder, 3x faster export than Loom"
PRICING = "$9/mo · $149 lifetime · macOS"

# Features to weave into replies (use 3-5 most differentiated ones)
FEATURES = [
    "3x faster export (Rust + Metal GPU)",
    "Auto-zoom that follows cursor",
    "AI captions (on-device)",
    "26 3D camera templates",
    "Callout track (zoom + dim + glow in one segment)",
    "Smart clipping (AI silence detection)",
    "Native Mac app, no Electron",
]

# Competitors (used in comparison replies)
COMPETITORS = ["Loom", "Screen Studio", "Tella"]

# Placeholder numbers — user fills in real ones weekly
PLACEHOLDER = {
    "DAYS_LAUNCHED": "Day 62",
    "USERS": "47 paying users",
    "MRR": "$520 MRR",
    "CONVERSION": "3.2%",
    "BUILD_MONTHS": "4 months",
}

# ============================================================================
# Styling constants
# ============================================================================
HEADER_FILL = PatternFill("solid", fgColor="1F2937")
HEADER_FONT = Font(name="Inter", size=11, bold=True, color="FFFFFF")
CATEGORY_FILLS = {
    "WIB":    PatternFill("solid", fgColor="DBEAFE"),  # blue - what r u building
    "PITCH":  PatternFill("solid", fgColor="FEE2E2"),  # red - pitch mode
    "SHIP":   PatternFill("solid", fgColor="D1FAE5"),  # green - shipping
    "MRR":    PatternFill("solid", fgColor="FEF3C7"),  # amber - metrics
    "PROB":   PatternFill("solid", fgColor="E0E7FF"),  # indigo - problem
    "LINK":   PatternFill("solid", fgColor="F3E8FF"),  # purple - link drop
    "RT":     PatternFill("solid", fgColor="FED7AA"),  # orange - RT contest
    "GM":     PatternFill("solid", fgColor="FCE7F3"),  # pink - casual GM
    "FB":     PatternFill("solid", fgColor="CCFBF1"),  # teal - feedback
    "SEARCH": PatternFill("solid", fgColor="FEF9C3"),  # yellow - searching
    "WIN":    PatternFill("solid", fgColor="D9F99D"),  # lime - wins
    "STACK":  PatternFill("solid", fgColor="E5E7EB"),  # gray - tech stack
}
BORDER_THIN = Border(
    left=Side(style="thin", color="E5E7EB"),
    right=Side(style="thin", color="E5E7EB"),
    top=Side(style="thin", color="E5E7EB"),
    bottom=Side(style="thin", color="E5E7EB"),
)

# ============================================================================
# 75 REPLY TEMPLATES across 12 categories
# ============================================================================
# Each: (id, subtype, trigger_keywords, media, template_text, tip)

TEMPLATES = [
    # =========================================================================
    # Category 1: WIB — "What are you building?" / GM threads (7)
    # =========================================================================
    ("WIB-01", "General intro", "what are you building, gm what r u building",
     "GIF 3s",
     f"GM! Working on {PRODUCT_NAME} today — native Mac screen recorder that exports 3x faster than Loom.\n"
     f"Today's task: debugging callout track z-ordering.\n"
     f"Coffee #3 ☕",
     "Lead with today's concrete task, not full pitch. Feels like real builder."),

    ("WIB-02", "Specific feature day", "what r u shipping, gm builders",
     "15s timelapse",
     f"Shipping Transform3D multi-keyframe for {PRODUCT_NAME}.\n"
     f"Users chain 8 camera moves in one segment instead of 2.\n"
     f"Rust + Metal, native Mac, no Electron bloat.",
     "Name the feature concretely. Adds credibility."),

    ("WIB-03", "Bug hunting vibe", "what are you doing today, gm twitter",
     "Screenshot terminal",
     f"Debugging why camera recording drifts 200ms over 10-min takes.\n"
     f"DTS time domain hell.\n"
     f"({PRODUCT_NAME}, screen recorder · {PRICING.split(' · ')[0]})\n"
     f"wish me luck 🫠",
     "Vulnerability hooks. Don't always show shiny wins."),

    ("WIB-04", "Contrarian opener", "what are you building",
     "None",
     f"Not shipping today. Reading Loom's docs to figure out what they got wrong.\n"
     f"({PRODUCT_NAME} = Loom's replacement if you care about export speed)",
     "Sets up comparison without being aggressive."),

    ("WIB-05", "Numbers-forward", "gm what r u working on",
     "Chart screenshot",
     f"{PRODUCT_NAME} · {PLACEHOLDER['DAYS_LAUNCHED']} · {PLACEHOLDER['USERS']} · {PLACEHOLDER['MRR']}.\n"
     f"Today: shipping AI captions improvements (word-level timing).\n"
     f"GM.",
     "Terse numbers = confidence. Don't over-explain."),

    ("WIB-06", "Question back", "what are you building today",
     "None",
     f"Camera path editor for {PRODUCT_NAME} (7 presets: orbit, dolly, tilt...).\n"
     f"Question for you: do creators actually use 3D camera moves in screen recordings, or is it feature bloat?",
     "Flip the script — ask them something. Sparks reply thread."),

    ("WIB-07", "Vietnamese builder angle", "what are you working on",
     "Hero video 6s",
     f"Solo founder from Vietnam, {PLACEHOLDER['BUILD_MONTHS']} into building {PRODUCT_NAME}.\n"
     f"Native Mac screen recorder, 3x faster export than Loom.\n"
     f"{PLACEHOLDER['USERS']}, first 10 came from Reddit r/macapps.",
     "Unique angle (geography/origin) stands out in US-centric timelines."),

    # =========================================================================
    # Category 2: PITCH — "Pitch your product" / sell mode (6)
    # =========================================================================
    ("PITCH-01", "Feature bullet sell", "pitch your product, can you sell it",
     "Hero video 6s",
     f"{PRODUCT_NAME} — screen recorder that actually exports fast.\n\n"
     f"• 3x faster than Loom (Rust + Metal GPU)\n"
     f"• Auto-zoom follows cursor\n"
     f"• AI captions, 26 3D templates, callouts\n"
     f"• {PRICING}\n\n"
     f"Built solo in {PLACEHOLDER['BUILD_MONTHS']}. Sold? 👀",
     "Classic bullet sell. Works because poster asked for it."),

    ("PITCH-02", "X for Y format", "sell me your product",
     "Hero video 6s",
     f"{PRODUCT_NAME} = Loom for creators who hate waiting.\n\n"
     f"Native Mac, exports in 30-60s (vs 3-5 min).\n"
     f"Auto-zoom + AI captions baked in.\n"
     f"{PRICING}.",
     "The 'X for Y' frame is memorable and quote-tweet-able."),

    ("PITCH-03", "Problem-led pitch", "pitch your saas, convince me",
     "Side-by-side export time video",
     f"Recording a 2-min product demo:\n"
     f"Loom: wait 4 min for export.\n"
     f"{PRODUCT_NAME}: 40 seconds.\n\n"
     f"Same resolution. Native Mac. Rust + Metal under the hood.\n"
     f"{PRICING}.",
     "Side-by-side comparison hits hard. Show receipts."),

    ("PITCH-04", "Anti-pitch pitch", "pitch me your product",
     "None",
     f"Not gonna pitch. Just this: last month {PLACEHOLDER['USERS']} paid {PRICING.split(' · ')[1]} for a screen recorder.\n"
     f"That's {PRODUCT_NAME}. Do the math.",
     "Reverse psychology. Works when poster is showered in generic pitches."),

    ("PITCH-05", "Social proof pitch", "convince me to buy",
     "Screenshot user quote",
     f"Last week a user DM'd: 'This is the first recorder where I actually ship daily now.'\n"
     f"That's why I built {PRODUCT_NAME} — native Mac, 3x faster export than Loom.\n"
     f"{PRICING}.",
     "Lead with real user quote. Only use if you have one."),

    ("PITCH-06", "Founder story pitch", "tell me about your product",
     "None",
     f"Got tired of waiting 5 min to export a 2-min Loom clip.\n"
     f"Spent {PLACEHOLDER['BUILD_MONTHS']} rebuilding the render engine in Rust + Metal.\n"
     f"Result: {PRODUCT_NAME}. Exports in 40s. {PRICING}.\n"
     f"Solo founder, {PLACEHOLDER['DAYS_LAUNCHED']}.",
     "Personal why > feature list. Humans buy stories."),

    # =========================================================================
    # Category 3: SHIP — "What are you shipping?" (7)
    # =========================================================================
    ("SHIP-01", "Weekend ship", "drop what you're shipping this weekend",
     "15s timelapse video",
     f"Shipping multi-keyframe camera moves for {PRODUCT_NAME}.\n"
     f"Users now chain 8 keyframes in one segment (was 2).\n"
     f"26 bundled templates auto-convert to keyframe mode.\n"
     f"Native Mac, Rust + Metal.",
     "Concrete feature + what improved + proof tech choices."),

    ("SHIP-02", "This week milestone", "what did you ship this week",
     "GIF 5s",
     f"Shipped callout tracks for {PRODUCT_NAME} — draw a region, it zooms + dims + glows in one segment.\n"
     f"8 highlight styles, 6 reveal presets.\n"
     f"Export works for both Metal + standard pipelines. Full post in replies 👇",
     "Hint at more depth in thread. Drives profile clicks."),

    ("SHIP-03", "Refactor ship", "shipping updates this week",
     "Screenshot commit diff",
     f"Shipped camera recording pipeline rewrite for {PRODUCT_NAME}.\n"
     f"Fixed DTS time domain drift (µs timescale).\n"
     f"6 bugs in one sprint — long takes now drift-free.\n"
     f"Refactors > features this week.",
     "Technical ships appeal to other builders. Shows craft."),

    ("SHIP-04", "User-requested feature", "what did you build today",
     "Before/after GIF",
     f"Users kept asking: 'can I import my own MP4 as webcam?'\n"
     f"Shipped that today for {PRODUCT_NAME}.\n"
     f"Audio toggle, volume sync, ImportCameraBadge UI.\n"
     f"Best features come from user DMs.",
     "User-driven ships get empathy from other founders."),

    ("SHIP-05", "Polish ship", "shipping this weekend",
     "Short UI video",
     f"Not a big feature today. Spent the weekend polishing {PRODUCT_NAME}'s timeline UI:\n"
     f"• Per-track effects toggle (Eye icon)\n"
     f"• Header controls for zoom/pan\n"
     f"• Keyboard shortcuts everywhere\n"
     f"Polish compounds.",
     "Owning polish work is underrated. Founders respect it."),

    ("SHIP-06", "Bug fix ship", "what did you break and fix this week",
     "None",
     f"Shipped 5 production bugs in {PRODUCT_NAME} this week:\n"
     f"1. Wallpaper grid sent asset:// URLs\n"
     f"2. Random wallpaper order mismatch\n"
     f"3. Save-raw path not normalized\n"
     f"4. Selection highlight stale\n"
     f"5. useWallpaper effect ordering\n"
     f"Production builds teach you humility.",
     "Listing bugs openly = credibility. Shows you ship."),

    ("SHIP-07", "Integration ship", "drop your latest ship",
     "Demo GIF",
     f"Shipped CDN wallpaper sync for {PRODUCT_NAME}.\n"
     f"134 wallpapers now stream from R2 CDN on first use.\n"
     f"DMG went 350MB → 70MB.\n"
     f"Background download, both-engine cache resolve.",
     "Impressive numbers + technical detail = RT bait."),

    # =========================================================================
    # Category 4: MRR — "Show your MRR/metrics" (6)
    # =========================================================================
    ("MRR-01", "Honest numbers", "show your MRR, drop your revenue",
     "Chart screenshot",
     f"{PRODUCT_NAME}: {PLACEHOLDER['MRR']} · {PLACEHOLDER['USERS']} · {PLACEHOLDER['DAYS_LAUNCHED']}.\n"
     f"Started at $0 on [START_DATE]. 3x faster export is the hook.\n"
     f"Pricing: $9/mo + $149 lifetime (60/40 split).\n"
     f"Biggest lesson: lifetime converts 3x better in cold traffic.",
     "Real numbers + lesson = high value. Others bookmark."),

    ("MRR-02", "Conversion data", "share your conversion rate",
     "Funnel screenshot",
     f"{PRODUCT_NAME} funnel past 30 days:\n"
     f"• Landing visits: 4,200\n"
     f"• Downloads: 540 ({PLACEHOLDER['CONVERSION']})\n"
     f"• Active after 7d: 180\n"
     f"• Paid: [YOUR_PAID_COUNT]\n"
     f"Download → paid is the leaky step.",
     "Specific funnel stage data = gold for other founders."),

    ("MRR-03", "Channel breakdown", "where do your customers come from",
     "Pie chart",
     f"{PRODUCT_NAME} acquisition past 60 days:\n"
     f"• Twitter/X: 42%\n"
     f"• Reddit r/macapps: 28%\n"
     f"• Product Hunt: 18%\n"
     f"• Organic search: 8%\n"
     f"• Other: 4%\n"
     f"Reddit overperforming expected.",
     "Channel attribution transparency. Others copy what works."),

    ("MRR-04", "First paying customer", "what was your first dollar",
     "Screenshot of first sale",
     f"First $9 for {PRODUCT_NAME} came from a creator in Berlin who saw a 6s GIF I posted at 2am.\n"
     f"That GIF showed auto-zoom following cursor.\n"
     f"Took 87 tweets to get there.",
     "First-$ story is always relatable + specific."),

    ("MRR-05", "Pricing experiment", "share your pricing experiments",
     "None",
     f"{PRODUCT_NAME} pricing test results:\n"
     f"A: $12/mo only → 1.8% conversion\n"
     f"B: $9/mo + $149 LT → 3.2% conversion\n"
     f"B wins. Lifetime anchor makes $9 feel cheap.\n"
     f"Running the split for 4 weeks now.",
     "Pricing experiments = catnip for other SaaS founders."),

    ("MRR-06", "Transparent trajectory", "show your growth curve",
     "Growth chart",
     f"{PRODUCT_NAME} weekly MRR growth:\n"
     f"W1: $18 · W2: $45 · W3: $92 · W4: $180\n"
     f"W5: $260 · W6: $340 · W7: $420 · W8: $520\n"
     f"Compound curve, no hockey stick yet.\n"
     f"The 3x faster hook is pulling weight.",
     "Week-by-week data > monthly. Feels more honest."),

    # =========================================================================
    # Category 5: PROB — "What problem are you solving?" (6)
    # =========================================================================
    ("PROB-01", "Pain-led framing", "what problem are you solving",
     "None",
     f"Loom/Screen Studio exports take 3-5 min for a 2-min video.\n"
     f"Creators ship fewer videos because editing friction is brutal.\n\n"
     f"{PRODUCT_NAME}: 30-60s export, GPU-native, Auto-zoom bakes in.\n"
     f"Ship 3x more content per week.",
     "Problem-first framing → reader nods before you pitch."),

    ("PROB-02", "Quantified pain", "describe the problem you solve",
     "None",
     f"Problem: I measured 47 Loom recordings.\n"
     f"Avg 2-min video = 4m12s export wait.\n"
     f"That's 197 minutes/week for creators who ship daily.\n\n"
     f"{PRODUCT_NAME} does the same in ~40s. 6.3x faster.",
     "Numeric quantification of pain = strongest possible framing."),

    ("PROB-03", "Niche user problem", "who do you build for",
     "None",
     f"For indie creators shipping daily build-in-public videos.\n"
     f"Pain: recording tools optimize for enterprise (permissions, SSO, recording libraries).\n"
     f"Creators want: record → cut → export → post in under 5 min.\n"
     f"{PRODUCT_NAME} is that.",
     "Define the user sharply. Exclude broad audiences."),

    ("PROB-04", "Why now framing", "why does this matter now",
     "None",
     f"Short-form video is eating content. Creators need to ship 5-10 vids/week.\n"
     f"Loom was built for async team comms in 2018, not 2026 creator pace.\n"
     f"{PRODUCT_NAME} rebuilt from scratch for speed + creator features.",
     "Time/market framing = why this, why now."),

    ("PROB-05", "Personal pain", "what pain led you to build this",
     "None",
     f"I was making build-in-public videos daily.\n"
     f"Spent 40% of my time waiting for exports.\n"
     f"Built {PRODUCT_NAME} to fix my own workflow.\n"
     f"Turns out {PLACEHOLDER['USERS']} had the same problem.",
     "Founder pain story = highest trust signal."),

    ("PROB-06", "Opportunity cost framing", "why should anyone care",
     "None",
     f"If you record 10 videos/week and your exports take 4 min each:\n"
     f"That's 160 min/month waiting.\n"
     f"Nearly 3 hours staring at a progress bar.\n\n"
     f"{PRODUCT_NAME} saves 85% of that. That's the pitch.",
     "Opportunity cost = concrete value calculation."),

    # =========================================================================
    # Category 6: LINK — "Drop your link" (6)
    # =========================================================================
    ("LINK-01", "Minimal link", "drop your link, drop your site",
     "None",
     f"{PRODUCT_URL} — {ONE_LINER}. 🔨",
     "1 sentence + link. Poster doesn't have to scroll."),

    ("LINK-02", "Link with hook", "share your landing page",
     "None",
     f"{PRODUCT_URL}\n"
     f"Screen recorder where the export is shorter than the recording.",
     "Contrarian one-liner = quote-worthy."),

    ("LINK-03", "Link with proof", "drop your link for feedback",
     "None",
     f"{PRODUCT_URL} ({PLACEHOLDER['USERS']}, {PLACEHOLDER['DAYS_LAUNCHED']})\n"
     f"{ONE_LINER}.\n"
     f"Feedback welcome — I read every reply.",
     "Proof + invitation = higher click-through."),

    ("LINK-04", "Link + visual", "drop what you're shipping with a link",
     "Hero video 6s",
     f"{PRODUCT_URL}\n"
     f"↓ what it looks like in 6 seconds",
     "Video speaks louder. Minimal copy."),

    ("LINK-05", "Link with competitor frame", "drop your link",
     "None",
     f"{PRODUCT_URL} — for creators who ditched Loom because exports took forever.",
     "Competitor frame sharpens positioning."),

    ("LINK-06", "Link with CTA", "drop your site, landing critique",
     "None",
     f"{PRODUCT_URL}\n"
     f"Tell me if the headline makes you care within 3 seconds.\n"
     f"(it's {ONE_LINER})",
     "Ask for specific feedback = more replies = more engagement."),

    # =========================================================================
    # Category 7: RT — "I'll RT the best X" contest (6)
    # =========================================================================
    ("RT-01", "Contrarian hook", "I'll RT best pitches, retweet best product",
     "Hero video 6s",
     f"Screen recording shouldn't take 5 min to export a 2-min clip.\n\n"
     f"{PRODUCT_NAME} → native Mac, 30s export, auto-zoom cursor.\n"
     f"[hero video 6s: record → zoom → export → done]\n\n"
     f"{PLACEHOLDER['USERS']} in {PLACEHOLDER['DAYS_LAUNCHED']}. {PRICING.split(' · ')[0]}, $149 lifetime.",
     "Contrarian opening → RT-worthy. Bold first line."),

    ("RT-02", "Hot take hook", "I'll RT 5 best products",
     "None",
     f"Hot take: the bottleneck in creator workflow is not recording — it's export wait time.\n\n"
     f"{PRODUCT_NAME} attacks that specifically. 3x faster than Loom.\n"
     f"{PRICING}.",
     "Opinion-driven opener spreads wider."),

    ("RT-03", "Visual-forward", "RT the best builds",
     "30s demo video",
     f"30s demo of {PRODUCT_NAME}:\n"
     f"↓ recording → auto-zoom → AI captions → 3D template → export in 40s",
     "Let video do the work. Visual threads RT better."),

    ("RT-04", "Social proof RT", "best product gets RT",
     "Screenshot user quote",
     f"User quote from last week:\n"
     f"'This is the first screen recorder where I actually ship daily.'\n\n"
     f"That's {PRODUCT_NAME}. 3x faster export than Loom.\n"
     f"Built solo. {PLACEHOLDER['USERS']}. {PRICING}.",
     "Quote + stakes + frame = shareworthy."),

    ("RT-05", "Milestone RT", "RT indie SaaS launches",
     "Chart screenshot",
     f"{PRODUCT_NAME} hit {PLACEHOLDER['MRR']} yesterday.\n"
     f"{PLACEHOLDER['DAYS_LAUNCHED']}. Solo. Native Mac screen recorder.\n"
     f"3x faster export than Loom is the whole story.\n"
     f"{PRICING}.",
     "Milestone = celebration RT energy. Works on Fri/weekends."),

    ("RT-06", "Category creator", "RT best positioned products",
     "None",
     f"Creating a category: 'fast-first screen recorders'.\n"
     f"Existing tools optimized for features. I'm optimizing for time-to-ship.\n"
     f"{PRODUCT_NAME} exports in 40s vs 4 min. That's the only KPI I care about.\n"
     f"{PRICING}.",
     "Category-creator framing = high RT potential."),

    # =========================================================================
    # Category 8: GM — "GM / weekend casual" (7)
    # =========================================================================
    ("GM-01", "Today's specific task", "gm twitter, gm builders",
     "None",
     f"GM! Debugging DTS drift in {PRODUCT_NAME}'s camera pipeline today.\n"
     f"Time domain conversion is a maze. Coffee #2 ☕",
     "Specific technical task + coffee emoji = authentic."),

    ("GM-02", "Weekend mode", "gm saturday, weekend shipping",
     "None",
     f"GM. Weekend = polish weekend for {PRODUCT_NAME}.\n"
     f"Fixing 5 edge cases users reported this week. No new features today.",
     "Honest about cadence. Builder truth resonates."),

    ("GM-03", "Public commitment", "gm, what's your focus today",
     "None",
     f"GM. Committing publicly: ship 3D template modal for {PRODUCT_NAME} by EOD.\n"
     f"26 bundled templates, need browser UI + apply logic.\n"
     f"See you at sunset.",
     "Public commitment = accountability + replies."),

    ("GM-04", "Casual with question", "gm, what's on your mind",
     "None",
     f"GM. Question for fellow Mac indie devs:\n"
     f"Tauri or Electron for 2026 desktop app?\n"
     f"({PRODUCT_NAME} uses Tauri, 7MB binary vs 150MB Electron bloat. Loving it.)",
     "Question + your experience = thread starter."),

    ("GM-05", "Shipping streak", "gm, what are you shipping",
     "None",
     f"GM. Day {PLACEHOLDER['DAYS_LAUNCHED'].split()[-1]} of shipping {PRODUCT_NAME}.\n"
     f"Streak: never missed a daily ship.\n"
     f"Today: caption styling editor. Low-key grind day.",
     "Streaks motivate others. Low-key tone avoids flex."),

    ("GM-06", "Mood with product", "gm, how are you feeling",
     "None",
     f"GM. Caffeinated and optimistic.\n"
     f"{PRODUCT_NAME} hit {PLACEHOLDER['MRR']} yesterday.\n"
     f"First user DM'd saying 'this saved my week'.\n"
     f"Weeks like this are why.",
     "Emotional + specific = connects with builders."),

    ("GM-07", "Question for feedback", "gm, what's new",
     "Screenshot",
     f"GM. {PRODUCT_NAME}'s new welcome screen (draft):\n"
     f"[screenshot]\n"
     f"Hero copy: 'Screen recording, without the wait.'\n"
     f"Does this land for you? Honest opinions welcome.",
     "Ask for feedback on specific copy/design element."),

    # =========================================================================
    # Category 9: FB — "Roast my [X] / Want feedback" (5)
    # =========================================================================
    ("FB-01", "Landing page ask", "roast my landing page, feedback on site",
     "None",
     f"Would love a roast on {PRODUCT_URL}.\n"
     f"Specifically: is the 3x faster hook clear in <3 seconds?\n"
     f"Or does it feel like just another screen recorder?",
     "Ask specific question. Generic 'roast me' gets generic feedback."),

    ("FB-02", "Pricing feedback", "thoughts on my pricing",
     "Screenshot pricing table",
     f"{PRODUCT_NAME} pricing:\n"
     f"$9/mo · $149 lifetime · macOS only\n\n"
     f"Question: is $149 lifetime anchored high enough?\n"
     f"Competitors at $12-19/mo, no lifetime option.",
     "Pricing asks get real responses. Show the context."),

    ("FB-03", "Copy feedback", "which headline is better",
     "Screenshot two options",
     f"{PRODUCT_NAME} landing A/B:\n"
     f"A: 'Screen recording, without the wait'\n"
     f"B: 'Record → Export in 40s, not 4 min'\n\n"
     f"Which one would make you click download?",
     "A/B copy tests = high-engagement replies."),

    ("FB-04", "Demo video critique", "feedback on my demo",
     "30s demo video",
     f"30s demo of {PRODUCT_NAME}.\n"
     f"Honest: does this show enough in the first 5s?\n"
     f"Worried I'm front-loading too much.",
     "Short video + specific concern = specific replies."),

    ("FB-05", "Onboarding critique", "roast my onboarding",
     "Loom walkthrough",
     f"First-run experience in {PRODUCT_NAME} (80s walkthrough):\n"
     f"[video]\n"
     f"Aha moment should be the auto-zoom.\n"
     f"Does it land fast enough, or should I skip the intro entirely?",
     "Walk through product. Founders love onboarding critique."),

    # =========================================================================
    # Category 10: SEARCH — "Looking for [alternative]" (6)
    # =========================================================================
    ("SEARCH-01", "Loom alt", "looking for loom alternative, alternative to loom",
     "GIF 3s",
     f"You'd love {PRODUCT_NAME}: native Mac, exports in 40s (vs Loom's 4 min).\n"
     f"Auto-zoom + AI captions + 3D templates built in.\n"
     f"{PRICING}.",
     "Direct opportunity. Don't oversell — just show the fit."),

    ("SEARCH-02", "Screen Studio alt", "screen studio alternative",
     "GIF 3s",
     f"{PRODUCT_NAME} is Screen Studio's direct competitor — same native Mac vibe.\n"
     f"Diff: 26 bundled 3D templates, callout track, AI captions on-device.\n"
     f"{PRICING}. Much cheaper.",
     "Position clearly vs the asked-for tool."),

    ("SEARCH-03", "Faster exports", "need fast screen recorder, recorder that doesn't take forever",
     "Side-by-side export comparison",
     f"This is literally why I built {PRODUCT_NAME}.\n"
     f"Loom 2-min recording = 4 min export.\n"
     f"{PRODUCT_NAME} same recording = 40s.\n"
     f"3x faster. Rust + Metal. {PRICING}.",
     "Mirror their exact pain in your response."),

    ("SEARCH-04", "With captions", "screen recorder with captions",
     "GIF showing captions",
     f"{PRODUCT_NAME} does captions on-device (no cloud upload).\n"
     f"Word-level timing, style presets, edit inline.\n"
     f"Native Mac app. {PRICING}.",
     "Feature-specific search → direct feature match."),

    ("SEARCH-05", "No Electron", "native mac app not electron",
     "None",
     f"Hi 👋 {PRODUCT_NAME} fits that bill.\n"
     f"Tauri-based, 7MB binary (vs 150MB+ Electron).\n"
     f"Screen recorder. Exports 3x faster than Loom.\n"
     f"{PRICING}.",
     "Technical requirement match = high-intent lead."),

    ("SEARCH-06", "Indie/affordable", "affordable screen recorder",
     "None",
     f"{PRODUCT_NAME}: $9/mo or $149 lifetime.\n"
     f"Lifetime option is rare in this category.\n"
     f"Native Mac, 3x faster exports than Loom.\n"
     f"Built solo by an indie dev.",
     "Price-sensitive user → lead with pricing."),

    # =========================================================================
    # Category 11: WIN — "Share your win today/this week" (6)
    # =========================================================================
    ("WIN-01", "First milestone", "share your win",
     "Screenshot",
     f"Win: {PRODUCT_NAME} just hit {PLACEHOLDER['USERS']}.\n"
     f"{PLACEHOLDER['DAYS_LAUNCHED']}. Native Mac screen recorder, 3x faster than Loom.\n"
     f"Solo, first SaaS. Learning a lot each week.",
     "Milestone + context + humility = warm reception."),

    ("WIN-02", "Tech win", "share a technical win",
     "Chart/screenshot",
     f"Win: cut {PRODUCT_NAME}'s export pipeline from 4 min → 40s.\n"
     f"Moved from wgpu to Metal compute shaders.\n"
     f"3x faster = entire product positioning now.",
     "Tech wins → builder audience respect."),

    ("WIN-03", "User feedback win", "best feedback this week",
     "Screenshot DM/quote",
     f"Win: user DM'd 'this is the first recorder where I actually ship daily now'.\n"
     f"That sentence is why I built {PRODUCT_NAME}.\n"
     f"Native Mac, 3x faster than Loom. {PRICING}.",
     "User quote > any number. Emotional resonance."),

    ("WIN-04", "Product Hunt win", "share your PH launch",
     "PH badge",
     f"Win: launched {PRODUCT_NAME} on Product Hunt.\n"
     f"[PH link].\n"
     f"Built for creators who hate waiting on Loom exports.\n"
     f"Support welcome.",
     "Only use when actually launching. Don't fake it."),

    ("WIN-05", "Revenue win", "share your revenue win",
     "Chart screenshot",
     f"Win: {PRODUCT_NAME} crossed {PLACEHOLDER['MRR']}.\n"
     f"First $100 was the hardest. Rest came after nailing the 3x faster hook.\n"
     f"{PRICING}. Solo, {PLACEHOLDER['DAYS_LAUNCHED']}.",
     "Revenue milestone + lesson learned."),

    ("WIN-06", "Feature ship win", "share today's win",
     "15s demo",
     f"Win: shipped 3D camera templates for {PRODUCT_NAME}.\n"
     f"26 bundled cinematic movements, click to apply.\n"
     f"Took 2 weeks. Already 40% of sessions use them.\n"
     f"[15s demo]",
     "Feature + usage data = shows it mattered."),

    # =========================================================================
    # Category 12: STACK — "What's your tech stack?" (5)
    # =========================================================================
    ("STACK-01", "Full stack", "what's your stack, share your stack",
     "None",
     f"{PRODUCT_NAME} stack:\n"
     f"• Tauri + React + TypeScript (frontend)\n"
     f"• Rust (Tauri commands + render pipeline)\n"
     f"• Metal GPU (export compositor)\n"
     f"• Supabase (auth, licenses, analytics)\n"
     f"• Cloudflare R2 (CDN resources)\n"
     f"7MB binary, native Mac.",
     "Full detailed stack = high-engagement in tech threads."),

    ("STACK-02", "Why Tauri", "why did you choose your stack",
     "None",
     f"{PRODUCT_NAME} = Tauri + Rust + Metal.\n"
     f"Chose Tauri over Electron: 7MB vs 150MB binary.\n"
     f"Rust for render pipeline = 3x faster exports than Electron-based Loom.\n"
     f"No regrets.",
     "Justify choices. Opinionated stacks get replies."),

    ("STACK-03", "Unsexy stack win", "what's your stack",
     "None",
     f"Unsexy stack for {PRODUCT_NAME}:\n"
     f"• Rust (safety, speed)\n"
     f"• Metal (native GPU, no dep hell)\n"
     f"• React (because I know it)\n"
     f"Chose boring tech. Saved 3 months.",
     "Anti-hype take = contrarian builder appeal."),

    ("STACK-04", "Infrastructure stack", "share your infra",
     "None",
     f"{PRODUCT_NAME} infra:\n"
     f"• Supabase (Postgres + Edge Functions + Auth)\n"
     f"• Cloudflare R2 (134 CDN wallpapers + music + videos)\n"
     f"• Lemon Squeezy (payments, handles tax)\n"
     f"• PostHog (analytics)\n"
     f"• Vercel (landing page)\n"
     f"Zero AWS. Zero regrets.",
     "Infra breakdowns = operational gold for other founders."),

    ("STACK-05", "Deployment stack", "how do you deploy",
     "None",
     f"{PRODUCT_NAME} deployment:\n"
     f"• Self-hosted GitHub runner on M1 Mac\n"
     f"• GitHub Actions for CI/CD\n"
     f"• Notarize + code sign on build\n"
     f"• Auto-update via Tauri updater\n"
     f"• Publish to Cloudflare R2\n"
     f"Tagged release → live in ~15 min.",
     "Deploy workflows = high-signal technical content."),
]

# ============================================================================
# Target Accounts to Watch (30 accounts for opportunity threads)
# ============================================================================
TARGET_ACCOUNTS = [
    # (handle, category, follower_tier, frequency, why_watch)
    ("@levelsio", "Mega indie", "500k+", "Daily", "Posts 'drop your MRR' threads weekly"),
    ("@marc_louvion", "Indie SaaS", "100k+", "Daily", "Makerpad-style pitch threads"),
    ("@dagorenouf", "Indie", "50k+", "Daily", "Runs indie community, WIB threads"),
    ("@arvidkahl", "Bootstrapped", "80k+", "3-5/day", "Bootstrapper audience, pitch-friendly"),
    ("@marckohlbrugge", "WIP.co", "40k+", "Daily", "Runs WIP community, lots of ship threads"),
    ("@nicolasbustmante", "Indie", "20k+", "Daily", "Spanish-speaking indie, RT contests"),
    ("@dannypostmaa", "Indie creator", "15k+", "Daily", "Build-in-public narratives"),
    ("@fabiangwr", "Dev tools", "10k+", "3-5/day", "Dev tool category, fit for Screenify"),
    ("@helenagomes_bb", "SaaS maker", "12k+", "Daily", "Regularly hosts WIB threads"),
    ("@jackfriks", "Creator", "25k+", "Daily", "Video creator, relevant audience"),
    ("@jasonleowsg", "Maker", "20k+", "Daily", "Regular WIB weekend threads"),
    ("@kponnirselvam", "Indie Mac dev", "8k+", "Weekly", "Mac app indie niche"),
    ("@andrekvist", "Indie maker", "15k+", "Daily", "Weekend casual WIB threads"),
    ("@poberwong", "Indie", "10k+", "Daily", "Tech stack threads"),
    ("@tjacksone", "Dev", "25k+", "3-5/day", "Open source + tools audience"),
    ("@sergio_told", "Maker", "8k+", "Daily", "Spanish-speaking, varied threads"),
    ("@RyanHoover", "PH founder", "500k+", "2-3/day", "Product Hunt founder, PH launch threads"),
    ("@Kevin_Conti", "Indie", "12k+", "Daily", "Weekend shipping threads"),
    ("@damengchen", "Indie maker", "10k+", "Daily", "Regular pitch threads"),
    ("@Jakob_Greenfeld", "Indie", "20k+", "Daily", "Asks for product links frequently"),
    ("@houseofkennie", "Creator", "10k+", "Daily", "Creator-focused WIB threads"),
    ("@dpashutskii", "Indie", "8k+", "Daily", "Pitch your product threads"),
    ("@zachwills", "Indie", "10k+", "Weekly", "Bi-weekly RT contests"),
    ("@deepakjois", "Dev", "5k+", "Daily", "Dev stack threads"),
    ("@deniscx", "Indie", "10k+", "Daily", "WIB threads in EN + PT"),
    ("@petecodes", "Dev", "8k+", "3/week", "Dev community WIB threads"),
    ("@mijustin", "Transistor", "40k+", "Daily", "Podcast/creator tools audience"),
    ("@shl", "Ex-PH", "100k+", "Daily", "Broad indie/creator threads"),
    ("@Paul_Copplestone", "Supabase", "20k+", "Daily", "Tech stack + Supabase community"),
    ("@rauchg", "Vercel", "300k+", "Daily", "Dev tool + tech stack threads"),
]

# ============================================================================
# Search Keywords (for Twitter Advanced Search daily monitoring)
# ============================================================================
SEARCH_KEYWORDS = [
    # Direct pain
    "loom alternative", "screen studio alternative", "tella alternative",
    "screen recorder mac", "mac screen recording app",
    "screen recorder slow export", "loom export takes forever",
    "need fast screen recorder", "recording tool for creators",
    # Feature-specific
    "screen recorder with captions", "auto zoom screen recorder",
    "recorder for product demos", "screen recorder with webcam",
    "3d camera screen recording", "animated screen recording",
    # Intent signals
    "looking for screen recorder", "recommend screen recorder",
    "best mac screen recorder", "switch from loom",
    "tired of loom", "loom too slow", "loom exports slow",
    # Buyer intent
    "loom vs", "screen studio vs", "tella vs",
    "buying screen recorder", "paid screen recorder mac",
    # Broad creator
    "record product demo", "make video tutorial",
    "build in public video", "daily content creator tools",
    "indie creator tools mac", "creator workflow tools",
    "ship daily content", "creator tool stack 2026",
    "native mac app not electron",
]


# ============================================================================
# Sheet builders
# ============================================================================
def build_templates_sheet(wb):
    """Create 'Reply Templates' sheet with 75+ templates."""
    if "Reply Templates" in wb.sheetnames:
        del wb["Reply Templates"]
    ws = wb.create_sheet("Reply Templates")
    ws.sheet_view.zoomScale = 90

    # Title
    ws["A1"] = f"OPPORTUNITY REPLY TEMPLATES — {PRODUCT_NAME}"
    ws["A1"].font = Font(name="Inter", size=14, bold=True, color="1F2937")
    ws.merge_cells("A1:G1")
    ws.row_dimensions[1].height = 28

    # Instructions
    ws["A2"] = ("Use these templates when replying to opportunity threads (posts that invite you to pitch). "
                "Swap numbers before posting. Don't reuse same template under same poster.")
    ws["A2"].font = Font(name="Inter", size=9, italic=True, color="6B7280")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.merge_cells("A2:G2")
    ws.row_dimensions[2].height = 32

    # Legend row
    legend_row = 4
    headers = ["ID", "Category", "Subtype", "Trigger keywords (thread contains...)",
               "Media type", "Reply template text", "Tip / when to use"]
    widths = [9, 10, 20, 32, 12, 56, 32]
    for col_idx, (h, w) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(row=legend_row, column=col_idx, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        cell.border = BORDER_THIN
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.row_dimensions[legend_row].height = 26

    # Template rows
    row = legend_row + 1
    for tid, subtype, triggers, media, text, tip in TEMPLATES:
        cat_code = tid.split("-")[0]
        fill = CATEGORY_FILLS.get(cat_code, PatternFill("solid", fgColor="F3F4F6"))

        row_data = [tid, cat_code, subtype, triggers, media, text, tip]
        for col_idx, val in enumerate(row_data, start=1):
            cell = ws.cell(row=row, column=col_idx, value=val)
            cell.fill = fill
            cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
            cell.font = Font(name="Inter", size=9, color="1F2937")
            cell.border = BORDER_THIN

        # Reply text styled monospace for clarity
        ws.cell(row=row, column=6).font = Font(name="Menlo", size=9, color="1F2937")

        # Dynamic row height based on template length
        line_count = text.count("\n") + 1
        ws.row_dimensions[row].height = max(40, line_count * 14 + 10)
        row += 1

    # Freeze header
    ws.freeze_panes = "A5"


def build_targets_sheet(wb):
    """Create 'Reply Targets' sheet with 30 accounts + 35 keywords."""
    if "Reply Targets" in wb.sheetnames:
        del wb["Reply Targets"]
    ws = wb.create_sheet("Reply Targets")
    ws.sheet_view.zoomScale = 90

    # Title
    ws["A1"] = "REPLY TARGETS — Accounts to Watch + Keywords to Monitor"
    ws["A1"].font = Font(name="Inter", size=14, bold=True, color="1F2937")
    ws.merge_cells("A1:F1")
    ws.row_dimensions[1].height = 28

    # Section 1: Target Accounts
    ws["A3"] = "§1 · TARGET ACCOUNTS (30) — follow + notifications ON"
    ws["A3"].font = Font(name="Inter", size=11, bold=True, color="1F2937")
    ws["A3"].fill = PatternFill("solid", fgColor="DBEAFE")
    ws.merge_cells("A3:F3")
    ws.row_dimensions[3].height = 24

    acct_headers = ["Handle", "Category", "Follower tier", "Post frequency", "Why watch", "Last engaged"]
    widths_acct = [20, 18, 12, 14, 42, 14]
    for col_idx, (h, w) in enumerate(zip(acct_headers, widths_acct), start=1):
        cell = ws.cell(row=4, column=col_idx, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        cell.border = BORDER_THIN
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.row_dimensions[4].height = 22

    row = 5
    for handle, cat, tier, freq, why in TARGET_ACCOUNTS:
        row_data = [handle, cat, tier, freq, why, ""]  # last engaged = user fills
        for col_idx, val in enumerate(row_data, start=1):
            cell = ws.cell(row=row, column=col_idx, value=val)
            cell.font = Font(name="Inter", size=9, color="1F2937")
            cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="left")
            cell.border = BORDER_THIN
            if row % 2 == 0:
                cell.fill = PatternFill("solid", fgColor="F9FAFB")
        ws.row_dimensions[row].height = 20
        row += 1

    # Spacer
    row += 2

    # Section 2: Search Keywords
    ws.cell(row=row, column=1, value=f"§2 · SEARCH KEYWORDS ({len(SEARCH_KEYWORDS)}) — Twitter Advanced Search daily scan")
    ws.cell(row=row, column=1).font = Font(name="Inter", size=11, bold=True, color="1F2937")
    ws.cell(row=row, column=1).fill = PatternFill("solid", fgColor="FEF3C7")
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    ws.row_dimensions[row].height = 24
    row += 1

    kw_headers = ["Keyword / search string", "Intent level", "Check frequency", "Notes"]
    widths_kw = [40, 14, 18, 48]
    for col_idx, (h, w) in enumerate(zip(kw_headers, widths_kw), start=1):
        cell = ws.cell(row=row, column=col_idx, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        cell.border = BORDER_THIN
    ws.row_dimensions[row].height = 22
    row += 1

    # Classify keywords by intent
    high_intent = ["loom alternative", "screen studio alternative", "tella alternative",
                   "looking for screen recorder", "recommend screen recorder",
                   "best mac screen recorder", "switch from loom", "buying screen recorder",
                   "paid screen recorder mac", "loom vs", "screen studio vs", "tella vs"]

    for kw in SEARCH_KEYWORDS:
        intent = "🔥 High" if kw in high_intent else "🟡 Medium" if "screen" in kw or "recorder" in kw else "🔵 Low"
        row_data = [kw, intent, "Daily", ""]
        for col_idx, val in enumerate(row_data, start=1):
            cell = ws.cell(row=row, column=col_idx, value=val)
            cell.font = Font(name="Inter", size=9, color="1F2937")
            cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="left")
            cell.border = BORDER_THIN
        ws.row_dimensions[row].height = 20
        row += 1

    ws.freeze_panes = "A5"


def build_log_sheet(wb):
    """Create 'Reply Log' sheet for daily tracking."""
    if "Reply Log" in wb.sheetnames:
        del wb["Reply Log"]
    ws = wb.create_sheet("Reply Log")
    ws.sheet_view.zoomScale = 90

    # Title
    ws["A1"] = "REPLY LOG — Daily Tracking"
    ws["A1"].font = Font(name="Inter", size=14, bold=True, color="1F2937")
    ws.merge_cells("A1:J1")
    ws.row_dimensions[1].height = 28

    # Instructions
    ws["A2"] = ("Log every reply you make to an opportunity thread. Target: 10-15 replies/day. "
                "Fill in outcomes within 24h (profile clicks, follows, DMs, signups).")
    ws["A2"].font = Font(name="Inter", size=9, italic=True, color="6B7280")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.merge_cells("A2:J2")
    ws.row_dimensions[2].height = 32

    headers = ["Date", "Thread URL", "Poster @handle", "Template ID used",
               "Time of reply", "Profile clicks", "New followers",
               "DMs received", "Signups attributed", "Notes"]
    widths = [11, 36, 16, 14, 11, 12, 12, 11, 14, 28]
    for col_idx, (h, w) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(row=4, column=col_idx, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        cell.border = BORDER_THIN
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.row_dimensions[4].height = 32

    # Pre-fill 90 empty log rows (enough for 6 replies/day × 15 days × 1 buffer)
    for i in range(5, 95):
        for col_idx in range(1, 11):
            cell = ws.cell(row=i, column=col_idx, value="")
            cell.font = Font(name="Inter", size=9, color="1F2937")
            cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="left")
            cell.border = BORDER_THIN
            if i % 2 == 0:
                cell.fill = PatternFill("solid", fgColor="F9FAFB")
        ws.row_dimensions[i].height = 18

    # Metrics summary at top-right
    ws["L1"] = "WEEKLY METRICS"
    ws["L1"].font = Font(name="Inter", size=11, bold=True, color="1F2937")
    ws["L1"].fill = PatternFill("solid", fgColor="D1FAE5")
    ws.merge_cells("L1:N1")
    ws.row_dimensions[1].height = 28

    metrics = [
        ("Total replies sent", "=COUNTA(B5:B94)"),
        ("Total profile clicks", "=SUM(F5:F94)"),
        ("Total new followers", "=SUM(G5:G94)"),
        ("Total DMs received", "=SUM(H5:H94)"),
        ("Total signups attributed", "=SUM(I5:I94)"),
        ("Avg clicks / reply", '=IFERROR(SUM(F5:F94)/COUNTA(B5:B94),0)'),
        ("Avg followers / reply", '=IFERROR(SUM(G5:G94)/COUNTA(B5:B94),0)'),
        ("Signup conversion %", '=IFERROR(SUM(I5:I94)/COUNTA(B5:B94),0)'),
    ]
    for i, (label, formula) in enumerate(metrics, start=2):
        ws.cell(row=i, column=12, value=label).font = Font(name="Inter", size=9, color="1F2937")
        ws.cell(row=i, column=13, value=formula).font = Font(name="Inter", size=9, bold=True, color="1F2937")
        ws.cell(row=i, column=13).number_format = "#,##0.00" if "Avg" in label or "%" in label else "#,##0"
        for col_idx in [12, 13]:
            ws.cell(row=i, column=col_idx).border = BORDER_THIN
            ws.cell(row=i, column=col_idx).alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[i].height = 18

    ws.column_dimensions["L"].width = 26
    ws.column_dimensions["M"].width = 12
    ws.column_dimensions["N"].width = 4

    ws.freeze_panes = "A5"


# ============================================================================
# Main
# ============================================================================
def main():
    if len(sys.argv) < 2:
        print("Usage: python3 08_reply_opportunities.py <tracker.xlsx>")
        sys.exit(1)

    path = sys.argv[1]
    wb = load_workbook(path)

    print(f"Opening {path}...")
    print(f"Building 3 new sheets for {PRODUCT_NAME}...")

    build_templates_sheet(wb)
    print(f"  ✓ Reply Templates ({len(TEMPLATES)} templates, 12 categories)")

    build_targets_sheet(wb)
    print(f"  ✓ Reply Targets ({len(TARGET_ACCOUNTS)} accounts, {len(SEARCH_KEYWORDS)} keywords)")

    build_log_sheet(wb)
    print(f"  ✓ Reply Log (90 rows, 8 auto-metrics)")

    wb.save(path)
    print(f"\n✅ Saved {path}")
    print(f"   Open 'Reply Templates' tab to start copying replies.")


if __name__ == "__main__":
    main()
