"""Fill Week 2-12 in Daily Tracker with example content."""
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from datetime import datetime, timedelta

FILE = '/sessions/gracious-jolly-dijkstra/mnt/Screenify Studio Cowork/Screenify-90-Day-Tracker.xlsx'
wb = load_workbook(FILE)
ws = wb['Daily Tracker']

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

# All weeks 2-12, Mon-Fri only (5 days × 3 tweets)
# Format: week_num: {day_of_week_0_to_4: [(text, pillar, channel), ...]}
weeks = {
# =================== WEEK 2: Beta Foundation — Feedback ===================
2: {
    0: [  # Mon Apr 13
        ('Day 8/90. First 10 beta testers onboarded this weekend.\n\nAlready shipped 2 fixes from their feedback.\n\nMoving fast feels good.', 'Build-in-Public', 'Twitter'),
        ('Beta feedback #1: "Export takes too long."\n\nShipped Metal GPU fix same day.\n\n5min 4K export: 3m → 90s.\n\n[demo]', 'Feature Showcase', 'Twitter + Threads'),
        ('Real talk: every beta tester found a bug I missed.\n\nSolo testing is a lie.\n\nHumbling week ahead.', 'Behind-the-Scenes', 'Twitter'),
    ],
    1: [  # Tue
        ('How to script a 60-second demo video:\n\n1. Hook (3s) — one question\n2. Problem (10s) — show pain\n3. Solution (30s) — show outcome\n4. Proof (12s) — numbers\n5. CTA (5s) — one action\n\nSave this.', 'Tutorial', 'Twitter + LinkedIn'),
        ('Smart Auto-Zoom now supports custom zoom levels.\n\nBeta user request → shipped in 4h.\n\n[demo]', 'Feature Showcase', 'Twitter'),
        ('Shipped feature request from @betauser in 4 hours.\n\nHe said: "Fastest turnaround I\'ve ever seen from a tool."\n\nThat\'s the advantage of being solo.', 'Customer Stories', 'Twitter + Threads'),
    ],
    2: [  # Wed
        ('Loom is built for async messaging.\nScreenify is built for polished demos.\n\nDifferent tools. Different jobs.\n\nHere\'s when to use which: 🧵', 'Competitor Comparison', 'Twitter + LinkedIn'),
        ('Recording a YouTube tutorial? Here\'s my Screenify preset:\n\n• Resolution: 1920x1080\n• FPS: 60\n• Camera: top-right, 20%\n• Auto-zoom: ON\n\n[settings screenshot]', 'Tutorial', 'Twitter'),
        ('Spent 2h making a demo video.\nRealized the voiceover was muffled.\nRe-recorded. Got it right.\n\nQuality takes iteration.', 'Behind-the-Scenes', 'Twitter'),
    ],
    3: [  # Thu
        ('Week 2 numbers:\n\n→ 10 beta testers\n→ 87 Twitter followers (+57)\n→ 62 waitlist\n→ 6 features shipped\n\nWhat worked: daily building.\nWhat didn\'t: my sleep schedule.', 'Build-in-Public', 'Twitter + Threads'),
        ('3D camera templates — 30 options, 1 click.\n\nSame boring recording → cinematic masterpiece.\n\n[before/after video]', 'Feature Showcase', 'Twitter + Threads'),
        ('5 things that ruin a screen recording:\n\n1/ Mouse jitter\n2/ Long intros\n3/ Bad audio\n4/ Too many clicks\n5/ No emphasis\n\nFix 1: slow mouse acceleration. Thread below.', 'Tutorial', 'Twitter'),
    ],
    4: [  # Fri
        ('Callout track: 8 highlight styles, 6 reveal presets, glow + border in one segment.\n\nNo After Effects needed.\n\n[demo]', 'Feature Showcase', 'Twitter'),
        ('Beta tester quote:\n\n"I used to spend 2 hours editing a 5-min demo. Now it\'s 20 minutes."\n\n— Sarah, creator on YouTube\n\nScreenify saves real time.', 'Customer Stories', 'Twitter + Threads'),
        ('End of Week 2.\n\nShipped: 6 fixes, 2 new features\nLearned: users want speed, not more options\nNext: rewrite landing, add Loom comparison\n\nMomentum building.', 'Build-in-Public', 'Twitter + LinkedIn'),
    ],
},
# =================== WEEK 3: Landing Surgery + SEO Seeds ===================
3: {
    0: [
        ('Day 15/90. Landing page got 200 visitors, 0 signups last week.\n\nDiagnosis: hero doesn\'t say what we actually do.\n\nRewriting this week.', 'Build-in-Public', 'Twitter'),
        ('Here\'s how Screenify differs from Screen.Studio, Loom, and Tella in one table:\n\n[comparison matrix]\n\nHonest positioning > hype.', 'Competitor Comparison', 'Twitter + LinkedIn'),
        ('Rewrote landing hero 7 times today.\n\nFinal version is 12 words.\n\nFewer words, more impact.', 'Behind-the-Scenes', 'Twitter'),
    ],
    1: [
        ('Published: "How to make screen recordings that don\'t suck" (SEO post #1)\n\nTarget keyword: "screen recording tips"\n\nLet\'s see if Google likes it. 6 weeks of patience.', 'Build-in-Public', 'Twitter + LinkedIn'),
        ('Before/after landing hero:\n\nBefore: "The all-in-one screen recording platform"\nAfter: "Just record. AI does the rest."\n\n10x clearer.', 'Behind-the-Scenes', 'Twitter + Threads'),
        ('Recording a demo for your SaaS landing? Format:\n\n0-3s: show the problem\n3-15s: show the transformation\n15-30s: highlight 3 features\n30-45s: CTA\n\nTime = attention. Respect it.', 'Tutorial', 'Twitter'),
    ],
    2: [
        ('Screenify feature Loom doesn\'t have: 3D cinematic camera movements.\n\n[demo showing push-in, orbit, crane shots]\n\nYour demos shouldn\'t look like everyone else\'s.', 'Competitor Comparison', 'Twitter + Threads'),
        ('AI captions running on-device.\n\nYour voice → transcription in 50+ languages.\n\n100% local. 99% accurate.\n\n[demo]', 'Feature Showcase', 'Twitter'),
        ('How to A/B test your landing page without tools:\n\n1. Take 5 screenshots from your hero\n2. Ask 5 people "what does this do?"\n3. Count correct answers\n4. Iterate until 5/5 get it\n\nThat\'s your validation.', 'Tutorial', 'Twitter + LinkedIn'),
    ],
    3: [
        ('Week 3 numbers:\n\n→ 15 beta testers\n→ 143 followers (+56)\n→ 118 waitlist\n→ 2 SEO posts live\n\nLanding conversion: 0.8% → 2.1% (hero rewrite worked)\n\nSmall wins compound.', 'Build-in-Public', 'Twitter + Threads'),
        ('Published: "Screenify vs Screen.Studio vs Loom — honest comparison" (SEO post #2)\n\nI included cases where competitors win.\n\nHonesty > hype. We\'ll see how it ranks.', 'Build-in-Public', 'Twitter + LinkedIn'),
        ('Auto-zoom that follows your clicks automatically.\n\nNo keyframes. No manual work.\n\n[demo]', 'Feature Showcase', 'Twitter'),
    ],
    4: [
        ('Metal export shipped: 2x faster than standard.\n\n5-min 4K video: 3min → 90s\n\n[side-by-side timer]', 'Feature Showcase', 'Twitter + Threads'),
        ('Beta user shipped 3 product demos this week using Screenify.\n\nHe said: "I made more video in 1 week than last 2 months combined."\n\n[his video]', 'Customer Stories', 'Twitter'),
        ('End Week 3.\n\nShipped: new hero, 2 SEO posts, comparison table\nLearned: users understand us better now\nNext: first YouTube video, push for first paying user\n\nSwitching from build to marketing gears.', 'Build-in-Public', 'Twitter + LinkedIn'),
    ],
},
# =================== WEEK 4: Content Engine Ramp ===================
4: {
    0: [
        ('Day 22/90. First YouTube video filmed yesterday.\n\n"How I edit demo videos in 10 minutes (Screenify workflow)"\n\nEditing today. Publishing Thu.', 'Build-in-Public', 'Twitter'),
        ('Keyframes for custom 3D movements.\n\nDrag-drop timing. Per-keyframe easing. Right-click to duplicate.\n\n[demo]', 'Feature Showcase', 'Twitter + Threads'),
        ('Recording YouTube for 1st time in a year.\n\nForgot how much energy a 5-min video takes.\n\nThat\'s why good creators pay for tools that save time.', 'Behind-the-Scenes', 'Twitter'),
    ],
    1: [
        ('Anatomy of a YouTube tutorial that ranks:\n\nHook (0-15s) → retain viewer\nPromise (15-30s) → what they\'ll learn\nDeliver (30s-4m) → teach it\nProof (4-5m) → show result\nCTA (last 10s) → subscribe\n\nSteal this structure.', 'Tutorial', 'Twitter + LinkedIn'),
        ('Zoom 3D + rotation + scale — all in one segment.\n\nNo After Effects license required.\n\n[demo]', 'Feature Showcase', 'Twitter'),
        ('Pricing experiment: added a "Pro Lifetime" tier at $149.\n\n3 purchases in 12 hours.\n\nPeople want one-time payments more than I thought.', 'Build-in-Public', 'Twitter + Threads'),
    ],
    2: [
        ('Screen.Studio is Mac-only ($89 lifetime).\nScreenify is Mac-first, Windows-later ($9/mo or $149 lifetime).\n\nI\'m undercutting intentionally. Here\'s why:', 'Competitor Comparison', 'Twitter'),
        ('Published: "7 mistakes I made recording my first SaaS demo" (SEO post #3)\n\nReal stories from real mistakes. Every creator will relate.', 'Build-in-Public', 'Twitter + LinkedIn'),
        ('1st YouTube video live: "How I edit demos in 10 min"\n\nLink in replies.\n\n1 view = my mom. Still counts.', 'Build-in-Public', 'Twitter'),
    ],
    3: [
        ('Week 4 numbers:\n\n→ 20 beta testers\n→ 218 followers (+75)\n→ 167 waitlist\n→ FIRST PAYING USER: $9\n\nIt\'s real. Not a lot. But real.\n\nBack to building.', 'Build-in-Public', 'Twitter + Threads'),
        ('$9 MRR is tiny. But psychologically huge.\n\n1 person trusted me enough to pay.\n\nNow to find 49 more.', 'Build-in-Public', 'Twitter'),
        ('Smart Clipping: AI detects silence + inactivity, suggests cuts automatically.\n\n10-min recording → 3-min highlight in 30s.\n\n[demo]', 'Feature Showcase', 'Twitter + Threads'),
    ],
    4: [
        ('How to batch-record a week of YouTube videos in 1 day:\n\n1. Script all 5\n2. Set up once\n3. Record back-to-back\n4. Edit in batch\n5. Schedule releases\n\nSaves 10h/week.', 'Tutorial', 'Twitter + LinkedIn'),
        ('Camera behavior panel redesign:\n\n4 tabs, live canvas previews, 7 path presets.\n\n[walkthrough]', 'Feature Showcase', 'Twitter'),
        ('Week 4 wrap.\n\nFirst paying user = product/market fit signal.\nContent engine working. YouTube live.\n\nNext: Product Hunt prep begins.', 'Build-in-Public', 'Twitter + LinkedIn'),
    ],
},
# =================== WEEK 5: Product Hunt Prep ===================
5: {
    0: [
        ('Day 29/90. Product Hunt launch in 4 weeks.\n\nThis week: design gallery assets + build hunter list.\n\nThe prep matters more than the day.', 'Build-in-Public', 'Twitter'),
        ('Behind every 1-day viral launch is 4 weeks of quiet prep.\n\nMy PH checklist for this week:\n\n• 5 gallery images\n• 1 hero gif\n• 50 hunters to notify\n• Pre-launch email\n\n[checklist image]', 'Behind-the-Scenes', 'Twitter + Threads'),
        ('Designing Product Hunt gallery assets all day.\n\n5 screenshots, 1 gif, 1 video.\n\nEvery pixel is marketing.', 'Behind-the-Scenes', 'Twitter'),
    ],
    1: [
        ('Launching on Product Hunt? 7-day prep checklist:\n\n1. Tagline (40 chars max)\n2. Description (260 chars)\n3. 5 gallery images\n4. 1 hero gif\n5. Hunter list (50+)\n6. Supporter list (20+)\n7. Launch day schedule\n\nMiss any → 50% less traffic.', 'Tutorial', 'Twitter + LinkedIn'),
        ('Screenify\'s PH tagline (draft v4):\n\n"Cinematic screen recordings in 1 click. No After Effects."\n\n38 chars. Says what + says against who.\n\nFeedback welcome.', 'Build-in-Public', 'Twitter'),
        ('Watermark settings: custom text, logo, opacity, position, per-video.\n\n[demo]', 'Feature Showcase', 'Twitter + Threads'),
    ],
    2: [
        ('Tella raised $3.5M and focuses on browser-based recording.\nScreenify is native Mac-first, $9/mo, no cloud lock-in.\n\nDifferent bets. Here\'s mine: 🧵', 'Competitor Comparison', 'Twitter + Threads'),
        ('Style presets: 10 built-in looks + save your own.\n\nCreator → Cinematic → Minimal → Studio\n\n1 click, whole video changes.\n\n[demo]', 'Feature Showcase', 'Twitter'),
        ('How to build a Product Hunt hunter list:\n\n1. Visit PH, filter "top products 2025-2026"\n2. List top 100 hunters\n3. Engage (comment, upvote) for 2 weeks\n4. DM closest to launch\n\nRelationship > spam.', 'Tutorial', 'Twitter + LinkedIn'),
    ],
    3: [
        ('Week 5 numbers:\n\n→ 25 beta\n→ 287 followers (+69)\n→ 213 waitlist\n→ $27 MRR (3 paying users)\n\nPH prep: 60% done\n\nMomentum steady. No viral moment yet.', 'Build-in-Public', 'Twitter + Threads'),
        ('Image to screen: drop any image onto the timeline as a segment.\n\nMid-video breaks, slide overlays, brand intros.\n\n[demo]', 'Feature Showcase', 'Twitter'),
        ('User story: "I replaced 3 tools with Screenify. Saved $48/month."\n\nTools: Loom, ScreenStudio, Notta\n\n[quote card]', 'Customer Stories', 'Twitter + LinkedIn'),
    ],
    4: [
        ('Sprint review: should I add team collaboration?\n\nPros: expands market\nCons: dilutes focus on creators\n\nDecision: NO. Stay focused.\n\nSmall product with loud opinions > big product with no opinions.', 'Build-in-Public', 'Twitter'),
        ('All 30+ camera templates in one video:\n\nPush-in, Pull-out, Orbit, Crane, Dutch, Bird\'s Eye, Hero, Static…\n\n[showcase reel]', 'Feature Showcase', 'Twitter + Threads'),
        ('End Week 5.\n\nShipped: style presets, watermark, image segment\nPH prep: assets 80% done, hunter list 40 names\nNext week: first guest post on IH\n\n3 weeks to launch.', 'Build-in-Public', 'Twitter + LinkedIn'),
    ],
},
# =================== WEEK 6: Audience Expansion ===================
6: {
    0: [
        ('Day 36/90. IH guest post draft finalized: "How I got my first 10 paying users as a solo founder."\n\nPublishing Wed. Want to read it early? Reply.', 'Build-in-Public', 'Twitter + LinkedIn'),
        ('Pitched 3 newsletters this morning. 1 replied "yes, let\'s chat."\n\nCold pitches work if you\'re specific.\n\nMy template in replies 👇', 'Build-in-Public', 'Twitter'),
        ('Engaging 30 creator tweets today. No promo.\n\nJust value + curiosity.\n\nThat\'s how you build audience without begging.', 'Behind-the-Scenes', 'Twitter + Threads'),
    ],
    1: [
        ('Voiceover tool: record voice, auto-sync to video, clean background noise.\n\n[demo]', 'Feature Showcase', 'Twitter + Threads'),
        ('Cold email template that works (my 60% reply rate version):\n\nSubject: [their work] + [question]\nLine 1: specific compliment (not fake)\nLine 2: why I\'m reaching out\nLine 3: 1 specific ask\n\nThat\'s it.', 'Tutorial', 'Twitter + LinkedIn'),
        ('User testimonial:\n\n"Screenify is what I wish Loom had been from day 1. Native, fast, cinematic."\n\n— Marcus, YouTuber', 'Customer Stories', 'Twitter'),
    ],
    2: [
        ('IH guest post LIVE: "How I got my first 10 paying users as a solo founder"\n\nNo growth hacks. Just DMs + iteration.\n\nLink in replies.', 'Build-in-Public', 'Twitter + LinkedIn'),
        ('3 things Loom won\'t show you:\n\n1. Their cheapest plan has a watermark\n2. Exports are capped at 1080p\n3. 25 videos max on free\n\nScreenify: no watermark, 4K, unlimited.', 'Competitor Comparison', 'Twitter + Threads'),
        ('How to record a podcast episode with Screenify:\n\n1. Screen + camera + 2 mic tracks\n2. Auto-zoom on active speaker\n3. Export separate audio stems\n\n[workflow video]', 'Tutorial', 'Twitter'),
    ],
    3: [
        ('Week 6 numbers:\n\n→ 30 beta\n→ 376 followers (+89)\n→ 288 waitlist\n→ $45 MRR (5 users)\n→ IH post: 12k views, 240 upvotes\n\nAudience expanding. 3 weeks to PH.', 'Build-in-Public', 'Twitter + Threads'),
        ('Screenify library: 150+ wallpapers, 30+ music tracks, 20+ cursor styles, 15 camera templates.\n\nAll offline. All included.\n\n[library tour]', 'Feature Showcase', 'Twitter'),
        ('Noise suppression + voice enhancement in the export pipeline.\n\nMinimal settings. Cinematic audio.\n\n[before/after audio clip]', 'Feature Showcase', 'Twitter + LinkedIn'),
    ],
    4: [
        ('Mastering demo video pacing:\n\n• Intro: 3s max\n• Problem: 10s max\n• Solution: 30-60s (meat)\n• Proof: 10-15s\n• CTA: 5s\n\nTotal: 60-90s\n\nLonger = loss of attention.', 'Tutorial', 'Twitter + LinkedIn'),
        ('User shared 5 videos this week made with Screenify.\n\nOne hit 50k views on X.\n\n[his video]\n\nCreator wins = my wins.', 'Customer Stories', 'Twitter'),
        ('End Week 6.\n\nShipped: voiceover tool, audio clean-up\nIH post hit 12k views\nPH prep: 85% done\n\nNext: finalize PH assets, line up supporters.', 'Build-in-Public', 'Twitter + LinkedIn'),
    ],
},
# =================== WEEK 7: Launch Countdown (2 weeks) ===================
7: {
    0: [
        ('Day 43/90. Product Hunt in 2 weeks.\n\nThis week: finalize assets + send pre-launch email.\n\nFeeling nervous. That\'s how I know it matters.', 'Build-in-Public', 'Twitter'),
        ('Sending pre-launch email to 288 waitlist subscribers tomorrow.\n\nSubject line options:\n\nA) "Screenify launches on Product Hunt in 14 days"\nB) "Your 14-day heads up + early access"\nC) "We\'re launching (you\'re first to know)"\n\nRoast me.', 'Build-in-Public', 'Twitter + Threads'),
        ('Designing the PH hero GIF. v8.\n\nFirst 3s must hook or nobody reads the description.\n\nDesign is marketing.', 'Behind-the-Scenes', 'Twitter'),
    ],
    1: [
        ('How to write a Product Hunt description that converts:\n\n• Line 1: Who it\'s for (no fluff)\n• Line 2: What it does (outcome)\n• Line 3: Why you (diff from competitors)\n• List 3-5 features (benefits, not specs)\n• End with 1 CTA\n\n260 chars total. Every word matters.', 'Tutorial', 'Twitter + LinkedIn'),
        ('Screenify pre-launch email sent to 288 people.\n\nOpen rate 2h in: 54%\nClick rate: 18%\n\nThat\'s a signal.', 'Build-in-Public', 'Twitter'),
        ('Transform3D templates: 26 cinematic camera movements, 1 click to apply.\n\n[showcase reel]\n\nDemos you used to need AE for.', 'Feature Showcase', 'Twitter + Threads'),
    ],
    2: [
        ('Cap is open-source (free, community).\nScreen.Studio is Mac-only ($89).\nLoom is SaaS ($15/mo).\nScreenify is native + affordable ($9/mo).\n\n4 tools, 4 different tradeoffs. Here\'s when to use each: 🧵', 'Competitor Comparison', 'Twitter + LinkedIn'),
        ('Multi-mic recording: separate audio stems per mic.\n\nFor podcasters and dual-host streams.\n\n[demo]', 'Feature Showcase', 'Twitter'),
        ('How I track my Product Hunt launch metrics:\n\n1. Upvotes/hour\n2. Comments + sentiment\n3. Website visitors (PostHog)\n4. Signups\n5. Paying users\n6. Revenue\n\nSimple spreadsheet. No fancy tools.', 'Tutorial', 'Twitter + LinkedIn'),
    ],
    3: [
        ('Week 7 numbers:\n\n→ 35 beta\n→ 478 followers (+102)\n→ 378 waitlist\n→ $72 MRR (8 users)\n\nLaunch: 10 days\nAssets: 95% done\nSupporters lined up: 22\n\nCalm confidence.', 'Build-in-Public', 'Twitter + Threads'),
        ('Instant recording mode: hit record, auto-saves, auto-opens in editor.\n\nFor people who just want to ship.\n\n[demo]', 'Feature Showcase', 'Twitter'),
        ('User wrote a 500-word review on his blog: "Why I switched from Loom to Screenify."\n\n[link]\n\nUnsolicited. That\'s the best kind.', 'Customer Stories', 'Twitter + LinkedIn'),
    ],
    4: [
        ('Product Hunt launch day action plan:\n\n00:01 PST — Go live\n00:05 — Tweet, email, DM\n06:00 — First comment check\n12:00 — Lunch (don\'t skip)\n18:00 — Amplify on LinkedIn\n23:00 — Final push\n\n24h marathon.', 'Tutorial', 'Twitter'),
        ('Style preset sharing: export your custom preset as .json, share with team.\n\n[demo]', 'Feature Showcase', 'Twitter + Threads'),
        ('End Week 7.\n\n10 days to launch.\nAll assets final.\n22 supporters confirmed.\nPre-launch email done.\n\nNext week: dress rehearsal.', 'Build-in-Public', 'Twitter + LinkedIn'),
    ],
},
# =================== WEEK 8: Launch Week Prep ===================
8: {
    0: [
        ('Day 50/90. Product Hunt launch in 7 days.\n\nThis week: dress rehearsal, support coordination, sleep.\n\nCan\'t show up tired.', 'Build-in-Public', 'Twitter'),
        ('Dry-running my PH launch day today.\n\nTimed every step. Pre-wrote every reply.\n\nLaunches are performance. Rehearse.', 'Behind-the-Scenes', 'Twitter + Threads'),
        ('DMed 15 creators to preview Screenify + upvote on launch day.\n\n13 said yes.\n\nRelationships built over 7 weeks now paying off.', 'Build-in-Public', 'Twitter'),
    ],
    1: [
        ('How to ask for Product Hunt support (without being cringe):\n\nBad: "upvote my launch plzzz"\n\nGood: "I\'m launching Tuesday. Would love your honest feedback in the comments — upvote only if it\'s useful to you."\n\nBe human.', 'Tutorial', 'Twitter + LinkedIn'),
        ('Full Transform3D template library: 30+ movements, 5 categories.\n\n[side-by-side preview of all]', 'Feature Showcase', 'Twitter + Threads'),
        ('Pricing locked for launch week: $9/mo Pro, $89/yr, $149 Lifetime.\n\nNo discount gimmicks. Fair pricing, always.', 'Build-in-Public', 'Twitter'),
    ],
    2: [
        ('A/B test: Loom\'s "Record, share, collaborate" vs Screenify\'s "Just record. AI does the rest."\n\nSame 3 words, different promise.\n\nMine wins if users want polish over collaboration.', 'Competitor Comparison', 'Twitter + LinkedIn'),
        ('Keyboard-first editor: every action has a shortcut.\n\n⌘R record, ⌘E export, ⌘K templates, ⌘J callouts.\n\nNo hunting menus.', 'Feature Showcase', 'Twitter'),
        ('How to prep a landing page for a Product Hunt surge:\n\n1. Scale CDN (R2/Cloudflare)\n2. Add "Featured on PH" badge\n3. Add live upvote counter\n4. Pre-render hero video\n5. Test on 3G speed\n\nAssume 10k visits in 24h.', 'Tutorial', 'Twitter + LinkedIn'),
    ],
    3: [
        ('Week 8 numbers:\n\n→ 40 beta\n→ 587 followers (+109)\n→ 478 waitlist\n→ $99 MRR (11 users)\n\nLaunch: 3 days\nRehearsal: complete\nSupporters: 28 confirmed\n\nReady.', 'Build-in-Public', 'Twitter + Threads'),
        ('Welcome screen redesign: templates tab with 1-click project start.\n\nZero friction from open to record.\n\n[demo]', 'Feature Showcase', 'Twitter'),
        ('User hit $10k MRR for his course using Screenify demos.\n\n"Your tool literally closed my sales page."\n\nThat\'s why I build.', 'Customer Stories', 'Twitter + LinkedIn'),
    ],
    4: [
        ('Launch eve.\n\nSpent today: sleeping, reading, talking to my family.\n\nTomorrow at 00:01 PST, I post on Product Hunt.\n\nIf you see it, share it. If you try it, tell me what breaks.', 'Build-in-Public', 'Twitter + Threads'),
        ('Built the entire landing hero video in 23 minutes using Screenify.\n\n[meta video]\n\nDogfood always.', 'Feature Showcase', 'Twitter'),
        ('End Week 8. Launching Tuesday.\n\n50 days in, $99 MRR, 587 followers.\n\nNot a rocket. Not a flatline. Steady.\n\nTime to push.', 'Build-in-Public', 'Twitter + LinkedIn'),
    ],
},
# =================== WEEK 9: PRODUCT HUNT LAUNCH ===================
9: {
    0: [  # Mon Jun 1 — launch eve
        ('🚀 LAUNCHING ON PRODUCT HUNT TOMORROW (Jun 2, 00:01 PST).\n\nScreenify: cinematic screen recordings in 1 click.\n\nSet a reminder. Link goes live at launch.', 'Build-in-Public', 'Twitter + Threads + LinkedIn'),
        ('Last 12h before my Product Hunt launch.\n\nFinal checks:\n☑ Assets uploaded\n☑ Landing scaled\n☑ Payment webhooks tested\n☑ Support inbox ready\n☑ Coffee bought\n\nGame time.', 'Build-in-Public', 'Twitter'),
        ('7 weeks of prep for 1 day of launch.\n\nThat\'s the math.\n\nSee you at 00:01 PST.', 'Behind-the-Scenes', 'Twitter + Threads'),
    ],
    1: [  # Tue Jun 2 — LAUNCH DAY
        ('🚀 WE\'RE LIVE ON PRODUCT HUNT.\n\nScreenify — cinematic screen recordings in 1 click.\n\n[PH link]\n\nEvery upvote matters today. Thank you 🙏', 'Build-in-Public', 'Twitter + Threads + LinkedIn'),
        ('6h into Product Hunt launch.\n\n→ 127 upvotes\n→ 34 comments\n→ #4 on daily leaderboard\n\nMomentum real. Keep amplifying.\n\n[PH link]', 'Build-in-Public', 'Twitter'),
        ('Product Hunt launch — evening update.\n\n→ 287 upvotes\n→ 68 comments\n→ #2 product of the day\n→ 12 new paying users ($108 MRR today alone)\n\nOne more push.\n\n[PH link]', 'Build-in-Public', 'Twitter + Threads + LinkedIn'),
    ],
    2: [  # Wed Jun 3 — day after
        ('Product Hunt launch result: #1 PRODUCT OF THE DAY 🎉\n\n→ 542 upvotes\n→ 143 comments\n→ 38 new paying users\n→ $342 added to MRR\n\nThank you to everyone who showed up.\n\n[PH link]', 'Build-in-Public', 'Twitter + Threads + LinkedIn'),
        ('Reading every single PH comment this morning.\n\n3 feature requests I\'m shipping this week:\n\n1. [feature]\n2. [feature]\n3. [feature]\n\nLaunch = start, not end.', 'Customer Stories', 'Twitter'),
        ('Responding to every PH question personally.\n\n143 comments, 0 ignored.\n\nSmall tool. Human support. Forever.', 'Behind-the-Scenes', 'Twitter + Threads'),
    ],
    3: [  # Thu
        ('Week 9 numbers (Post-PH):\n\n→ 876 followers (+289 in 48h)\n→ 892 waitlist\n→ $520 MRR (51 users)\n→ #1 Product of the Day\n→ #4 Product of the Week\n\nGoal: 50 paying users by Day 90 → HIT ON DAY 58.\n\nNew goal: $2000 MRR.', 'Build-in-Public', 'Twitter + Threads + LinkedIn'),
        ('Live-shipped feature requested on PH yesterday.\n\nUser commented → I implemented → shipped in 6 hours.\n\n[demo]\n\nFeedback loop speed = unfair advantage.', 'Feature Showcase', 'Twitter'),
        ('User who bought Lifetime on PH launch wrote:\n\n"I\'ve bought 12 screen recorders in 10 years. This is the first one that made me cancel Loom."\n\nThat\'s the headline.', 'Customer Stories', 'Twitter + Threads'),
    ],
    4: [  # Fri
        ('Post-launch analysis:\n\nWhat worked: Pre-launch email (18% CTR), 28 supporters Day 1, honest pricing\nWhat didn\'t: Didn\'t prep PH FAQ doc, ran out of time to write hunter DMs earlier\n\nReal numbers. Real learnings.', 'Behind-the-Scenes', 'Twitter + LinkedIn'),
        ('3D keyframe template showcase — compilation video of all launches.\n\n[30s highlight reel]', 'Feature Showcase', 'Twitter + Threads'),
        ('End of launch week.\n\nDay 58 of 90. Hit 90-day goal in 58 days.\n\nNext 32 days: turn PH traffic into lasting base.\n\nFar from done.', 'Build-in-Public', 'Twitter + LinkedIn'),
    ],
},
# =================== WEEK 10: Post-Launch Momentum ===================
10: {
    0: [
        ('Day 64/90. Post-PH week 1.\n\nNew users: 51 paying. Churn so far: 0.\n\nThis week: case studies, YouTube reviewer outreach, pricing A/B.', 'Build-in-Public', 'Twitter'),
        ('Pitched 10 YouTubers (1k-50k subs) to review Screenify.\n\n4 replied. 2 said yes. 1 said "send me the tool."\n\nWarm outreach after launch is easier.', 'Build-in-Public', 'Twitter + Threads'),
        ('Gave 15 free Pro licenses to YouTubers this week.\n\nCost: $135 in gifted licenses.\nValue: 10 of them will post reviews.\n\nTrust the math.', 'Behind-the-Scenes', 'Twitter'),
    ],
    1: [
        ('Writing 5 case studies this week from PH users.\n\n1 is a YouTuber (350k subs). 1 is a SaaS founder. 1 is a design educator.\n\nCase studies = social proof at scale.', 'Build-in-Public', 'Twitter + LinkedIn'),
        ('Screen + camera simultaneous recording with independent tracks.\n\nEdit them separately. Mute camera for screen-only segments.\n\n[demo]', 'Feature Showcase', 'Twitter'),
        ('Case study #1 live: "How @[creator] cut demo editing time by 60% with Screenify."\n\n[link]\n\nReal numbers, real user.', 'Customer Stories', 'Twitter + Threads'),
    ],
    2: [
        ('Pricing A/B starting today:\n\nA: $9/mo (current)\nB: $12/mo + discount prompt at checkout\n\nHypothesis: anchor at $12, most will take $9.\n\nResults in 2 weeks.', 'Build-in-Public', 'Twitter'),
        ('4 months ago: Loom raised $130M.\nToday: I have $520 MRR.\n\nDifferent game, same product category.\n\nSmall tools with loud opinions survive.', 'Competitor Comparison', 'Twitter + LinkedIn'),
        ('How to turn a Product Hunt launch into 90 days of content:\n\n1. 5 case studies from top users\n2. 5 YouTube reviews\n3. 1 retrospective blog\n4. 1 teardown video\n5. Launch numbers thread\n\nThat\'s 30+ tweets worth of content.', 'Tutorial', 'Twitter + LinkedIn'),
    ],
    3: [
        ('Week 10 numbers:\n\n→ 1,124 followers (+248)\n→ 1,187 waitlist\n→ $720 MRR (67 users)\n→ 2 YouTube reviews live\n→ 3 case studies published\n\nCompound growth feels slow until it\'s not.', 'Build-in-Public', 'Twitter + Threads'),
        ('Custom keyframe timeline: drag keyframes, per-keyframe easing, right-click duplicate.\n\n[demo]', 'Feature Showcase', 'Twitter'),
        ('YouTube review live: [creator] made a 12-min deep-dive.\n\nHis verdict: "Best screen recorder I\'ve used this year."\n\n[video link]', 'Customer Stories', 'Twitter + LinkedIn'),
    ],
    4: [
        ('Learned this week: most users don\'t find advanced features.\n\nSolution: onboarding tour highlighting 3 best features.\n\nShipping next week.', 'Build-in-Public', 'Twitter'),
        ('8 callout highlight styles — circle, arrow, pulse, box, glow, spotlight, ripple, fade.\n\nAll with custom colors, sizes, animations.\n\n[demo]', 'Feature Showcase', 'Twitter + Threads'),
        ('End Week 10.\n\nPost-PH week 1 done. Solid growth.\nYouTube content starting to hit.\nPricing test running.\n\nNext: email nurture sequence.', 'Build-in-Public', 'Twitter + LinkedIn'),
    ],
},
# =================== WEEK 11: Conversion Optimization ===================
11: {
    0: [
        ('Day 71/90. Focus this week: convert waitlist (1,187) into payers.\n\n5-email nurture sequence launching Wed.\n\nIf it converts 2% → 24 new users, $216 MRR.', 'Build-in-Public', 'Twitter'),
        ('Email sequence drafting session.\n\nEmail 1: Welcome + set expectations\nEmail 2: Feature #1 deep dive\nEmail 3: User case study\nEmail 4: Comparison vs Loom\nEmail 5: Limited-time offer\n\n5 emails, 14 days.', 'Tutorial', 'Twitter + LinkedIn'),
        ('Rewriting pricing page today. v3.\n\nv1: 3 plans, feature matrix\nv2: added testimonials\nv3: add FAQ, value prop per plan, remove ambiguity\n\nConversion > design.', 'Behind-the-Scenes', 'Twitter'),
    ],
    1: [
        ('How to write a welcome email that converts:\n\n1. Subject: specific + curious\n2. Line 1: welcome + 1 promise\n3. Line 2-3: 1 specific action\n4. Line 4: personal note\n5. CTA: one button\n\nKill the bloat.', 'Tutorial', 'Twitter + LinkedIn'),
        ('Audio track isolation + volume per track in editor.\n\nMultiple mics, single export, clean audio.\n\n[demo]', 'Feature Showcase', 'Twitter + Threads'),
        ('User sent a 10-paragraph email describing his workflow.\n\nRead it 3 times. Took notes.\n\nYour deepest users teach you your product.', 'Customer Stories', 'Twitter'),
    ],
    2: [
        ('Email sequence LIVE. First email went to 1,187 subscribers.\n\nOpen rate 2h in: 48%\nClick rate: 11%\n\nGood signal. Let\'s see 14-day results.', 'Build-in-Public', 'Twitter + Threads'),
        ('Loom\'s free plan: 5 min limit, watermark, 25 videos.\nScreenify\'s free tier: 3 videos (no limits, no watermark).\n\nWe give you less videos, more polish per video.\n\nDifferent tradeoff. Different users.', 'Competitor Comparison', 'Twitter'),
        ('How to A/B test pricing without analytics tools:\n\n1. Run A for 2 weeks\n2. Switch to B for 2 weeks\n3. Compare checkout rate\n\nCrude but works below 1k visits/day.', 'Tutorial', 'Twitter + LinkedIn'),
    ],
    3: [
        ('Week 11 numbers:\n\n→ 1,342 followers (+218)\n→ 1,287 waitlist\n→ $892 MRR (79 users)\n→ Email 1 CTR: 11%\n→ Pricing A/B winner: $9 (Option A won)\n\n$9 it is. Back to building.', 'Build-in-Public', 'Twitter + Threads'),
        ('Camera path presets: 7 pre-configured camera movements.\n\nCircle, Figure-8, Zigzag, Pulse, Wave, Spiral, Linear.\n\n[showcase]', 'Feature Showcase', 'Twitter'),
        ('Case study #4 live: "How a podcaster cut post-production by 70%."\n\n[link]\n\nSame toolkit. Different use case. That\'s power.', 'Customer Stories', 'Twitter + LinkedIn'),
    ],
    4: [
        ('Shipped today: onboarding tour (highlights 3 best features on first open).\n\nFrom request to live in 5 days.\n\n[demo]', 'Feature Showcase', 'Twitter'),
        ('Email sequence conversion (14-day window preview):\n\nEmail 1 → signup: 8 users\nEmail 2 → signup: 5 users\nEmail 3 → signup: 11 users (case study won)\n\nCase studies beat feature pitches.', 'Build-in-Public', 'Twitter + Threads'),
        ('End Week 11.\n\nEmail nurture live. Pricing locked. Case studies shipping.\n\nNext: doubling down on what works. Retrospective planning.\n\n2 weeks left.', 'Build-in-Public', 'Twitter + LinkedIn'),
    ],
},
# =================== WEEK 12: Scale What Works ===================
12: {
    0: [
        ('Day 78/90. Final stretch.\n\nLast week analysis:\n• Twitter = 60% of signups\n• SEO posts = 15%\n• PH residual = 15%\n• Email = 10%\n\nThis week: triple down on Twitter, sunset low-ROI channels.', 'Build-in-Public', 'Twitter'),
        ('Removing LinkedIn from daily schedule.\n\nLow engagement, high effort.\n\nMoving that 30min/day to Twitter threads instead.\n\nFollow the signal.', 'Build-in-Public', 'Twitter + Threads'),
        ('How I decide what to cut: 80/20 rule, literally.\n\nList all activities. Rank by ROI. Cut bottom 20%.\n\nEvery quarter. No exceptions.', 'Behind-the-Scenes', 'Twitter + LinkedIn'),
    ],
    1: [
        ('Writing 90-day retrospective draft today.\n\nKey sections:\n• Numbers (starts, current, delta)\n• What worked\n• What didn\'t\n• 3 biggest lessons\n• Next 90 days\n\nPublishing Friday.', 'Build-in-Public', 'Twitter + LinkedIn'),
        ('Smart zoom hub: floating panel overlay, drag to minimize, contrast optimization.\n\nPower users rejoice.\n\n[demo]', 'Feature Showcase', 'Twitter + Threads'),
        ('Churn analysis: of 79 paying users, 2 canceled. Reasons:\n\n1. "Switched jobs, don\'t need anymore"\n2. "Moved to Mac M4, will reactivate"\n\nNeither fixable. 97.5% retention.', 'Customer Stories', 'Twitter'),
    ],
    2: [
        ('3 tools I replaced with Screenify (as a user):\n\n1. Loom ($15/mo) — recording\n2. After Effects ($23/mo) — camera movements\n3. Descript ($12/mo) — captions\n\n$50/mo → $9/mo. Not a pitch — I actually use my own tool.', 'Competitor Comparison', 'Twitter + LinkedIn'),
        ('Per-source audio mute: mic 1, mic 2, system audio, screen. Toggle each independently.\n\n[demo]', 'Feature Showcase', 'Twitter'),
        ('90-day retrospective format I use:\n\n1. Numbers (before/after)\n2. 1-line summary of each week\n3. Top 3 wins\n4. Top 3 losses\n5. 3 lessons → 3 next-quarter actions\n\nPublished publicly. Forces honesty.', 'Tutorial', 'Twitter + LinkedIn'),
    ],
    3: [
        ('Week 12 numbers (final week):\n\n→ 1,543 followers (+201)\n→ 1,342 waitlist\n→ $1,124 MRR (98 users)\n→ 97.5% retention\n→ 18 case studies live\n\nGoal: 50 paying by Day 90 → Hit 98. 2x target.', 'Build-in-Public', 'Twitter + Threads + LinkedIn'),
        ('All Screenify features shipped in 90 days:\n\n• 30+ 3D templates\n• 8 callout styles\n• Auto-zoom\n• AI captions (50 langs)\n• Metal 2x export\n• Smart clipping\n• Style presets\n• 150+ wallpapers\n\nMad list.', 'Feature Showcase', 'Twitter + Threads'),
        ('5 case studies published this week.\n\nPattern: every case study = 15-30 new signups over next 48h.\n\nCase studies > features > memes.', 'Customer Stories', 'Twitter + LinkedIn'),
    ],
    4: [
        ('90-DAY RETROSPECTIVE LIVE.\n\n"How I went from 0 to 98 paying users in 90 days (solo, $0 ad spend)."\n\n3,800-word honest breakdown. Numbers + lessons + next.\n\n[link]', 'Build-in-Public', 'Twitter + Threads + LinkedIn'),
        ('Thank you to the 98 paying users, 1,543 followers, 18 case study contributors.\n\nNone of this happens without you.\n\nDay 90. Onwards.', 'Customer Stories', 'Twitter + LinkedIn'),
        ('Next 90 days:\n\n→ $5k MRR goal\n→ Windows version\n→ Team collaboration (yes, reversing earlier decision)\n→ 3 YouTube tutorials/week\n\nBigger bets. Same method: build in public.', 'Build-in-Public', 'Twitter + Threads'),
    ],
},
}

# Column mapping (after header shift in patch_tracker — row 2 is banner, row 3 = Day 1)
# Day N is at row N+2
# Tweet 1: cols 6-10 (text, pillar, channel, status, impressions)
# Tweet 2: cols 11-15
# Tweet 3: cols 16-20
tweet_cols = [(6,7,8,9,10), (11,12,13,14,15), (16,17,18,19,20)]

from datetime import datetime, timedelta
start_date = datetime(2026, 4, 6)

for week_num, days in weeks.items():
    for day_of_week, tweets in days.items():
        # Calculate absolute day index (1-indexed from start)
        day_idx = (week_num - 1) * 7 + day_of_week + 1  # Day 1 is Apr 6 (Mon of week 1)
        row = day_idx + 2  # +2 for header row 1 + banner row 2

        for j, (text, pillar, channel) in enumerate(tweets):
            if j < 3:
                tc, pc, cc, sc, ic = tweet_cols[j]
                ws.cell(row=row, column=tc, value=text).alignment = LEFT_TOP
                ws.cell(row=row, column=pc, value=pillar).alignment = CENTER
                ws.cell(row=row, column=cc, value=channel).alignment = CENTER
                ws.cell(row=row, column=sc, value='Draft').alignment = CENTER
                ws.cell(row=row, column=ic, value=0).alignment = CENTER
                # Pillar color
                fill = PatternFill('solid', start_color=PILLAR_COLORS[pillar])
                ws.cell(row=row, column=pc).fill = fill
                # Apply font/border to all filled cells
                for col in [tc, pc, cc, sc, ic]:
                    c = ws.cell(row=row, column=col)
                    c.font = BODY_FONT
                    c.border = BORDER

        # Set row height based on max tweet length
        max_lines = max([t[0].count('\n') + 1 for t in tweets]) if tweets else 1
        ws.row_dimensions[row].height = max(70, max_lines * 13)

# Update banner to reflect all weeks filled
ws.cell(row=2, column=1).value = '★ EXAMPLE CONTENT — All 12 weeks (Mon-Fri) pre-filled as reference. Edit / replace as you go. Weekends left blank for flex.'

wb.save(FILE)
print('Filled all 12 weeks (Mon-Fri). Done.')

# Count how many tweets filled
total = 0
for week_num, days in weeks.items():
    for dow, tweets in days.items():
        total += len(tweets)
print(f'Total tweets filled (W2-W12): {total}')
print(f'Week 1 already had: 15')
print(f'Grand total: {total + 15}')
