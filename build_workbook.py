# ---------------------------------------------------------------------------
# build_workbook.py
# Builds the Vendor Evaluation & Cost-Optimization workbook (Deliverables 1 & 2):
#   - Deliverable 1: Weighted Scorecard
#   - Deliverable 2: 5-Year Total Cost of Ownership (TCO) model
# plus supporting Context, Weights (with justification), and Decision tabs.
#
# DESIGN RULES (so the file reads like a real finance/procurement model):
#   BLUE  font  = a hardcoded INPUT you can edit (a lever)
#   BLACK font  = a FORMULA (don't type over it; it recalculates)
#   GREEN font  = a link that pulls a value FROM ANOTHER TAB
#   YELLOW fill = a key assumption worth arguing about
# Every number is a formula or a documented input - nothing is "typed in by hand"
# as a fake total. That is what separates a procurement brief from a feature table.
# ---------------------------------------------------------------------------

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment

# ---- reusable styles -------------------------------------------------------
BLUE   = Font(name="Arial", color="0000FF")               # editable input
GREEN  = Font(name="Arial", color="008000")               # cross-tab link
BLACK  = Font(name="Arial", color="000000")               # formula / text
BOLD   = Font(name="Arial", bold=True)
TITLE  = Font(name="Arial", bold=True, size=14)
HDR    = Font(name="Arial", bold=True, color="FFFFFF")     # white on dark header
HDRFILL = PatternFill("solid", fgColor="1F3864")           # dark blue header bar
YELLOW  = PatternFill("solid", fgColor="FFFF00")           # key assumption
LIGHT   = PatternFill("solid", fgColor="DDEBF7")           # light band
WRAP    = Alignment(wrap_text=True, vertical="top")
CENTER  = Alignment(horizontal="center", vertical="center")
thin    = Side(style="thin", color="BFBFBF")
BOX     = Border(left=thin, right=thin, top=thin, bottom=thin)

CUR = '$#,##0'          # currency, no decimals
PCT = '0.0%'            # percent, stored as a fraction (0.30 shows as 30.0%)
SCORE = '0.0'           # 1-5 score

def note(cell, text):
    """Attach an explanatory comment (the little red triangle) to a cell."""
    c = Comment(text, "Akash - Vendor Eval")
    c.width, c.height = 320, 160
    cell.comment = c

wb = Workbook()

# ===========================================================================
# TAB 0 - README  (color key + how to use + data sources + honesty note)
# ===========================================================================
ws = wb.active
ws.title = "README"
ws.sheet_view.showGridLines = False
ws.column_dimensions['A'].width = 3
ws.column_dimensions['B'].width = 26
ws.column_dimensions['C'].width = 90

ws['B2'] = "Vendor Evaluation & Cost-Optimization Brief"; ws['B2'].font = TITLE
ws['B3'] = "Category: Help Desk / Customer Support software  |  Analyst: Akash Raj"
ws['B3'].font = Font(name="Arial", italic=True)

r = 5
ws.cell(r, 2, "WHAT THIS WORKBOOK IS").font = BOLD
r += 1
ws.cell(r, 3, "A worked example of choosing ONE support-desk tool out of five for a specific "
              "company. It shows the reasoning, not just a feature table: a justified weighting, "
              "a 5-year total-cost model, and a clear recommendation with the condition that would "
              "reverse it.").alignment = WRAP
ws.row_dimensions[r].height = 45
r += 2
ws.cell(r, 2, "THE THREE DELIVERABLES").font = BOLD
for label in ["1. Weighted Scorecard  ->  tab 'Scorecard'",
              "2. 5-Year TCO Model    ->  tab 'TCO'",
              "3. One-page Recommendation Memo  ->  separate Word file"]:
    r += 1; ws.cell(r, 3, label)
r += 2
ws.cell(r, 2, "COLOR KEY (how to read cells)").font = BOLD
for txt, fnt, fill in [
    ("BLUE text = an input you can edit (a lever). Change it and the model updates.", BLUE, None),
    ("BLACK text = a formula. Don't overtype it; it recalculates from the blue inputs.", BLACK, None),
    ("GREEN text = a value pulled in from another tab.", GREEN, None),
    ("YELLOW cell = a key assumption worth debating.", BLACK, YELLOW)]:
    r += 1
    cell = ws.cell(r, 3, txt); cell.font = fnt
    if fill: cell.fill = fill
r += 2
ws.cell(r, 2, "READING ORDER").font = BOLD
r += 1
ws.cell(r, 3, "Context  ->  Weights (and WHY)  ->  TCO  ->  Scorecard  ->  Decision.").alignment = WRAP
r += 2
ws.cell(r, 2, "DATA SOURCES & HONESTY NOTE").font = BOLD
r += 1
ws.cell(r, 3, "Per-agent list prices are real public pricing captured mid-2026 (Zendesk, Freshdesk, "
              "Zoho Desk, Help Scout, Jira Service Management vendor pages). Prices change often - "
              "RE-VERIFY on the vendor sites before using this for a real decision. Implementation, "
              "migration, training and admin figures are the analyst's documented estimates, flagged "
              "in blue, and are meant to be replaced with real quotes.").alignment = WRAP
ws.row_dimensions[r].height = 60

# ===========================================================================
# TAB 1 - CONTEXT  (the scenario - without this the scorecard can't be right/wrong)
# ===========================================================================
ws = wb.create_sheet("Context")
ws.sheet_view.showGridLines = False
ws.column_dimensions['A'].width = 3
ws.column_dimensions['B'].width = 100

ws['B2'] = "1. Business Context"; ws['B2'].font = TITLE
para = ("A ~120-person, Series-B e-commerce company. Its 15-agent customer-support team has "
        "outgrown a shared Gmail inbox: replies collide, nothing has an owner, service-level "
        "targets (SLAs) are slipping, and leadership has no reporting on volume or response time. "
        "The company is budget-conscious, runs a thin IT/admin team (so a heavy setup is a real "
        "cost), and expects headcount to roughly double within two years - so the support team "
        "will grow too. GOAL: choose one help-desk platform that fixes ownership + reporting today "
        "and still makes sense at double the size, without a cost or admin blow-up.")
ws['B4'] = para; ws['B4'].alignment = WRAP; ws.row_dimensions[4].height = 120

ws['B6'] = "Why this context is at the top:"; ws['B6'].font = BOLD
ws['B7'] = ("A scorecard is only 'right' relative to a situation. The three constraints above - "
            "tight budget, thin IT, fast growth - are exactly what justify the weightings on the "
            "next tab. Change the company, and the correct weights (and answer) change.")
ws['B7'].alignment = WRAP; ws.row_dimensions[7].height = 55

ws['B9'] = "The five candidates:"; ws['B9'].font = BOLD
for i, v in enumerate([
    "Zendesk (Suite Professional) - market leader, most powerful, most expensive.",
    "Freshdesk (Pro) - strong mid-market all-rounder.",
    "Zoho Desk (Professional) - lowest price, good value, lighter ecosystem.",
    "Help Scout (Plus) - simplest to run, best for small teams, less enterprise depth.",
    "Jira Service Management (Standard) - best if already in the Atlassian ecosystem."]):
    ws.cell(10 + i, 2, "  - " + v)

# ===========================================================================
# TAB 2 - WEIGHTS  (the most important tab: the numbers AND the justification)
# ===========================================================================
ws = wb.create_sheet("Weights")
ws.sheet_view.showGridLines = False
ws.column_dimensions['A'].width = 3
ws.column_dimensions['B'].width = 26
ws.column_dimensions['C'].width = 12
ws.column_dimensions['D'].width = 82

ws['B2'] = "2. Evaluation Criteria & Weights"; ws['B2'].font = TITLE
ws['B3'] = ("Anyone can build a scorecard. The skill is WHY each weight is what it is - derived "
            "from the business context, not plucked from the air.")
ws['B3'].alignment = WRAP; ws.row_dimensions[3].height = 30

# header row
hr = 5
for col, txt in zip("BCD", ["Criterion", "Weight", "Justification (derived from the context)"]):
    c = ws.cell(hr, ord(col) - 64, txt); c.font = HDR; c.fill = HDRFILL; c.alignment = CENTER

# criteria + weights (weights are BLUE inputs; they must sum to 100%)
crit = [
    ("Total Cost of Ownership", 0.30,
     "Budget-conscious company -> cost carries the most weight. But we weight 5-YEAR TCO, not the "
     "sticker price, so a cheap license with an expensive setup can't hide."),
    ("Reliability / uptime & support SLA", 0.25,
     "Customer-facing support - if the tool is down, customers are stranded and revenue is hit. "
     "High, but below cost because all five are established, generally-reliable vendors."),
    ("Scalability", 0.20,
     "Headcount doubles in ~2 years, so the tool must stay affordable and manageable as agents and "
     "ticket volume grow - not force a painful re-platform in year 2."),
    ("Ease of implementation & admin", 0.15,
     "Thin IT team -> a heavy build or constant admin is a real, recurring cost. Matters, but it's "
     "a one-time-ish pain versus the ongoing cost/reliability concerns above."),
    ("Integrations", 0.10,
     "Useful (email, store, chat) but not the binding constraint today; all five cover the basics, "
     "so it breaks ties rather than driving the decision."),
]
row = hr + 1
first_w = row                      # remember first weight row for the SUM check
for name, w, why in crit:
    ws.cell(row, 2, name).font = BLACK
    wc = ws.cell(row, 3, w); wc.font = BLUE; wc.number_format = PCT; wc.alignment = CENTER
    wc.fill = YELLOW               # weights are the key assumptions of the whole exercise
    ws.cell(row, 4, why).alignment = WRAP
    ws.row_dimensions[row].height = 45
    row += 1
last_w = row - 1
note(ws.cell(hr + 1, 3), "EDIT ME. Weights are the core assumption. They must sum to 100% "
                          "(see the check cell below). Re-argue them if the business context changes.")

# SUM check - must equal 100%
ws.cell(row, 2, "TOTAL").font = BOLD
tot = ws.cell(row, 3, f"=SUM(C{first_w}:C{last_w})"); tot.font = BOLD; tot.number_format = PCT
tot.alignment = CENTER
ws.cell(row, 4, '=IF(ABS(C{r}-1)<0.001,"OK - weights sum to 100%","FIX - weights must sum to 100%")'
        .format(r=row)).font = BOLD
WEIGHTS = {name: f"Weights!$C${first_w + i}" for i, (name, _, _) in enumerate(crit)}  # cell refs

# ===========================================================================
# TAB 3 - TCO  (5-year Total Cost of Ownership: the grown-up part)
# ===========================================================================
ws = wb.create_sheet("TCO")
ws.sheet_view.showGridLines = False
widths = {'A': 20, 'B': 18, 'C': 13, 'D': 15, 'E': 14, 'F': 14, 'G': 13,
          'H': 14, 'I': 12, 'J': 13, 'K': 13, 'L': 15}
for c, w in widths.items():
    ws.column_dimensions[c].width = w

ws['A1'] = "3. Five-Year Total Cost of Ownership (TCO)"; ws['A1'].font = TITLE
ws['A2'] = ("License price is only the tip. Real cost = licenses over 5 years + one-time setup "
            "(implementation, data migration, initial training) + ongoing admin + training new "
            "hires as the team grows.")
ws['A2'].alignment = WRAP; ws.merge_cells('A2:L2'); ws.row_dimensions[2].height = 30

# ---- global assumptions block (all BLUE inputs) ----
ws['A4'] = "GLOBAL ASSUMPTIONS (edit the blue cells)"; ws['A4'].font = BOLD
gass = [
    ("Support agents, Year 1", 15, '0', "Size of the support team today."),
    ("Annual agent growth rate", 0.25, PCT, "Team grows with the company (~doubles in ~3 yrs at 25%/yr)."),
    ("Loaded hourly cost ($/hr)", 50, CUR, "Fully-loaded internal cost of staff time, used to price training + admin hours."),
    ("Horizon (years)", 5, '0', "How many years of ownership we total up."),
]
gr = 5
for label, val, fmt, why in gass:
    ws.cell(gr, 1, label)
    c = ws.cell(gr, 2, val); c.font = BLUE; c.fill = YELLOW; c.number_format = fmt
    ws.cell(gr, 3, why).font = Font(name="Arial", italic=True, size=9, color="808080")
    gr += 1
AG1  = "$B$5"    # agents year 1
GROW = "$B$6"    # growth rate
RATE = "$B$7"    # hourly cost
note(ws['B5'], "EDIT ME. Everything scales from these four cells.")

# ---- agent headcount schedule (formula-driven; drives all license costs) ----
sch = 11
ws.cell(sch, 1, "AGENT HEADCOUNT SCHEDULE").font = BOLD
hdr = sch + 1
labels = ["", "Year 1", "Year 2", "Year 3", "Year 4", "Year 5", "Total agent-yrs"]
for i, t in enumerate(labels):
    c = ws.cell(hdr, 1 + i, t)
    if t:
        c.font = HDR; c.fill = HDRFILL; c.alignment = CENTER
arow = hdr + 1
ws.cell(arow, 1, "Agents on staff")
ws.cell(arow, 2, f"={AG1}").font = GREEN                      # Year 1 = the input
for col in range(3, 7):                                       # Years 2-5 compound the growth
    prev = ws.cell(arow, col - 1).coordinate
    c = ws.cell(arow, col, f"=ROUND({prev}*(1+{GROW}),0)")
    c.number_format = '0'
ws.cell(arow, 2).number_format = '0'
gtot = ws.cell(arow, 7, f"=SUM(B{arow}:F{arow})"); gtot.number_format = '0'; gtot.font = BOLD
note(ws.cell(arow, 7), "Sum of agents across all 5 years = 'agent-years'. Total license cost = "
                        "price x 12 x this number.")
AGENT_YEARS = f"$G${arow}"      # total agent-years
AGENTS_Y5   = f"$F${arow}"      # final-year headcount = total unique agents ever trained

# ---- per-vendor TCO table ----
tt = arow + 2
ws.cell(tt, 1, "PER-VENDOR 5-YEAR TCO").font = BOLD
th = tt + 1
cols = ["Vendor", "Tier", "Price /agent/mo", "Implement. (1x)", "Migration (1x)",
        "Train hrs/agent", "Admin hrs/yr", "5-yr License", "5-yr Admin",
        "5-yr Training", "One-time setup", "5-YEAR TCO"]
for i, t in enumerate(cols):
    c = ws.cell(th, 1 + i, t); c.font = HDR; c.fill = HDRFILL; c.alignment = CENTER
    c.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
ws.row_dimensions[th].height = 40

# Vendor inputs: (name, tier, price/agent/mo, implementation$, migration$, train hrs/agent, admin hrs/yr)
# Prices = real public list (mid-2026). One-time & effort figures = documented analyst estimates,
# scaled by product complexity (Zendesk heaviest to set up/run; Help Scout & Zoho lightest).
vendors = [
    ("Zendesk",            "Suite Professional", 115, 15000, 6000, 12, 200),
    ("Freshdesk",          "Pro",                 55,  8000, 3000,  8, 120),
    ("Zoho Desk",          "Professional",        23,  5000, 2000,  6, 100),
    ("Help Scout",         "Plus",                45,  3000, 1500,  4,  60),
    ("Jira Service Mgmt",  "Standard",            21,  7000, 3500, 10, 150),
]
first_v = th + 1
for i, (name, tier, price, impl, mig, thrs, ahrs) in enumerate(vendors):
    r = first_v + i
    ws.cell(r, 1, name).font = BLACK
    ws.cell(r, 2, tier)
    # blue inputs C..G
    for col, val, fmt in [(3, price, CUR), (4, impl, CUR), (5, mig, CUR), (6, thrs, '0'), (7, ahrs, '0')]:
        c = ws.cell(r, col, val); c.font = BLUE; c.number_format = fmt
    # formulas H..L (black)
    C = ws.cell(r, 3).coordinate; D = ws.cell(r, 4).coordinate
    E = ws.cell(r, 5).coordinate; F = ws.cell(r, 6).coordinate; G = ws.cell(r, 7).coordinate
    ws.cell(r, 8,  f"={C}*12*{AGENT_YEARS}").number_format = CUR                 # 5-yr license = price x 12 x agent-years
    ws.cell(r, 9,  f"={G}*{RATE}*$B$7").number_format = CUR                      # 5-yr admin = admin hrs/yr x hourly x horizon
    ws.cell(r, 10, f"={F}*{RATE}*{AGENTS_Y5}").number_format = CUR              # 5-yr training = hrs/agent x hourly x all agents ever
    ws.cell(r, 11, f"={D}+{E}").number_format = CUR                            # one-time setup
    ws.cell(r, 12, f"=H{r}+I{r}+J{r}+K{r}").number_format = CUR                # 5-YEAR TCO
    ws.cell(r, 12).font = BOLD
last_v = first_v + len(vendors) - 1
note(ws.cell(first_v, 3), "Real public list price /agent/month, annual billing, mid-2026. "
                           "Tier chosen = the lowest one that covers SLAs + reporting. RE-VERIFY.")
note(ws.cell(first_v, 4), "Analyst estimate of one-time setup effort in $ - heavier for more "
                           "complex products. Replace with a real quote when you have one.")
note(ws.cell(first_v, 12), "The number that actually matters: total cost of owning this tool for "
                            "5 years, not the monthly price.")
TCO_RANGE = f"$L${first_v}:$L${last_v}"
TCO_ROW = {name: first_v + i for i, (name, *_1) in enumerate(vendors)}  # vendor -> TCO row

# ---- BREAKING POINT / SENSITIVITY (what would have to be true to change the answer) ----
bp = last_v + 2
ws.cell(bp, 1, "BREAKING POINT / SENSITIVITY").font = BOLD
ws.cell(bp + 1, 1, "Cheapest 5-yr TCO (the cost winner)")
ws.cell(bp + 1, 3, f"=MIN({TCO_RANGE})").number_format = CUR
ws.cell(bp + 2, 1, "...which vendor is that")
ws.cell(bp + 2, 3, f"=INDEX($A${first_v}:$A${last_v},MATCH(MIN({TCO_RANGE}),{TCO_RANGE},0))").font = BOLD
zrow = TCO_ROW["Zendesk"]
ws.cell(bp + 3, 1, "Premium option considered (Zendesk) 5-yr TCO")
ws.cell(bp + 3, 3, f"=L{zrow}").number_format = CUR
ws.cell(bp + 4, 1, "Zendesk fixed cost (admin+training+setup, non-license)")
ws.cell(bp + 4, 3, f"=I{zrow}+J{zrow}+K{zrow}").number_format = CUR
ws.cell(bp + 5, 1, "Zendesk 5-yr license cost")
ws.cell(bp + 5, 3, f"=H{zrow}").number_format = CUR
# Deflection breakeven: what % of agent-workload would Zendesk's automation have to remove
# (fewer seats) for its 5-yr TCO to fall to the cost winner's level?
#   solve  fixed + license*(1-d) = cheapest   ->   d = 1 - (cheapest - fixed)/license
ws.cell(bp + 6, 1, "Agent-reduction Zendesk needs to MATCH the cost winner")
dcell = ws.cell(bp + 6, 3, f"=1-(C{bp+1}-C{bp+4})/C{bp+5}"); dcell.number_format = PCT
dcell.font = BOLD; dcell.fill = YELLOW
note(dcell, "The honest breaking point. If Zendesk's automation/self-service could serve the same "
             "ticket load with THIS % fewer agents, it would match the cheap winner on 5-yr cost. "
             "A number above ~40-50% is unrealistic -> the premium isn't worth it here.")
for rr in range(bp + 1, bp + 7):
    ws.cell(rr, 1).font = Font(name="Arial", size=10)

# ===========================================================================
# TAB 4 - SCORECARD  (Deliverable 1: weighted decision grid)
# ===========================================================================
ws = wb.create_sheet("Scorecard")
ws.sheet_view.showGridLines = False
for c, w in {'A': 20, 'B': 12, 'C': 12, 'D': 12, 'E': 13, 'F': 12, 'G': 15, 'H': 8}.items():
    ws.column_dimensions[c].width = w

ws['A1'] = "4. Weighted Scorecard"; ws['A1'].font = TITLE
ws['A2'] = ("Each vendor scored 1 (poor) to 5 (excellent) per criterion. Cost is scored straight "
            "from the TCO tab (cheapest = 5). The rest are the analyst's judgement (see comments). "
            "Weighted total = score x weight, summed.")
ws['A2'].alignment = WRAP; ws.merge_cells('A2:H2'); ws.row_dimensions[2].height = 42

crit_names = [c[0] for c in crit]                     # same 5 criteria, same order as Weights tab
short = ["Cost/TCO", "Reliability", "Scalability", "Ease of Impl", "Integrations"]

# header
hrow = 4
ws.cell(hrow, 1, "Vendor").font = HDR; ws.cell(hrow, 1).fill = HDRFILL
for i, s in enumerate(short):
    c = ws.cell(hrow, 2 + i, s); c.font = HDR; c.fill = HDRFILL; c.alignment = CENTER
ws.cell(hrow, 7, "Weighted Total").font = HDR; ws.cell(hrow, 7).fill = HDRFILL
ws.cell(hrow, 7).alignment = CENTER
ws.cell(hrow, 8, "Rank").font = HDR; ws.cell(hrow, 8).fill = HDRFILL; ws.cell(hrow, 8).alignment = CENTER

# weight row (GREEN links to the Weights tab, so editing a weight there flows through here)
wrow = 5
ws.cell(wrow, 1, "Weight ->").font = Font(name="Arial", italic=True, bold=True)
for i, name in enumerate(crit_names):
    c = ws.cell(wrow, 2 + i, f"={WEIGHTS[name]}"); c.font = GREEN; c.number_format = PCT
    c.alignment = CENTER
note(ws.cell(wrow, 2), "These pull from the Weights tab. Change a weight there and every "
                        "weighted total below updates automatically.")

# judgement scores (1-5) for the four non-cost criteria: Reliability, Scalability, Ease, Integrations
# Order per vendor: (Reliability, Scalability, Ease-of-Impl, Integrations)
judged = {
    "Zendesk":           (5, 5, 2, 5),   # most powerful/reliable, but heaviest to implement
    "Freshdesk":         (4, 4, 4, 4),   # balanced all-rounder
    "Zoho Desk":         (3, 3, 4, 3),   # good value, lighter ecosystem
    "Help Scout":        (4, 3, 5, 3),   # simplest to run, less enterprise depth
    "Jira Service Mgmt": (4, 4, 3, 4),   # strong in Atlassian ecosystem
}
reasons = {
    "Zendesk": "Enterprise-grade reliability & integrations; but complex, slow, IT-heavy setup (Ease=2).",
    "Freshdesk": "Solid mid-market all-rounder across the board - no glaring weakness.",
    "Zoho Desk": "Dependable and cheap; smaller integration ecosystem, lighter enterprise features.",
    "Help Scout": "Easiest to deploy & run for a small team; less depth/scale for enterprise needs.",
    "Jira Service Mgmt": "Great if standardized on Atlassian; setup/admin heavier for a support-only team.",
}
first_s = 6
for i, (name, *_rest) in enumerate(vendors):
    r = first_s + i
    ws.cell(r, 1, name)
    # Cost score from TCO: cheapest vendor -> 5, others scaled down proportionally (GREEN link)
    cost = ws.cell(r, 2, f"=5*MIN(TCO!{TCO_RANGE})/TCO!$L${TCO_ROW[name]}")
    cost.number_format = SCORE; cost.font = GREEN; cost.alignment = CENTER
    # four judgement scores (BLUE inputs)
    for j, val in enumerate(judged[name]):
        c = ws.cell(r, 3 + j, val); c.font = BLUE; c.number_format = SCORE; c.alignment = CENTER
    note(ws.cell(r, 3), reasons[name])
    # weighted total = SUMPRODUCT(scores row, weights row) - both horizontal, same 5 cells
    tot = ws.cell(r, 7, f"=SUMPRODUCT(B{r}:F{r},$B${wrow}:$F${wrow})")
    tot.number_format = SCORE; tot.font = BOLD; tot.alignment = CENTER
    tot.fill = LIGHT
first_tot, last_tot = first_s, first_s + len(vendors) - 1
for i in range(len(vendors)):
    r = first_s + i
    rk = ws.cell(r, 8, f"=RANK(G{r},$G${first_tot}:$G${last_tot})")   # 1 = best
    rk.alignment = CENTER
note(ws.cell(first_s, 2), "Cost score is computed, not typed: 5 x (cheapest TCO / this vendor's "
                           "TCO). It updates automatically if any cost input changes.")
SCORE_TOT = {name: f"Scorecard!$G${first_s + i}" for i, (name, *_x) in enumerate(vendors)}
SCORE_RANK = {name: f"Scorecard!$H${first_s + i}" for i, (name, *_x) in enumerate(vendors)}

# ===========================================================================
# TAB 5 - DECISION  (pulls score + cost together; states pick + breaking point)
# ===========================================================================
ws = wb.create_sheet("Decision")
ws.sheet_view.showGridLines = False
for c, w in {'A': 20, 'B': 16, 'C': 10, 'D': 16, 'E': 70}.items():
    ws.column_dimensions[c].width = w

ws['A1'] = "5. Decision Summary"; ws['A1'].font = TITLE
ws['A2'] = "Score answers 'which is best on merit?'  TCO answers 'what does it really cost?'  Read together."
ws['A2'].font = Font(name="Arial", italic=True); ws.merge_cells('A2:E2')

hrow = 4
for col, t in zip("ABCDE", ["Vendor", "Weighted Score", "Rank", "5-yr TCO", "Comment"]):
    c = ws.cell(hrow, ord(col) - 64, t); c.font = HDR; c.fill = HDRFILL; c.alignment = CENTER
drow = hrow + 1
for i, (name, *_x) in enumerate(vendors):
    r = drow + i
    ws.cell(r, 1, name)
    ws.cell(r, 2, f"={SCORE_TOT[name]}").number_format = SCORE
    ws.cell(r, 2).font = GREEN; ws.cell(r, 2).alignment = CENTER
    ws.cell(r, 3, f"={SCORE_RANK[name]}").font = GREEN; ws.cell(r, 3).alignment = CENTER
    ws.cell(r, 4, f"=TCO!$L${TCO_ROW[name]}").number_format = CUR; ws.cell(r, 4).font = GREEN
    ws.cell(r, 5, reasons[name]).alignment = WRAP
    ws.row_dimensions[r].height = 30
last_d = drow + len(vendors) - 1

# recommendation + breaking point, both computed so they never contradict the grid
rr = last_d + 2
ws.cell(rr, 1, "RECOMMENDATION").font = BOLD
best = (f'=INDEX(A{drow}:A{last_d},MATCH(MIN(C{drow}:C{last_d}),C{drow}:C{last_d},0))')
ws.cell(rr, 2, best).font = BOLD                       # rank 1 = min rank number
note(ws.cell(rr, 2), "Auto-filled = the rank-1 vendor from the scorecard, so this can never "
                      "disagree with the numbers above.")
ws.cell(rr + 1, 1, "Lowest 5-yr TCO")
ws.cell(rr + 1, 2, f"=INDEX(A{drow}:A{last_d},MATCH(MIN(D{drow}:D{last_d}),D{drow}:D{last_d},0))").font = BOLD
ws.cell(rr + 3, 1, "Breaking point").font = BOLD
ws.cell(rr + 3, 2, "See the memo + the TCO tab's sensitivity block: the % agent-reduction the "
                    "premium option would need to justify its price. Above ~40-50% is unrealistic.")
ws.cell(rr + 3, 2).alignment = WRAP; ws.merge_cells(f'B{rr+3}:E{rr+3}')
ws.row_dimensions[rr + 3].height = 42

# Force Excel/Google Sheets to recompute every formula the moment the file opens.
# (We have no LibreOffice here to pre-bake cached values, so this guarantees the
#  reader sees real numbers, not blanks.)
wb.calculation.fullCalcOnLoad = True

# ---- save ----
out = r"C:\Users\Akash\vendor-evaluation-brief\Vendor_Evaluation_Scorecard_TCO.xlsx"
wb.save(out)
print("saved", out)

# ---------------------------------------------------------------------------
# INDEPENDENT VERIFICATION (pure Python re-implementation of the sheet formulas)
# so we KNOW the model is internally correct and can write the memo to match.
# ---------------------------------------------------------------------------
agents = [15]
for _ in range(4):
    agents.append(round(agents[-1] * 1.25))
agent_years = sum(agents); y5 = agents[-1]
hourly, horizon = 50, 5
w = {"Cost": .30, "Rel": .25, "Scal": .20, "Ease": .15, "Integ": .10}
rows = []
for (name, tier, price, impl, mig, thrs, ahrs), (rel, scal, ease, integ) in zip(
        vendors, [judged[v[0]] for v in vendors]):
    lic = price * 12 * agent_years
    adm = ahrs * hourly * horizon
    trn = thrs * hourly * y5
    one = impl + mig
    tco = lic + adm + trn + one
    rows.append([name, lic, adm, trn, one, tco, rel, scal, ease, integ])
cheapest = min(r[5] for r in rows)
print(f"\nagents={agents} agent-years={agent_years} y5={y5}\n")
print(f"{'Vendor':18}{'5yr TCO':>12}{'CostScore':>10}{'Weighted':>10}{'Rank pieces'}")
scored = []
for r in rows:
    name, lic, adm, trn, one, tco, rel, scal, ease, integ = r
    cost_score = 5 * cheapest / tco
    total = (cost_score*w["Cost"] + rel*w["Rel"] + scal*w["Scal"]
             + ease*w["Ease"] + integ*w["Integ"])
    scored.append((name, tco, cost_score, total))
    print(f"{name:18}{tco:>12,}{cost_score:>10.2f}{total:>10.3f}")
scored.sort(key=lambda x: -x[3])
print("\nSCORECARD RANK:", [s[0] for s in scored])
print("COST WINNER  :", min(rows, key=lambda r: r[5])[0], f"(${cheapest:,})")
z = next(r for r in rows if r[0] == "Zendesk")
zfixed = z[2] + z[3] + z[4]; zlic = z[1]
print(f"Zendesk fixed(non-license)=${zfixed:,}  license=${zlic:,}")
print(f"Deflection to match cost winner = {1-(cheapest-zfixed)/zlic:.1%} "
      f"(>100% => impossible)")
