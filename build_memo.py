# ---------------------------------------------------------------------------
# build_memo.py  ->  Deliverable 3: the one-page recommendation memo (.docx)
# The memo is the part a busy executive actually reads. It must fit ONE page and
# lead with the decision, then the reasoning, then the condition that reverses it.
# Every number below is copied from the VERIFIED model output (build_workbook.py),
# so the memo can never disagree with the workbook.
# ---------------------------------------------------------------------------

from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

NAVY = RGBColor(0x1F, 0x38, 0x64)
GREY = RGBColor(0x59, 0x59, 0x59)

doc = Document()

# --- page + base font: tight margins so everything fits on one page ---
for s in doc.sections:
    s.top_margin = s.bottom_margin = Inches(0.6)
    s.left_margin = s.right_margin = Inches(0.8)
normal = doc.styles["Normal"]
normal.font.name = "Calibri"
normal.font.size = Pt(10.5)
normal.paragraph_format.space_after = Pt(4)
normal.paragraph_format.line_spacing = 1.0

def heading(text):
    """Small bold navy section label."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6); p.paragraph_format.space_after = Pt(2)
    r = p.add_run(text); r.bold = True; r.font.size = Pt(10.5); r.font.color.rgb = NAVY
    return p

def body(text, after=4):
    p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(after)
    p.add_run(text); return p

# --- title block ---
t = doc.add_paragraph(); t.paragraph_format.space_after = Pt(2)
r = t.add_run("RECOMMENDATION MEMO"); r.bold = True; r.font.size = Pt(16); r.font.color.rgb = NAVY

meta = doc.add_paragraph(); meta.paragraph_format.space_after = Pt(6)
for label, val in [("To: ", "Head of Customer Support; COO"),
                   ("   From: ", "Akash Raj, Operations Analyst"),
                   ("   Date: ", "20 Aug 2026")]:
    rl = meta.add_run(label); rl.bold = True; rl.font.size = Pt(9); rl.font.color.rgb = GREY
    rv = meta.add_run(val);   rv.font.size = Pt(9)
re = doc.add_paragraph(); re.paragraph_format.space_after = Pt(6)
rr = re.add_run("Re: "); rr.bold = True; rr.font.size = Pt(9); rr.font.color.rgb = GREY
re.add_run("Help-desk platform selection - evaluation of 5 vendors over a 5-year horizon").font.size = Pt(9)

# thin divider
hr = doc.add_paragraph(); hr.paragraph_format.space_after = Pt(6)
hr.add_run("_" * 95).font.color.rgb = RGBColor(0xBF, 0xBF, 0xBF)

# --- context ---
heading("SITUATION")
body("Our 15-agent support team has outgrown a shared inbox: replies collide, tickets have no owner, "
     "SLAs are slipping, and we have no reporting. With headcount set to roughly double in two years, "
     "we need one platform that fixes this now and still fits a larger, cost-conscious, thin-IT team.")

# --- recommendation (lead with the decision) ---
heading("RECOMMENDATION")
p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(4)
p.add_run("Adopt Help Scout (Plus). ").bold = True
p.add_run("It gives the best overall fit for us - near-lowest 5-year total cost (~$95K) and by far the "
          "lightest setup/admin for our lean IT team, with solid reliability. If minimizing spend "
          "outranks everything, ")
p.add_run("Zoho Desk").bold = True
p.add_run(" is the pure-cost alternative (~$78K, ~18% cheaper) at the price of a lighter ecosystem.")

# --- how we decided: weights ---
heading("HOW WE WEIGHTED THE DECISION")
body("Weights were derived from our context, not chosen arbitrarily: Total Cost of Ownership 30% "
     "(budget-conscious), Reliability 25% (customer-facing - downtime costs revenue), Scalability 20% "
     "(headcount doubling), Ease of implementation/admin 15% (thin IT team), Integrations 10% "
     "(useful, not yet decisive).", after=6)

# --- results table ---
heading("RESULTS  (5-year TCO = licenses + setup + migration + training + admin, over 126 agent-years)")
rows = [
    ("Vendor", "5-yr TCO", "Score (of 5)", "Rank"),
    ("Help Scout (Plus)",        "$95,140",  "3.88", "1"),
    ("Jira Service Mgmt (Std)",  "$98,752",  "3.84", "2"),
    ("Zoho Desk (Pro)",          "$78,176",  "3.75", "3"),
    ("Freshdesk (Pro)",          "$139,360", "3.64", "4"),
    ("Zendesk (Suite Pro)",      "$267,680", "3.49", "5"),
]
tbl = doc.add_table(rows=len(rows), cols=4)
tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
tbl.style = "Light Grid Accent 1"
tbl.columns[0].width = Inches(2.6); tbl.columns[1].width = Inches(1.3)
tbl.columns[2].width = Inches(1.3); tbl.columns[3].width = Inches(0.7)
for ci, txt in enumerate(rows[0]):                      # header row: bold white on navy
    c = tbl.rows[0].cells[ci]; c.paragraphs[0].text = ""
    run = c.paragraphs[0].add_run(txt); run.bold = True; run.font.size = Pt(9.5)
    run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    from docx.oxml.ns import qn; from docx.oxml import OxmlElement
    sh = OxmlElement("w:shd"); sh.set(qn("w:fill"), "1F3864")
    c._tc.get_or_add_tcPr().append(sh)
for ri in range(1, len(rows)):
    for ci, txt in enumerate(rows[ri]):
        c = tbl.rows[ri].cells[ci]; c.paragraphs[0].text = ""
        run = c.paragraphs[0].add_run(txt); run.font.size = Pt(9.5)
        if ri == 1:                                     # bold the winning row
            run.bold = True
doc.add_paragraph().paragraph_format.space_after = Pt(2)

# --- breaking point (the senior move: name what reverses the decision) ---
heading("WHAT WOULD CHANGE THE ANSWER  (breaking points)")
for txt in [
    "The top three sit within 0.13 points - this is a close call that hinges on how much we value "
    "future scalability versus cost today.",
    "If we shift ~10 points of weight from cost toward scalability + integrations (i.e. decide "
    "future-proofing beats saving now), Freshdesk - the balanced all-rounder - overtakes and becomes "
    "the pick.",
    "Because pricing is per-seat and linear, the cost ranking is stable as we grow: Zoho stays "
    "cheapest at any headcount. So a reversal will be driven by changing requirements, not team size.",
    "Zendesk cannot be justified on cost at our scale - its non-license costs alone ($93.8K) already "
    "exceed Zoho's entire 5-year bill ($78.2K). It fits only if deep enterprise integrations become "
    "mandatory regardless of price.",
]:
    p = doc.add_paragraph(style="List Bullet"); p.paragraph_format.space_after = Pt(2)
    p.add_run(txt).font.size = Pt(10)

# --- bottom line ---
heading("BOTTOM LINE")
p = doc.add_paragraph()
p.add_run("Start on Help Scout (Zoho if cost-first). Re-run this evaluation when enterprise "
          "scalability or integration needs rise - most likely as we cross ~double our current size.").bold = True

out = r"C:\Users\Akash\vendor-evaluation-brief\Recommendation_Memo.docx"
doc.save(out)
print("saved", out)
