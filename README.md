# Enterprise Software Vendor Selection & 5-Year TCO Analysis

A worked procurement portfolio project: choosing one help-desk platform from five candidates for a specific company, using a **weighted scorecard**, a **five-year total cost of ownership (TCO) model**, and a **one-page executive recommendation memo**.

Built to show *how* the decision was made, not just *which* vendor won — including the exact conditions under which the recommendation would reverse.

---

## The scenario

> A ~120-person, Series-B e-commerce company. Its 15-agent customer-support team has outgrown a shared Gmail inbox: replies collide, tickets have no owner, SLAs are slipping, and leadership has no reporting. The company is budget-conscious, runs a thin IT/admin team, and expects headcount to roughly double within two years.
>
> **Goal:** choose one help-desk platform that fixes ownership + reporting today and still makes sense at double the size, without a cost or admin blow-up.

**Candidates:** Zendesk (Suite Pro), Freshdesk (Pro), Zoho Desk (Pro), Help Scout (Plus), Jira Service Management (Standard) — all with real, public per-seat pricing (captured mid-2026).

---

## What's in this repo

| File | What it is |
|---|---|
| **`Vendor_Evaluation_Scorecard_TCO.xlsx`** | The model. Six tabs: README, Context, Weights (with justification), TCO, Scorecard, Decision. Every number is a formula off a blue input cell — nothing is hardcoded. |
| **`Recommendation_Memo.docx`** | The one-page executive memo. Leads with the recommendation, then the reasoning, then the breaking-point that reverses it. |
| **`build_workbook.py`** | Python script that regenerates the workbook end-to-end. Independently verifies the model in Python so the memo and the sheet cannot disagree. |
| **`build_memo.py`** | Python script that regenerates the memo, wired to the verified model output. |

---

## Method (the parts worth arguing about)

1. **Business context first.** A one-paragraph scenario at the top of the workbook. Without it, a scorecard cannot be "right" or "wrong" — it can only be internally consistent.
2. **Weights derived from the context.** Cost 30% (budget-conscious), Reliability 25% (customer-facing), Scalability 20% (headcount doubling), Ease of implementation 15% (thin IT team), Integrations 10% (not the binding constraint). Each weight ships with a one-line justification. Anyone can build a scorecard — the reasoning is the deliverable.
3. **Total Cost of Ownership over 5 years**, not list price. Model includes licenses across a growing agent base (~126 agent-years), one-time implementation and data migration, initial training scaled to the final-year headcount, and ongoing admin. This is the single thing that separates a procurement brief from a feature-comparison table.
4. **The score winner and the cost winner are different vendors.** That tension — not a single number — is what the memo is for.
5. **Named breaking point.** The memo ends with the condition that reverses the decision. Example finding: the premium option would need to run on ~109% fewer agents to match the cheapest option on 5-year cost — literally impossible, so the premium can't be justified on price at this scale.

---

## Results (spoiler)

| Vendor | 5-yr TCO | Weighted Score | Rank |
|---|---:|---:|:-:|
| **Help Scout (Plus)** | $95,140 | 3.88 | **1** |
| Jira Service Mgmt (Std) | $98,752 | 3.84 | 2 |
| Zoho Desk (Pro) | $78,176 | 3.75 | 3 |
| Freshdesk (Pro) | $139,360 | 3.64 | 4 |
| Zendesk (Suite Pro) | $267,680 | 3.49 | 5 |

**Recommendation:** Help Scout — best *balance* of low cost and lightest setup for a lean IT team. If pure cost outranks everything else, Zoho Desk is the alternative (~18% cheaper) at the price of a lighter ecosystem.

---

## Reproducing the model

```bash
pip install openpyxl python-docx
python build_workbook.py     # regenerates the .xlsx and prints an independent Python verification
python build_memo.py         # regenerates the .docx from the verified numbers
```

Open the workbook in Excel or Google Sheets; every formula recalculates on open (`fullCalcOnLoad` is set).

**All levers live in the workbook's blue cells** — change the agent count, the growth rate, or a vendor's list price, and every downstream number updates.

---

## Data sources & honesty note

Per-agent list prices are real public pricing captured mid-2026 from vendor pricing pages (Zendesk, Freshdesk, Zoho Desk, Help Scout, Atlassian). Prices change often — **re-verify on the vendor sites before using this for a real decision.**

Implementation, migration, training, and admin figures are the analyst's documented estimates, scaled by product complexity, and are flagged in blue so they can be replaced with real quotes on a live engagement.

---

## Why this exists

A portfolio piece for operations / business / project-management roles that demonstrates:

- Framing a business problem before touching a model
- Deriving evaluation criteria and weights from context, not intuition
- Financial modeling for procurement decisions (TCO, sensitivity, breaking points)
- Communicating the answer on one page for busy readers
- Model discipline: independent verification, formula-driven, all inputs traceable

**Author:** Akash Raj — [LinkedIn](https://www.linkedin.com/in/akash-raj-161382220/) · [GitHub](https://github.com/AkashRaj777)
