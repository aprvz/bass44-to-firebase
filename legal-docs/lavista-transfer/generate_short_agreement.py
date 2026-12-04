#!/usr/bin/env python3
"""Generate a short / simplified Lavista payment terms agreement for KUBER Asia Limited."""

from datetime import date
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

OUTPUT_DIR = Path(__file__).resolve().parent
ARTIFACTS = Path("/opt/cursor/artifacts")


def set_run_font(run, name="Times New Roman", size=11, bold=False, italic=False):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic


def add_para(doc, text, *, size=11, bold=False, italic=False, center=False, space_after=6, space_before=0):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_after = Pt(space_after)
    pf.space_before = Pt(space_before)
    pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    set_run_font(run, size=size, bold=bold, italic=italic)
    return p


def add_heading_styled(doc, text):
    h = doc.add_heading(text, level=1)
    for run in h.runs:
        set_run_font(run, size=12, bold=True)
        run.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)
    return h


def add_bullet(doc, text):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(3)
    r = p.add_run(text)
    set_run_font(r)
    return p


def set_cell_shading(cell, hex_color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), hex_color)
    shd.set(qn("w:val"), "clear")
    tcPr.append(shd)


def add_table(doc, headers, rows, col_widths=None):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ""
        run = cell.paragraphs[0].add_run(h)
        set_run_font(run, size=10, bold=True)
        set_cell_shading(cell, "D9E2F3")
    for r_idx, row in enumerate(rows):
        for c_idx, val in enumerate(row):
            cell = table.rows[r_idx + 1].cells[c_idx]
            cell.text = ""
            run = cell.paragraphs[0].add_run(str(val))
            set_run_font(run, size=10)
    if col_widths:
        for row in table.rows:
            for i, w in enumerate(col_widths):
                row.cells[i].width = Cm(w)
    doc.add_paragraph()
    return table


def build():
    doc = Document()
    for section in doc.sections:
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.2)
        section.right_margin = Cm(2.2)

    add_para(doc, "DRAFT — FOR DISCUSSION / EDITING  |  Not legal advice", size=9, bold=True, center=True, space_after=2)
    add_para(
        doc,
        "Have a Hong Kong solicitor review before signing. English version; Hong Kong law.",
        size=9,
        italic=True,
        center=True,
        space_after=12,
    )

    add_para(doc, "KUBER ASIA LIMITED", size=14, bold=True, center=True, space_after=2)
    add_para(doc, "SHORT PAYMENT TERMS & BUSINESS HANDOVER AGREEMENT", size=12, bold=True, center=True, space_after=2)
    add_para(doc, "Restaurant “Lavista” — Observatory Road, Tsim Sha Tsui, Hong Kong", size=10, center=True, space_after=2)
    add_para(doc, f"Draft: {date.today().isoformat()}  |  Handover: 1 January 2027", size=10, center=True, space_after=14)

    add_heading_styled(doc, "1. Parties")
    add_para(
        doc,
        "Sellers: Mr. Sharma and Mr. Raj (jointly and severally) — current owners/operators of Lavista "
        "(the “Business”) at the Premises above.",
    )
    add_para(
        doc,
        "Buyer: KUBER Asia Limited (Hong Kong company) — company no. [●], address [●].",
    )
    add_para(
        doc,
        "Buyer’s handover representatives (for receipt only; Buyer remains the contracting party): "
        "Pradeep Natani and Heena Akhtar.",
        space_after=10,
    )

    add_heading_styled(doc, "2. Deal summary")
    add_bullet(doc, "Type of deal: Premium / goodwill + business assets transfer (going concern).")
    add_bullet(doc, "Total Premium: HK$840,000.")
    add_bullet(doc, "Included: Business, fittings/equipment in use, goodwill/name “Lavista” (as owned by Sellers), and benefit of all existing deposits ≈ HK$497,000 (rent, electricity, water, dishwasher, coffee machine, POS and similar).")
    add_bullet(doc, "Existing rent: HK$103,000 per month until New Lease starts.")
    add_bullet(doc, "New Lease: from 1 April 2027 at HK$110,000 per month (Buyer or nominee as tenant, subject to landlord).")
    add_bullet(doc, "Handover Date: 1 January 2027 — Business must stay open and operating from that date.")
    add_para(doc, "Stock on handover: [ ] included in Premium  /  [ ] paid separately at cost (tick one).", space_before=4, space_after=10)

    add_heading_styled(doc, "3. Payment terms (time of the essence)")
    add_table(
        doc,
        ["#", "When", "%", "HK$", "Condition"],
        [
            ["1", "December 2026, before handover", "20%", "168,000", "This Agreement signed"],
            ["2", "After lease + all licence transfers", "30%", "252,000", "Landlord consent/assignment (or New Lease path confirmed) AND FEHD / material licences transferred or re-issued to Buyer/nominee"],
            ["3", "On or before 1 Feb 2027", "—", "140,000", "Business trading; no uncured Seller default"],
            ["4", "On or before 1 Mar 2027", "—", "140,000", "Same"],
            ["5", "On or before 1 Apr 2027", "—", "140,000", "Final clearance of Premium"],
            ["", "TOTAL", "100%", "840,000", ""],
        ],
        col_widths=[1.0, 4.0, 1.4, 2.0, 7.0],
    )
    add_para(
        doc,
        "Pay by bank transfer to Sellers’ account [●] (or Buyer’s solicitors’ stakeholder account for Instalment 2). "
        "Buyer may hold back from unpaid instalments any deposit not transferred, and costs to cure Seller lease/licence defaults.",
        space_after=10,
    )

    add_heading_styled(doc, "4. What must be done before handover")
    add_para(doc, "Before handing keys to Pradeep Natani / Heena Akhtar, Sellers must:", space_after=4)
    add_bullet(doc, "Sign this Agreement (both Sellers).")
    add_bullet(doc, "Give deposit breakdown + receipts for ≈ HK$497,000.")
    add_bullet(doc, "Give current lease papers and rent proof (HK$103,000).")
    add_bullet(doc, "Obtain landlord letter: occupation until 31 Mar 2027 and New Lease from 1 Apr 2027 at HK$110,000 (or formal assignment/consent).")
    add_bullet(doc, "Start FEHD (and liquor, if any) licence transfer; keep licences valid until transfer finishes.")
    add_bullet(doc, "Deliver working equipment, keys, codes, POS/supplier passwords, and utility account details with no arrears.")
    add_bullet(doc, "Confirm Assets are free of finance (or disclose and clear hire-purchase).")
    add_para(
        doc,
        "If the above is not done and Buyer does not waive in writing, Buyer may delay handover, keep a retention, or cancel and get Instalment 1 refunded within 5 business days.",
        space_before=4,
        space_after=10,
    )

    add_heading_styled(doc, "5. Handover & continuous operation")
    add_para(
        doc,
        "On 1 January 2027 Sellers hand over quiet possession of the Premises and Business to the Buyer’s representatives. "
        "Continuous normal trading from that date is a fundamental term. After handover, operating profit/loss belongs to Buyer; "
        "Sellers must not remove cash, stock or equipment. Until lease and licences are fully in Buyer’s name, Sellers must "
        "co-operate and keep lease/licences in good standing for Buyer’s benefit.",
        space_after=10,
    )

    add_heading_styled(doc, "6. Key Seller promises")
    add_bullet(doc, "They own and can sell the Business and listed Assets.")
    add_bullet(doc, "Deposit, rent and licence information given is true.")
    add_bullet(doc, "No hidden debts, prosecutions, landlord forfeiture, or disconnection notices (unless written in the box below).")
    add_bullet(doc, "All pre-handover debts, tax, fines and employment claims stay with Sellers; Sellers indemnify Buyer for those.")
    add_bullet(doc, "For 24 months after handover, Sellers will not run a similar restaurant within 2 km of the Premises (or TST) or poach staff/key suppliers, without Buyer’s written consent.")
    add_para(doc, "Disclosures / exceptions (or write “Nil”): _______________________________________________", space_before=4, space_after=10)

    add_heading_styled(doc, "7. Staff")
    add_para(
        doc,
        "Sellers provide staff list (names, wages, MPF, leave). Chosen option: "
        "[ ] Buyer re-hires staff (Sellers clear all dues up to handover)  /  "
        "[ ] Sellers lawfully terminate and pay Employment Ordinance entitlements; Buyer may hire anew.",
        space_after=10,
    )

    add_heading_styled(doc, "8. Default")
    add_para(
        doc,
        "If Sellers break material terms (including stopping operations from 1 Jan 2027, or failing to help with lease/licence/deposit transfer), "
        "Buyer may pause further payments, claim damages, and/or end this Agreement. "
        "If Buyer misses a due instalment (other than a valid pause) and does not pay within 10 business days of written notice, "
        "Sellers may claim the overdue amount with simple interest at 2% p.a. above HSBC HKD Best Lending Rate.",
        space_after=10,
    )

    add_heading_styled(doc, "9. Law & signing")
    add_para(
        doc,
        "Hong Kong law; Hong Kong courts. This is the whole agreement on these terms. Changes only in writing signed by both sides. "
        "May be signed in counterparts (including PDF). Each party pays its own legal costs unless agreed otherwise. "
        "Stamp duty on lease documents: [Buyer __% / Sellers __%].",
        space_after=14,
    )

    add_para(doc, "SIGNED", bold=True, space_after=8)
    add_para(doc, "Seller — Mr. Sharma: _____________________  Date: __________", space_after=8)
    add_para(doc, "Seller — Mr. Raj: _________________________  Date: __________", space_after=8)
    add_para(doc, "Buyer — KUBER Asia Limited (Director): _____________________  Date: __________", space_after=8)
    add_para(doc, "Handover acknowledged (for Buyer) — Pradeep Natani: _______________  Date: __________", space_after=6)
    add_para(doc, "Handover acknowledged (for Buyer) — Heena Akhtar: ________________  Date: __________", space_after=14)

    add_para(doc, "Quick handover checklist (tick at handover)", bold=True, space_after=4)
    for item in [
        "Keys / access / alarm codes",
        "Deposit receipts & landlord/utility letters",
        "Current licences (copies) + transfer forms lodged",
        "Equipment working (POS, coffee machine, dishwasher, kitchen)",
        "Utility accounts current; meter photos taken",
        "Staff list delivered",
        "Buyer insurance on risk from 1 Jan 2027",
    ]:
        add_para(doc, f"[ ]  {item}", space_after=2)

    add_para(
        doc,
        "Short-form draft for editing by KUBER Asia Limited. Confirm all [●] and tick-boxes before use.",
        italic=True,
        size=9,
        space_before=12,
    )

    out1 = OUTPUT_DIR / "KUBER_Asia_Limited_Lavista_Payment_Terms_SHORT_DRAFT.docx"
    out2 = ARTIFACTS / "KUBER_Asia_Limited_Lavista_Payment_Terms_SHORT_DRAFT.docx"
    ARTIFACTS.mkdir(parents=True, exist_ok=True)
    doc.save(out1)
    doc.save(out2)
    print(f"Wrote: {out1}")
    print(f"Wrote: {out2}")


if __name__ == "__main__":
    build()
