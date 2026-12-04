#!/usr/bin/env python3
"""Generate Lavista restaurant premium / business transfer draft for KUBER Asia Limited."""

from datetime import date
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Cm, Pt, RGBColor


OUTPUT_DIR = Path(__file__).resolve().parent
ARTIFACTS = Path("/opt/cursor/artifacts")


def set_run_font(run, name="Times New Roman", size=11, bold=False, italic=False, color=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color is not None:
        run.font.color.rgb = color


def add_para(doc, text, *, size=11, bold=False, italic=False, center=False, space_after=8, space_before=0, first_line=None):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_after = Pt(space_after)
    pf.space_before = Pt(space_before)
    pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    if first_line is not None:
        pf.first_line_indent = Cm(first_line)
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    set_run_font(run, size=size, bold=bold, italic=italic)
    return p


def add_heading_styled(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        set_run_font(run, size=14 if level == 1 else 12, bold=True)
        run.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)
    return h


def add_bullet(doc, text, *, bold_prefix=None, level=0):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.left_indent = Cm(1.25 + level * 0.5)
    if bold_prefix:
        r1 = p.add_run(bold_prefix)
        set_run_font(r1, bold=True)
        r2 = p.add_run(text)
        set_run_font(r2)
    else:
        r = p.add_run(text)
        set_run_font(r)
    return p


def add_numbered(doc, text):
    p = doc.add_paragraph(style="List Number")
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(text)
    set_run_font(r)
    return p


def set_cell_shading(cell, hex_color):
    tc = cell._tePr if hasattr(cell, "_tePr") else cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), hex_color)
    shd.set(qn("w:val"), "clear")
    tcPr.append(shd)


def add_table(doc, headers, rows, col_widths=None):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    hdr = table.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ""
        p = hdr[i].paragraphs[0]
        run = p.add_run(h)
        set_run_font(run, size=10, bold=True)
        set_cell_shading(hdr[i], "D9E2F3")
    for r_idx, row in enumerate(rows):
        cells = table.rows[r_idx + 1].cells
        for c_idx, val in enumerate(row):
            cells[c_idx].text = ""
            p = cells[c_idx].paragraphs[0]
            run = p.add_run(str(val))
            set_run_font(run, size=10)
    if col_widths:
        for row in table.rows:
            for i, w in enumerate(col_widths):
                row.cells[i].width = Cm(w)
    doc.add_paragraph()
    return table


def add_signature_block(doc, party_label, names):
    add_para(doc, party_label, bold=True, space_before=12, space_after=6)
    for name in names:
        add_para(doc, f"Signed by: _______________________________    Name: {name}", space_after=2)
        add_para(doc, "Title / Capacity: _________________________    Date: _______________", space_after=10)
        add_para(doc, "Witness: _________________________________    Name: _______________", space_after=14)


def build():
    doc = Document()
    for section in doc.sections:
        section.top_margin = Cm(2.2)
        section.bottom_margin = Cm(2.2)
        section.left_margin = Cm(2.4)
        section.right_margin = Cm(2.4)

    # Cover / title
    add_para(doc, "DRAFT FOR DISCUSSION — NOT LEGAL ADVICE", size=10, bold=True, center=True, space_after=4)
    add_para(
        doc,
        "This document is a commercial draft prepared for internal negotiation and editing. "
        "It should be reviewed and finalised by a Hong Kong solicitors' firm before execution. "
        "Hong Kong law applies. Parties should obtain independent legal advice.",
        size=9,
        italic=True,
        center=True,
        space_after=18,
    )
    add_para(doc, "KUBER ASIA LIMITED", size=16, bold=True, center=True, space_after=4)
    add_para(doc, "BUSINESS TRANSFER / PREMIUM SALE AGREEMENT", size=14, bold=True, center=True, space_after=4)
    add_para(doc, "(Restaurant Business known as “Lavista”)", size=12, center=True, space_after=4)
    add_para(
        doc,
        "Premises: Observatory Road, Tsim Sha Tsui, Kowloon, Hong Kong",
        size=11,
        center=True,
        space_after=4,
    )
    add_para(doc, f"Draft date: {date.today().isoformat()}  |  Target handover: 1 January 2027", size=10, center=True, space_after=18)

    add_para(doc, "PARTIES", bold=True, space_after=6)
    add_para(
        doc,
        "(1)  Mr. Sharma and Mr. Raj (together, the “Sellers”; and each, a “Seller”), being the current "
        "beneficial owners / operators of the restaurant business known as “Lavista” at Observatory Road, "
        "Tsim Sha Tsui, Hong Kong (the “Business” and the “Premises”).",
        space_after=8,
    )
    add_para(
        doc,
        "(2)  KUBER Asia Limited, a company incorporated under the laws of Hong Kong (Company No.: [●]) "
        "with registered office at [●] (the “Buyer”).",
        space_after=8,
    )
    add_para(
        doc,
        "Authorised representatives of the Buyer for operational handover and day-to-day receipt of the Business "
        "(without prejudice to the Buyer remaining the contracting party): Pradeep Natani and Heena Akhtar "
        "(the “Buyer Representatives”).",
        space_after=8,
    )
    add_para(
        doc,
        "The Sellers and the Buyer are together the “Parties” and each a “Party”.",
        space_after=12,
    )

    # Recitals
    add_heading_styled(doc, "RECITALS", level=1)
    add_para(
        doc,
        "A.  The Sellers currently operate the Business at the Premises under an existing tenancy / lease "
        "at a monthly rent of HK$103,000, with deposits and related utility / equipment deposits aggregating "
        "approximately HK$497,000 (the “Existing Deposits”).",
        space_after=6,
    )
    add_para(
        doc,
        "B.  The Parties have agreed that the Buyer shall acquire the Business as a going concern by way of a "
        "premium / goodwill and assets transfer for a total consideration of HK$840,000 (the “Premium”), "
        "on the terms set out in this Agreement.",
        space_after=6,
    )
    add_para(
        doc,
        "C.  The deal includes transfer / assignment / benefit of all Existing Deposits relating to rent, "
        "electricity, water, dishwasher, coffee machine, POS system and other deposits connected with the "
        "Business and Premises, subject to landlord / utility / supplier consent where required.",
        space_after=6,
    )
    add_para(
        doc,
        "D.  Continuity of trading is a fundamental commercial term: the Business must remain open and "
        "operational from 1 January 2027 (the “Handover Date”) without material interruption.",
        space_after=6,
    )
    add_para(
        doc,
        "E.  The Parties intend that the existing lease arrangements continue through to 31 March 2027 "
        "(or such other date as the landlord agrees), and that a new lease in favour of the Buyer "
        "(or its nominated operating entity) at HK$110,000 per month shall commence from 1 April 2027 "
        "(the “New Lease”).",
        space_after=12,
    )

    add_para(doc, "IT IS AGREED as follows:", bold=True, space_after=10)

    # 1 Definitions
    add_heading_styled(doc, "1.  DEFINITIONS AND INTERPRETATION", level=1)
    defs = [
        ("Assets", "all fixtures, fittings, furniture, kitchen equipment, dishwasher, coffee machine, POS hardware and software licences (to the extent transferable), utensils, décor, signage, and other tangible assets used in the Business as at the Handover Date, as listed in Schedule 1."),
        ("Completion", "completion of the transfer of the Business and Assets on the Handover Date in accordance with Clause 5."),
        ("Employees", "employees of the Business as listed in Schedule 2."),
        ("Existing Lease", "the current tenancy / lease of the Premises under which the Sellers (or their nominee) hold the Premises at monthly rent of HK$103,000."),
        ("Licences", "all licences, permits and approvals required to operate the Business lawfully in Hong Kong, including without limitation any food business licence issued by the Food and Environmental Hygiene Department (FEHD), liquor licence (if any), business registration, and related permits."),
        ("Premium / Consideration", "the total sum of Hong Kong Dollars Eight Hundred and Forty Thousand (HK$840,000) payable by the Buyer to the Sellers under Clause 3."),
        ("Stock", "food, beverage and consumable inventory at the Premises on the Handover Date, to be valued and paid for separately under Clause 3.4 (unless the Parties agree it is included in the Premium)."),
    ]
    for term, meaning in defs:
        add_para(doc, f"“{term}” means {meaning}", space_after=4)
    add_para(doc, "Headings are for convenience only and do not affect interpretation. References to “HK$” are to Hong Kong dollars.", space_after=10)

    # 2 Sale
    add_heading_styled(doc, "2.  SALE AND PURCHASE OF THE BUSINESS", level=1)
    add_para(
        doc,
        "2.1  Subject to the terms of this Agreement, the Sellers sell and the Buyer purchases, with effect from "
        "the Handover Date, the Business as a going concern, together with the Assets, the goodwill of the Business "
        "(including the trading name “Lavista” to the extent owned by the Sellers), the benefit of the Existing Deposits "
        "(subject to Clause 6), and the benefit (so far as transferable) of customer lists, supplier relationships, "
        "social media / online listings, and other intangible rights used exclusively in the Business.",
        space_after=6,
    )
    add_para(
        doc,
        "2.2  Excluded assets and liabilities: unless expressly included, the Buyer does not assume any "
        "pre-Handover Date debts, tax liabilities, litigation, fines, infringement claims, or other liabilities "
        "of the Sellers. The Sellers remain solely responsible for all such pre-Completion liabilities.",
        space_after=6,
    )
    add_para(
        doc,
        "2.3  Title and risk in the Assets pass to the Buyer on Completion, free from encumbrances other than "
        "those disclosed in writing before signing.",
        space_after=10,
    )

    # 3 Payment
    add_heading_styled(doc, "3.  CONSIDERATION AND PAYMENT TERMS", level=1)
    add_para(
        doc,
        "3.1  The total Premium for the Business and Assets (including the benefit of Existing Deposits as "
        "provided in this Agreement) is HK$840,000.",
        space_after=6,
    )
    add_para(doc, "3.2  Payment schedule (time of the essence for each instalment):", space_after=6)

    add_table(
        doc,
        ["Instalment", "Trigger / Due Date", "Percentage", "Amount (HK$)"],
        [
            [
                "First Instalment",
                "On or before [●] December 2026, and in any event before Handover (operations continuity deposit / part payment)",
                "20%",
                "168,000",
            ],
            [
                "Second Instalment",
                "Within [7] Business Days after (a) landlord consent / lease assignment or novation (or New Lease executed as interim arrangement), AND (b) transfer / re-issuance of all material Licences into the Buyer’s (or nominated operator’s) name",
                "30%",
                "252,000",
            ],
            [
                "Third Instalment",
                "On or before 1 February 2027",
                "≈16.67% of total / 1/3 of balance",
                "140,000",
            ],
            [
                "Fourth Instalment",
                "On or before 1 March 2027",
                "≈16.67% of total / 1/3 of balance",
                "140,000",
            ],
            [
                "Final Instalment",
                "On or before 1 April 2027 (balance must be cleared by this date)",
                "≈16.67% of total / 1/3 of balance",
                "140,000",
            ],
            ["TOTAL", "", "100%", "840,000"],
        ],
        col_widths=[3.2, 7.5, 3.2, 2.5],
    )

    add_para(
        doc,
        "3.3  Payment method: all sums shall be paid by telegraphic transfer in cleared funds to the Sellers’ "
        "nominated Hong Kong bank account(s) as set out in Schedule 3, or to an escrow / stakeholders’ account "
        "held by the Buyer’s solicitors (preferred for the Second Instalment and any retained amounts).",
        space_after=6,
    )
    add_para(
        doc,
        "3.4  Stock: on the Handover Date the Parties shall jointly take stock. Unless included in the Premium "
        "by written agreement, Stock shall be paid at cost (supported by invoices) within [7] days after the stocktake. "
        "[Drafting note: confirm whether Stock is included in the HK$840,000.]",
        space_after=6,
    )
    add_para(
        doc,
        "3.5  Set-off and retention: the Buyer may retain or set off against any unpaid instalment: "
        "(a) amounts equal to any Existing Deposit not effectively transferred or refunded for the Buyer’s benefit; "
        "(b) proven pre-Completion debts or claims against the Business that the Buyer is required to discharge to "
        "keep trading; (c) costs of curing Licence / lease defaults caused by the Sellers; and (d) any agreed "
        "retention for warranty claims under Clause 9 (recommended retention: [10%] of Premium until 1 April 2027 "
        "or 90 days after full Licence transfer, whichever is later).",
        space_after=6,
    )
    add_para(
        doc,
        "3.6  Late payment: overdue instalments shall bear interest at [2%] per annum above the HSBC Hong Kong "
        "Dollar Best Lending Rate, calculated daily, without prejudice to other rights.",
        space_after=6,
    )
    add_para(
        doc,
        "3.7  No acceleration of unpaid Premium shall excuse the Sellers from their continuity, lease, Licence "
        "or deposit obligations. If the Sellers fail to complete essential transfers, the Buyer may suspend "
        "further instalments until cured, without being in default.",
        space_after=10,
    )

    # 4 Conditions precedent
    add_heading_styled(doc, "4.  CONDITIONS PRECEDENT (BEFORE HANDOVER TO BUYER REPRESENTATIVES)", level=1)
    add_para(
        doc,
        "4.1  Completion and physical handover to Pradeep Natani and Heena Akhtar (for and on behalf of the Buyer) "
        "is conditional upon the following being satisfied (or waived in writing by the Buyer) on or before "
        "the Handover Date:",
        space_after=6,
    )
    cps = [
        "Execution of this Agreement by all Parties (and, if Sellers are companies / partnerships, board / partner authority).",
        "Delivery of a complete Asset list (Schedule 1) and Employee list (Schedule 2), with payroll, MPF and leave records.",
        "Evidence of Existing Lease, rent receipts, and written confirmation of rent HK$103,000 and Existing Deposits ≈ HK$497,000 broken down by category (rent, electricity, water, dishwasher, coffee machine, POS, others).",
        "Landlord’s written consent in principle to assignment / novation / change of operator, OR a binding side letter confirming continued occupation until 31 March 2027 and New Lease from 1 April 2027 at HK$110,000/month (or other terms acceptable to the Buyer).",
        "Application lodged (and, where practicable, approval obtained) for transfer / new issue of FEHD food business licence and any liquor licence; Sellers to co-operate fully and remain licence-holders of record until transfer completes, while permitting Buyer to operate under transitional arrangements permitted by law.",
        "All material equipment (including dishwasher, coffee machine, POS) being in working order; keys, access cards, alarm codes, passwords, supplier logins delivered.",
        "No material adverse change: Business open, trading normally, no enforcement action by landlord, FEHD, Fire Services, Buildings Department, or Inland Revenue that would prevent continuous operation from 1 January 2027.",
        "Release / disclosure of any hire-purchase, finance, or third-party interest over Assets; Sellers to discharge any encumbrance before Completion unless Buyer agrees to assume it.",
        "Sellers’ confirmation that all utility accounts are current and no disconnection notices are outstanding.",
        "Signed handover checklist (Schedule 4) acknowledging receipt of keys, deposits documentation, and Assets.",
    ]
    for i, item in enumerate(cps, 1):
        add_para(doc, f"4.1.{i}  {item}", space_after=4)

    add_para(
        doc,
        "4.2  If any condition in Clause 4.1 is not satisfied by the Handover Date and is not waived by the Buyer, "
        "the Buyer may: (a) defer Completion; (b) proceed with a price adjustment / retention; or (c) terminate "
        "this Agreement, in which case the First Instalment shall be refunded within [5] Business Days "
        "(less any agreed costs for wilful Buyer breach).",
        space_after=10,
    )

    # 5 Completion / handover
    add_heading_styled(doc, "5.  HANDOVER AND CONTINUOUS OPERATION (1 JANUARY 2027)", level=1)
    add_para(
        doc,
        "5.1  Handover Date: 1 January 2027 (or such other date as the Parties agree in writing).",
        space_after=6,
    )
    add_para(
        doc,
        "5.2  On the Handover Date the Sellers shall deliver quiet possession of the Premises and the Business "
        "to the Buyer Representatives, together with all keys, codes, documents, Licences (originals / copies), "
        "deposit receipts, supplier contacts, employee files, and Assets.",
        space_after=6,
    )
    add_para(
        doc,
        "5.3  Fundamental term — continuous operation: the Sellers warrant and undertake that the Business "
        "shall be capable of, and shall in fact continue, normal restaurant operations from 1 January 2027 "
        "without closure attributable to the Sellers’ acts, omissions, undisclosed liabilities, Licence "
        "suspensions, or landlord disputes existing at Completion. Any breach of this Clause 5.3 is a "
        "material breach entitling the Buyer to damages, retention of unpaid Premium, and/or rescission "
        "as available under Hong Kong law.",
        space_after=6,
    )
    add_para(
        doc,
        "5.4  Between Handover and full Licence / lease transfer, the Sellers shall: (a) maintain all Licences "
        "in good standing; (b) not surrender the Existing Lease without Buyer consent; (c) execute all forms "
        "required by FEHD, landlord, utilities and banks; and (d) act as bare trustee / nominee where necessary "
        "to preserve continuous lawful trading for the Buyer’s benefit.",
        space_after=6,
    )
    add_para(
        doc,
        "5.5  From Handover, day-to-day operating profits and losses (excluding Sellers’ pre-Completion liabilities) "
        "belong to the Buyer. The Sellers shall not withdraw cash, stock or equipment after Handover except as agreed.",
        space_after=10,
    )

    # 6 Deposits and lease
    add_heading_styled(doc, "6.  DEPOSITS, EXISTING LEASE AND NEW LEASE", level=1)
    add_para(
        doc,
        "6.1  The Premium includes the commercial benefit of Existing Deposits of approximately HK$497,000 "
        "(rent and all utility / equipment deposits including electricity, water, dishwasher, coffee machine, POS, etc.). "
        "The Sellers shall procure that such deposits are assigned, transferred, or refunded and re-lodged "
        "so that the Buyer obtains the full economic benefit without paying a second deposit for the same items, "
        "except for any legitimate top-up required for the New Lease rent increase.",
        space_after=6,
    )
    add_para(
        doc,
        "6.2  If any portion of the Existing Deposits is not transferred for the Buyer’s benefit, the Buyer may "
        "deduct the shortfall dollar-for-dollar from any unpaid instalment of the Premium.",
        space_after=6,
    )
    add_para(
        doc,
        "6.3  Existing Lease: monthly rent HK$103,000 until the New Lease start date. Sellers shall not agree "
        "any rent increase, termination, or adverse variation without Buyer’s prior written consent.",
        space_after=6,
    )
    add_para(
        doc,
        "6.4  New Lease: the Parties shall use best endeavours to procure a New Lease (or formal assignment) "
        "in the Buyer’s name commencing 1 April 2027 at HK$110,000 per month, on terms no less favourable "
        "than market and acceptable to the Buyer, including reasonable security of tenure, repair obligations, "
        "and use as a restaurant.",
        space_after=6,
    )
    add_para(
        doc,
        "6.5  Stamp duty / legal costs on lease documents: [to be agreed — typically each party bears its own "
        "solicitors’ costs; stamp duty on lease / assignment as required under the Stamp Duty Ordinance (Cap. 117) "
        "to be allocated in Schedule 5].",
        space_after=10,
    )

    # 7 Licences
    add_heading_styled(doc, "7.  LICENCES AND REGULATORY COMPLIANCE", level=1)
    add_para(
        doc,
        "7.1  The Sellers warrant that all Licences required to operate the Business are valid, in force, "
        "and free from suspension, cancellation proceedings, or unresolved FEHD / Liquor Licensing Board "
        "prosecutions, except as disclosed in Schedule 6.",
        space_after=6,
    )
    add_para(
        doc,
        "7.2  The Sellers shall, at their own cost, promptly execute and submit all applications, transfers, "
        "and supporting documents, and attend inspections, until Licences are in the Buyer’s (or nominated "
        "operator’s) name. The Second Instalment is expressly linked to this milestone (Clause 3.2).",
        space_after=6,
    )
    add_para(
        doc,
        "7.3  Fire safety, ventilation, grease traps, exhaust, and shopfront works: Sellers disclose any "
        "outstanding Buildings Department / Fire Services / FEHD improvement notices. Undisclosed notices "
        "that interrupt trading are a Sellers’ risk and cost.",
        space_after=10,
    )

    # 8 Employees
    add_heading_styled(doc, "8.  EMPLOYEES (EMPLOYMENT ORDINANCE — HONG KONG)", level=1)
    add_para(
        doc,
        "8.1  The Sellers shall provide a full Employee schedule including start dates, wages, MPF contributions, "
        "annual leave, sick leave, and any outstanding claims.",
        space_after=6,
    )
    add_para(
        doc,
        "8.2  Options (select one before signing): (A) Buyer offers re-employment on terms no less favourable, "
        "with Sellers discharging all terminal payments up to Handover; or (B) Sellers terminate lawfully and "
        "pay all Employment Ordinance entitlements, and Buyer hires staff afresh. [Drafting note: Option A "
        "is common for continuous operations — confirm preferred structure.]",
        space_after=6,
    )
    add_para(
        doc,
        "8.3  The Sellers indemnify the Buyer against all pre-Handover employment claims, underpayment of wages, "
        "MPF arrears, and Labour Tribunal claims relating to the period before Completion.",
        space_after=10,
    )

    # 9 Warranties
    add_heading_styled(doc, "9.  SELLERS’ WARRANTIES AND INDEMNITIES", level=1)
    add_para(doc, "9.1  Each Seller jointly and severally warrants to the Buyer that:", space_after=4)
    warranties = [
        "the Sellers have full power and title to sell the Business and Assets;",
        "the financial and deposit figures stated in this Agreement are true and accurate in all material respects;",
        "the Business has been operated in material compliance with Hong Kong law;",
        "there is no pending or threatened litigation, prosecution, or landlord forfeiture notice;",
        "Assets are owned outright (or finance balances disclosed) and are in satisfactory working condition;",
        "no broker fee or third-party commission is payable by the Buyer unless disclosed;",
        "all tax returns relating to the Business up to Completion have been / will be filed and paid by the Sellers;",
        "information given in due diligence is true, complete and not misleading.",
    ]
    for w in warranties:
        add_bullet(doc, w)
    add_para(
        doc,
        "9.2  The Sellers jointly and severally indemnify and hold harmless the Buyer and the Buyer Representatives "
        "against all losses, claims, penalties, and reasonable legal costs arising from breach of warranty, "
        "pre-Completion liabilities, failure to transfer deposits / Licences / lease rights, or interruption of "
        "operations caused by Sellers’ default.",
        space_after=6,
    )
    add_para(
        doc,
        "9.3  Warranty survival: [24] months after Completion (or longer for title, tax, and fraud).",
        space_after=10,
    )

    # 10 Non-compete
    add_heading_styled(doc, "10.  NON-COMPETE AND NON-SOLICITATION", level=1)
    add_para(
        doc,
        "10.1  For [24] months after Completion, neither Seller shall, within [2] kilometres of the Premises "
        "(or within Tsim Sha Tsui), directly or indirectly operate, be interested in, or advise a competing "
        "restaurant / F&B business of a similar nature, or solicit Employees or key suppliers of the Business, "
        "except with Buyer’s prior written consent. [Restraint must be reasonable in scope/time under HK common law "
        "to be enforceable — solicitors to calibrate.]",
        space_after=10,
    )

    # 11 Confidentiality
    add_heading_styled(doc, "11.  CONFIDENTIALITY AND ANNOUNCEMENTS", level=1)
    add_para(
        doc,
        "11.1  Each Party shall keep confidential the terms of this Agreement and non-public Business information, "
        "except as required by law, landlords, regulators, professional advisers, or lenders. Public announcements "
        "require mutual consent (not to be unreasonably withheld).",
        space_after=10,
    )

    # 12 Default
    add_heading_styled(doc, "12.  DEFAULT, TERMINATION AND REMEDIES", level=1)
    add_para(
        doc,
        "12.1  If the Sellers commit a material breach (including failure of continuous operation from 1 January 2027, "
        "failure to co-operate on Licence/lease transfer, or dissipation of Assets/Deposits), the Buyer may suspend "
        "payments, claim damages, seek specific performance / injunctive relief, and/or terminate.",
        space_after=6,
    )
    add_para(
        doc,
        "12.2  If the Buyer fails to pay an instalment when due (other than where validly suspended under this Agreement) "
        "and does not cure within [10] Business Days of written notice, the Sellers may terminate as to unpaid future "
        "obligations and claim the overdue sum with interest, subject to mitigation and accounting for deposits already "
        "enjoyed by Sellers.",
        space_after=6,
    )
    add_para(
        doc,
        "12.3  Rights under this Agreement are cumulative and do not exclude remedies available under Hong Kong law "
        "including damages for loss of bargain and wasted expenditure.",
        space_after=10,
    )

    # 13 Boilerplate
    add_heading_styled(doc, "13.  GENERAL (HONG KONG LAW)", level=1)
    general = [
        "13.1  Governing law: Laws of Hong Kong Special Administrative Region.",
        "13.2  Dispute resolution: exclusive jurisdiction of the courts of Hong Kong. [Optional: HKIAC mediation then litigation.]",
        "13.3  Entire agreement: this Agreement (including Schedules) supersedes prior negotiations, without prejudice to fraud claims.",
        "13.4  Amendments: only in writing signed by the Parties.",
        "13.5  Severability: invalid provisions severed; remainder continues.",
        "13.6  Joint and several liability: Sellers are jointly and severally liable for all Sellers’ obligations.",
        "13.7  Assignment: Buyer may nominate a group company as operating entity; Sellers may not assign without consent.",
        "13.8  Further assurance: each Party shall execute further documents reasonably required to give effect to this Agreement.",
        "13.9  Personal Data (Privacy) Ordinance (Cap. 486): employee and customer personal data transferred only for continuing the Business, with appropriate notices where required.",
        "13.10 Costs: each Party bears its own costs of negotiating this Agreement unless otherwise stated.",
        "13.11 Counterparts: may be signed in counterparts (including PDF / electronic signature recognised under the Electronic Transactions Ordinance (Cap. 553) where applicable).",
        "13.12 Notices: in writing to the addresses in Schedule 3 (email permitted if acknowledged or followed by hard copy).",
        "13.13 Third party rights: Contracts (Rights of Third Parties) Ordinance (Cap. 623) — Buyer Representatives may enforce Clauses relating to handover and indemnity; no other third-party enforcement.",
        "13.14 Language: English version prevails. Chinese translation may be attached for convenience.",
    ]
    for g in general:
        add_para(doc, g, space_after=4)

    add_para(
        doc,
        "IN WITNESS WHEREOF the Parties have executed this Agreement on the date first written above.",
        space_before=14,
        space_after=12,
    )

    add_signature_block(doc, "SIGNED by / for the SELLERS:", ["Mr. Sharma", "Mr. Raj"])
    add_signature_block(
        doc,
        "SIGNED by / for the BUYER: KUBER Asia Limited",
        ["Director / Authorised Signatory: [●]"],
    )
    add_para(doc, "ACKNOWLEDGED (for handover coordination only) by Buyer Representatives:", bold=True, space_before=8)
    add_para(doc, "Pradeep Natani: ________________________  Date: __________", space_after=6)
    add_para(doc, "Heena Akhtar: ___________________________  Date: __________", space_after=16)

    # ========== SCHEDULES ==========
    doc.add_page_break()
    add_heading_styled(doc, "SCHEDULE 1 — ASSETS INCLUDED IN THE PREMIUM", level=1)
    add_para(doc, "(Attach photos / serial numbers. Edit as needed.)", italic=True, space_after=6)
    add_table(
        doc,
        ["Item", "Description / Brand / Serial", "Qty", "Condition", "Notes"],
        [
            ["POS system", "[●]", "1", "[●]", "Software licence transferable? Y/N"],
            ["Coffee machine", "[●]", "1", "[●]", "Deposit included in HK$497k"],
            ["Dishwasher", "[●]", "1", "[●]", "Deposit included in HK$497k"],
            ["Kitchen equipment", "[●]", "[●]", "[●]", ""],
            ["Furniture & fittings", "[●]", "[●]", "[●]", ""],
            ["Air-conditioning / exhaust", "[●]", "[●]", "[●]", "Ownership vs landlord fixture"],
            ["Signage / décor", "Lavista branding", "[●]", "[●]", ""],
            ["Other", "[●]", "[●]", "[●]", ""],
        ],
        col_widths=[3.5, 5, 1.5, 2, 4],
    )

    add_heading_styled(doc, "SCHEDULE 2 — EMPLOYEES", level=1)
    add_table(
        doc,
        ["Name", "Position", "Start date", "Monthly wage (HK$)", "MPF status", "Leave balance"],
        [
            ["[●]", "[●]", "[●]", "[●]", "[●]", "[●]"],
            ["[●]", "[●]", "[●]", "[●]", "[●]", "[●]"],
        ],
        col_widths=[3, 2.5, 2.5, 3, 2.5, 2.5],
    )

    add_heading_styled(doc, "SCHEDULE 3 — PAYMENT & NOTICE DETAILS", level=1)
    add_para(doc, "Sellers’ bank account(s):", bold=True, space_after=4)
    add_para(doc, "Bank: [●]    Account name: [●]    Account no.: [●]    FPS / SWIFT: [●]", space_after=6)
    add_para(doc, "Preferred escrow / stakeholders’ solicitors (Buyer): [●]", space_after=6)
    add_para(doc, "Notices — Sellers: [address / email]", space_after=4)
    add_para(doc, "Notices — Buyer (KUBER Asia Limited): [address / email]", space_after=4)
    add_para(doc, "Buyer Representatives (ops): Pradeep Natani / Heena Akhtar — [phone / email]", space_after=10)

    add_heading_styled(doc, "SCHEDULE 4 — PRE-HANDOVER SIGNING & DELIVERY CHECKLIST", level=1)
    add_para(
        doc,
        "Documents / actions to be signed or delivered BEFORE handing over to Pradeep Natani and Heena Akhtar:",
        space_after=6,
    )
    checklist = [
        "This Business Transfer / Premium Sale Agreement (signed by Sellers and KUBER Asia Limited).",
        "Board resolution / authority of KUBER Asia Limited approving the purchase and nominating Buyer Representatives.",
        "Asset inventory (Schedule 1) initialled by both Parties after physical verification.",
        "Employee list and employment option election (Clause 8) signed.",
        "Existing Deposit breakdown certificate signed by Sellers (rent / electricity / water / dishwasher / coffee machine / POS / others) totalling ≈ HK$497,000, with original receipts / landlord & utility letters attached.",
        "Landlord consent letter / side letter on continued occupation to 31 Mar 2027 and New Lease from 1 Apr 2027 at HK$110,000.",
        "FEHD / liquor licence transfer applications signed; copies of current licences delivered.",
        "Keys, access cards, alarm codes, POS passwords, supplier portals — handover form signed.",
        "Utility account numbers and latest bills (zero arrears confirmation).",
        "List of suppliers, standing orders, and prepaid balances.",
        "Non-compete / confidentiality acknowledgements if executed as separate deeds.",
        "Equipment warranty cards / maintenance contracts assignment forms.",
        "Insurance: Sellers’ policies cancelled from Handover; Buyer’s public liability / property insurance ON RISK from 1 Jan 2027 before opening.",
        "Business registration / name use arrangements confirmed.",
        "Photo / video condition report of Premises on Handover Date (both Parties keep a copy).",
        "Handover acceptance form signed by Pradeep Natani and Heena Akhtar “for and on behalf of KUBER Asia Limited”.",
    ]
    for item in checklist:
        add_bullet(doc, item)

    add_heading_styled(doc, "SCHEDULE 5 — COST AND STAMP DUTY ALLOCATION (DRAFT)", level=1)
    add_table(
        doc,
        ["Item", "Buyer", "Sellers", "Notes"],
        [
            ["Own solicitors’ fees", "Own", "Own", ""],
            ["Stamp duty on lease / assignment", "[●]%", "[●]%", "Cap. 117 — confirm instrument type"],
            ["FEHD / licence fees", "[●]", "[●]", "Transfer fees often Buyer; curing defaults Sellers"],
            ["Broker / introducer", "[●]", "[●]", "Disclose any agency"],
        ],
        col_widths=[5, 2.5, 2.5, 6],
    )

    add_heading_styled(doc, "SCHEDULE 6 — DISCLOSURES BY SELLERS", level=1)
    add_para(doc, "List any known prosecutions, improvement notices, disputes, HP agreements, or exceptions to warranties:", space_after=6)
    add_para(doc, "1. [●]", space_after=4)
    add_para(doc, "2. [●]", space_after=4)
    add_para(doc, "3. None / Nil — if applicable, write “Nil”.", space_after=14)

    # ========== PART B: Payment terms short form ==========
    doc.add_page_break()
    add_heading_styled(doc, "APPENDIX A — SHORT-FORM PAYMENT TERMS SHEET (FOR QUICK REFERENCE)", level=1)
    add_para(doc, "Restaurant: Lavista, Observatory Road, TST, Hong Kong", space_after=4)
    add_para(doc, "Buyer: KUBER Asia Limited    |    Sellers: Mr. Sharma & Mr. Raj", space_after=4)
    add_para(doc, "Premium (goodwill / business transfer): HK$840,000", space_after=4)
    add_para(doc, "Existing rent: HK$103,000/mo    |    Existing deposits (all-in): ≈ HK$497,000 (included in deal benefit)", space_after=4)
    add_para(doc, "New lease from 1 April 2027: HK$110,000/mo", space_after=4)
    add_para(doc, "Handover / operations continue: 1 January 2027", space_after=8)

    add_table(
        doc,
        ["#", "When", "%", "HK$", "Condition"],
        [
            ["1", "December 2026 (before handover)", "20%", "168,000", "Signed agreement; pre-handover conditions on track"],
            ["2", "After lease + all licence transfers", "30%", "252,000", "Landlord + FEHD/liquor (as applicable) completed"],
            ["3", "On/before 1 Feb 2027", "—", "140,000", "Business trading; no unresolved Seller default"],
            ["4", "On/before 1 Mar 2027", "—", "140,000", "As above"],
            ["5", "On/before 1 Apr 2027", "—", "140,000", "Final clearance of Premium"],
        ],
        col_widths=[1.2, 4.5, 1.5, 2.2, 6.5],
    )

    add_para(
        doc,
        "Balance of Premium after First + Second Instalments (HK$420,000) is divided equally over three months "
        "and must be fully cleared by 1 April 2027.",
        space_after=10,
    )

    # ========== PART C: Legal considerations memo ==========
    add_heading_styled(doc, "APPENDIX B — ADDITIONAL PROTECTIONS UNDER HONG KONG PRACTICE (BUYER NOTE)", level=1)
    add_para(
        doc,
        "The following points are commonly considered in Hong Kong restaurant premium / business-transfer deals "
        "to protect a corporate buyer such as KUBER Asia Limited. They are already reflected in the draft clauses "
        "above where possible; confirm each with Hong Kong solicitors before signing:",
        space_after=6,
    )
    tips = [
        "Treat this as a sale of business/assets + goodwill, not a share sale — unless you are buying the Sellers’ company shares (different due diligence and Cap. 622 considerations).",
        "Landlord consent is often the critical path. Do not rely on oral assurances; obtain written consent or a binding side letter before releasing large instalments.",
        "FEHD food business licence is personal — plan the transfer timeline so trading from 1 Jan 2027 remains lawful (transitional operation under Sellers’ licence with written authority is sometimes used; solicitors/FEHD practice must confirm).",
        "Liquor licence (if any) is also personal and can delay Second Instalment — build this into payment conditions.",
        "Deposit assignment: get landlord/utility written confirmation; otherwise retain HK$497,000 equivalent from unpaid Premium.",
        "Use solicitors’ stakeholder / escrow for the Second Instalment until lease + licences are completed.",
        "Employment Ordinance: decide transfer vs terminate-and-rehire; budget for severance / long-service if applicable.",
        "Require Sellers’ tax clearance / undertaking for profits tax and any outstanding IRD issues up to Handover.",
        "Public liability insurance must be in force in Buyer’s name from the first day of operation under Buyer control.",
        "Stamp Duty Ordinance: lease assignment / new tenancy may attract stamp duty — allocate costs clearly.",
        "Personal Data (Privacy) Ordinance: handle staff/customer data transfer carefully.",
        "Joint and several liability of both Mr. Sharma and Mr. Raj — keep both on the signature block.",
        "Non-compete must be reasonable (time/area/scope) to be enforceable in Hong Kong courts.",
        "Photograph meter readings and take a joint condition survey on Handover to avoid later disputes.",
        "If any equipment is on hire-purchase, either clear it before Completion or novate with finance company consent.",
        "Register / protect use of the “Lavista” name and online listings (Google, OpenRice, food platforms) in the handover pack.",
        "Consider a short transitional services period (e.g. 14–30 days) where Sellers assist with suppliers, recipes, and staff handover.",
    ]
    for t in tips:
        add_bullet(doc, t)

    add_para(
        doc,
        "DISCLAIMER: This draft is a commercial template for editing by KUBER Asia Limited. It is not a substitute "
        "for advice from a Hong Kong solicitor. Figures, dates in brackets [●], and optional clauses should be "
        "confirmed before execution.",
        italic=True,
        space_before=12,
        space_after=6,
    )

    out1 = OUTPUT_DIR / "KUBER_Asia_Limited_Lavista_Business_Transfer_Agreement_DRAFT.docx"
    out2 = ARTIFACTS / "KUBER_Asia_Limited_Lavista_Business_Transfer_Agreement_DRAFT.docx"
    doc.save(out1)
    ARTIFACTS.mkdir(parents=True, exist_ok=True)
    doc.save(out2)
    print(f"Wrote: {out1}")
    print(f"Wrote: {out2}")


if __name__ == "__main__":
    build()
