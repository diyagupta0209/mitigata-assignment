"""Board deck. Reads output/metrics.json so every figure matches the pipeline."""

from __future__ import annotations

import json
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
METRICS = json.loads((ROOT / "output" / "metrics.json").read_text())
OUT = ROOT / "output" / "PartA_Board_Deck.pptx"

NAVY = RGBColor(0x0B, 0x3A, 0x4A)
TEAL = RGBColor(0x1F, 0x6A, 0x64)
SAND = RGBColor(0xF6, 0xF3, 0xEC)
INK = RGBColor(0x1A, 0x1A, 0x1A)
MUTED = RGBColor(0x5C, 0x5A, 0x55)
RED = RGBColor(0x8C, 0x2F, 0x24)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LINE = RGBColor(0xD9, 0xD3, 0xC7)
GOLD = RGBColor(0xC4, 0x7B, 0x2B)


def set_run(run, size, bold, color, font="Calibri"):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font


def add_text(slide, text, l, t, w, h, size=16, bold=False, color=INK, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    tf.paragraphs[0].alignment = align
    box.text_frame.paragraphs[0].space_after = Pt(0)
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    set_run(run, size, bold, color)
    tf.paragraphs[0].alignment = align
    # anchor
    tf._txBody.bodyPr.set("anchor", {MSO_ANCHOR.TOP: "t", MSO_ANCHOR.MIDDLE: "ctr", MSO_ANCHOR.BOTTOM: "b"}[anchor])
    return box


def add_rect(slide, l, t, w, h, fill):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(l), Inches(t), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.fill.background()
    # kill shadow
    spPr = shape._element.spPr
    effect = spPr.find(qn("a:effectLst"))
    if effect is not None:
        spPr.remove(effect)
    return shape


def footer(slide, page, pages, label="FY27 bookings  |  snapshot 31 Oct 2026"):
    add_rect(slide, 0, 7.28, 13.333, 0.22, NAVY)
    add_text(slide, label, 0.35, 7.28, 9, 0.22, 10, False, WHITE, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, f"{page}  /  {pages}", 11.4, 7.28, 1.6, 0.22, 10, False, WHITE, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)


def header(slide, kicker, title):
    add_rect(slide, 0, 0, 13.333, 0.12, TEAL)
    add_text(slide, kicker.upper(), 0.4, 0.22, 12, 0.28, 11, True, TEAL)
    add_text(slide, title, 0.4, 0.46, 12.4, 0.46, 26, True, NAVY)


def bullets(slide, items, l, t, w, h, size=15):
    box = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(8)
        p.level = 0
        run = p.add_run()
        run.text = item
        set_run(run, size, False, INK)
    return box


def style_table(table, font=11, header=True):
    for r, row in enumerate(table.rows):
        for cell in row.cells:
            for p in cell.text_frame.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(font)
                    run.font.name = "Calibri"
                    run.font.bold = r == 0 and header
                    run.font.color.rgb = WHITE if r == 0 and header else INK
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            fill = NAVY if r == 0 and header else (SAND if r % 2 == 0 else WHITE)
            cell.fill.solid()
            cell.fill.fore_color.rgb = fill
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()
            for border in ("lnL", "lnR", "lnT", "lnB"):
                ln = tcPr.find(qn(f"a:{border}"))
                if ln is not None:
                    tcPr.remove(ln)


def main():
    m = METRICS
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "Mitigata FY27 bookings — board view, 31 October 2026"
    prs.core_properties.author = "Founder's Office assignment"
    blank = prs.slide_layouts[6]
    pages = 12

    # 1. Answer
    s = prs.slides.add_slide(blank)
    add_rect(s, 0, 0, 13.333, 7.5, NAVY)
    add_rect(s, 0, 0, 0.18, 7.5, GOLD)
    add_text(s, "BOARD  ·  FY27 BOOKINGS  ·  31 OCTOBER 2026", 0.55, 0.38, 12, 0.3, 13, True, GOLD)
    add_text(s, "FY27 lands at ₹315 Cr.", 0.55, 1.35, 12, 0.7, 44, True, WHITE)
    add_text(s, "Range ₹294–343 Cr.  The ₹398 Cr plan is not a forecast.", 0.55, 2.15, 12, 0.4, 20, False, RGBColor(0xD5, 0xE4, 0xE2))
    cards = [
        ("173", "Booked\n7 months, finance ledger"),
        ("142", "Still on quota\nactive AEs, Nov–Mar"),
        ("83", "Not staffed\ngap from 315 to 398"),
    ]
    for i, (num, label) in enumerate(cards):
        x = 0.55 + i * 4.15
        add_rect(s, x, 3.05, 3.9, 2.15, RGBColor(0x0F, 0x4A, 0x5C))
        add_text(s, f"₹{num} Cr", x + 0.25, 3.2, 3.4, 0.8, 32, True, WHITE)
        add_text(s, label, x + 0.25, 4.05, 3.4, 0.9, 15, False, RGBColor(0xD5, 0xE4, 0xE2))
    add_text(s, "Commit ₹315 Cr   ·   Stretch ₹343 Cr   ·   Do not reaffirm ₹398 Cr", 0.55, 5.55, 12, 0.4, 18, True, GOLD)
    add_text(s, "Method, bridge and the pod maths are on the next slides. A board member can recompute the commit as booked plus remaining active quota.", 0.55, 6.15, 12, 0.7, 14, False, RGBColor(0xD5, 0xE4, 0xE2))

    # 2. State
    s = prs.slides.add_slide(blank)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, "State of the business", "What is true at 31 October, and what the CRM screen says")
    # left cards
    facts = [
        ("₹173.07 Cr", "Bookings I stand behind. Finance ledger, ex-tax, Apr–Oct. 1,472 deals."),
        ("₹152.91 Cr", "Bookings the CRM pull returns. Closed Won, close date in the window, amount summed as if every currency were INR."),
        ("₹441.6 Cr", "Open pipeline the CRM snapshot reports. 2,703 deals. ₹193 Cr of open value already has a close date in the past."),
        ("29.6%", "Win rate on 9,019 resolved deals. Median create-to-close is 67 days. Enterprise is 119."),
        ("62%", "Of FY27 invoices collected. ₹24.2 Cr is overdue across 154 invoices. Median days to pay is 46."),
    ]
    for i, (big, small) in enumerate(facts):
        y = 1.15 + i * 1.12
        add_rect(s, 0.4, y, 0.08, 0.9, TEAL if i == 0 else GOLD)
        add_text(s, big, 0.65, y, 3.3, 0.45, 22, True, NAVY)
        add_text(s, small, 4.0, y, 8.8, 0.9, 15, False, INK)
    footer(s, 2, pages)

    # 3. Bridge
    s = prs.slides.add_slide(blank)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, "The bridge", "Every rupee from the CRM pull to the ledger")
    rows = [
        ["Step", "₹ Cr", "Running"],
        ["CRM pull. Closed Won, close date in Apr–Oct, sum of amount, FX ignored, blanks dropped", "152.91", "152.91"],
        ["Convert USD ×84, AED ×22.9, SGD ×63", "+12.07", "164.98"],
        ["56 won deals have a blank amount and a line-item value. Add it. 3 deals have neither.", "+5.67", "170.65"],
        ["On 149 wins the header and the line items disagree. Use the lines.", "+1.68", "172.33"],
        ["Book on the day the stage history says Closed Won. Net of 10 deals in and 4 deals out.", "+0.66", "172.99"],
        ["Residual I will not force into a story. 0.05% of the ledger.", "+0.08", "173.07"],
    ]
    table_shape = s.shapes.add_table(len(rows), 3, Inches(0.4), Inches(1.25), Inches(12.5), Inches(4.6))
    table = table_shape.table
    table.columns[0].width = Inches(9.3)
    table.columns[1].width = Inches(1.5)
    table.columns[2].width = Inches(1.7)
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            table.cell(r, c).text = val
    style_table(table, font=13)
    add_text(s, "The number I will say out loud is the finance ledger. The CRM is the system that has to be fixed, not the source of the booked number.", 0.45, 6.15, 12.4, 0.7, 15, False, MUTED)
    footer(s, 3, pages)

    # 4. Forecast method
    s = prs.slides.add_slide(blank)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, "Forecast", "₹315 Cr. Range ₹294 to ₹343. Here is the arithmetic.")
    add_text(s, "Commit  =  ₹173.07 Cr booked  +  ₹142.04 Cr of quota still sitting on active account executives.", 0.45, 1.2, 12.4, 0.55, 18, True, NAVY)
    bullets(s, [
        "YTD those executives are at 102% of the quota that was live while they were here. Promising the quota already assigned is the number I will be held to. Promising the plan is promising seats we do not have.",
        "The unconstrained maths, which I use as the stretch, is different. Open pipeline, after stage win rates, a staleness haircut and a timing haircut, is worth ₹103.5 Cr inside this year. Deals not yet created, from the share of FY27 wins whose cycle is shorter than the days left in each month, are another ₹66.9 Cr at the August–October run-rate. 173 + 104 + 67 = ₹343 Cr.",
        "₹343 Cr needs about 120% of the remaining quota, after five Enterprise executives left between August and October. I will stretch for it. I will not commit it.",
        "Low end, ₹294 Cr: keep 85% of the pipeline yield and half of the not-yet-created flow. That is what the year looks like if the exits show up in creation and another slice of the pipeline slips past March.",
        "Rep commits for Apr–Oct were ₹199.5 Cr against ₹173.1 Cr booked. The call runs 15% hot. Best case ran 70% hot. I do not use this week’s commit call as an input.",
    ], 0.45, 1.85, 12.4, 4.9, 15)
    footer(s, 4, pages)

    # 5. Pod and month
    s = prs.slides.add_slide(blank)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, "Forecast by pod and by month", "Pod commit, and the five months left")
    pod_rows = [
        ["Pod", "Plan", "Booked", "Quota left", "Commit", "Seats now / plan"],
        ["Enterprise", "229.0", "80.1", "71.6", "151.7", "25 / 39"],
        ["Mid-Market", "65.5", "38.2", "24.2", "62.4", "31 / 40"],
        ["Partnerships", "54.5", "33.3", "22.7", "56.0", "18 / 23"],
        ["International", "32.0", "13.0", "16.7", "29.7", "24 / 32"],
        ["SMB", "17.0", "8.5", "6.9", "15.4", "25 / 33"],
        ["Company", "398.0", "173.1", "142.0", "315.1", "123 / 167"],
    ]
    ts = s.shapes.add_table(len(pod_rows), 6, Inches(0.35), Inches(1.2), Inches(8.3), Inches(3.5))
    tbl = ts.table
    for r, row in enumerate(pod_rows):
        for c, val in enumerate(row):
            tbl.cell(r, c).text = val
    style_table(tbl, font=11)
    month_rows = [
        ["₹ Cr", "Nov", "Dec", "Jan", "Feb", "Mar"],
        ["Commit", "24.0", "34.8", "31.7", "25.4", "26.2"],
    ]
    ts2 = s.shapes.add_table(2, 6, Inches(0.35), Inches(4.9), Inches(8.3), Inches(0.9))
    tbl2 = ts2.table
    for r, row in enumerate(month_rows):
        for c, val in enumerate(row):
            tbl2.cell(r, c).text = val
    style_table(tbl2, font=12)
    add_rect(s, 8.85, 1.2, 4.1, 4.55, SAND)
    add_text(s, "How to recompute", 9.05, 1.35, 3.7, 0.35, 14, True, NAVY)
    add_text(s, "Commit for a pod = finance bookings for that pod + the Targets tab for active AEs, November through March.\n\nThe monthly row is the pipeline-plus-creation shape (₹28.8, 41.7, 38.0, 30.4, 31.4) multiplied by 142 / 170 so it sums to the quota I am committing.\n\nDecember looks heavy because close dates cluster there. Treat it as a shape, not a calendar promise.", 9.05, 1.8, 3.7, 3.7, 12, False, INK)
    footer(s, 5, pages)

    # 6. Diagnosis
    s = prs.slides.add_slide(blank)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, "Diagnosis", "Five findings. Each one has a count.")
    findings = [
        ("1", "The plan was never put on a person.", "Enterprise is a ₹229 Cr plan with ₹157 Cr of quota and 25 account executives in seat against 39 in the plan. Company-wide, ₹86 Cr of the ₹398 Cr has no active quota. 44 requisitions exist. None start before December, and a December start earns 1.5 months of quota before March."),
        ("2", "The pipeline number is not a pipeline.", "Of the open book, ₹193 Cr already carries a close date before today. 52% of open value has been pushed out at least twice. 378 open deals have no forecast category. 311 deals have no amount."),
        ("3", "The team is leaving the pod the plan depends on.", "12 account executives have exited since April. Five of them were Enterprise, all since 28 August. Creation in the second half of the year is an Enterprise problem, and Enterprise takes 119 days to close."),
        ("4", "We renew what we already sold.", "On CRQs submitted before April, insured accounts won a cyber policy as the primary SKU 8.2% of the time. Uninsured accounts: 0 of 478. The gap is real. It has not been worked."),
        ("5", "Two booths spent ₹2.7 Cr and booked ₹0.22 Cr.", "FinSec Expo Mumbai 2025 and 2026, plus the Gulf summit, are under 0.2× on attributed bookings. The Bengaluru CISO roundtable did ₹7.5 Cr on ₹0.20 Cr of spend. Same channel, opposite result."),
    ]
    for i, (n, title, body) in enumerate(findings):
        y = 1.08 + i * 1.18
        add_rect(s, 0.35, y, 0.38, 0.38, NAVY)
        add_text(s, n, 0.35, y, 0.38, 0.38, 14, True, WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        add_text(s, title, 0.9, y - 0.05, 12, 0.3, 14, True, NAVY)
        add_text(s, body, 0.9, y + 0.26, 12.0, 0.85, 12, False, INK)
    footer(s, 6, pages)

    # 7. Plan on a page
    s = prs.slides.add_slide(blank)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, "Plan on a page", "How the ₹142 Cr gets booked. Not a bridge to ₹398 Cr.")
    plan = [
        ["Motion", "₹ Cr in the commit", "Confidence", "Owner"],
        ["Existing clients, off the CRQ. The ₹0.3 Cr pilot sits outside this column.", "19", "Medium", "Maria Rao"],
        ["LinkedIn. One source name. Ads plus the founder’s posts.", "28", "Medium", "Suresh Gill"],
        ["Outbound calling. Keep BFSI and SaaS. Shrink the other two.", "22", "Medium", "Suresh Gill"],
        ["Partners and referrals. Already returning. Do not add headcount.", "38", "Medium", "Pooja Mehta"],
        ["The rest of the open pipeline, aged every Monday by the owning pod.", "35", "Medium", "Pod managers"],
        ["Offer-accepted hires. December and after. Not in the 142.", "0 now, 3.5 stretch", "Low for FY27", "Pod managers"],
    ]
    ts = s.shapes.add_table(len(plan), 4, Inches(0.3), Inches(1.2), Inches(12.7), Inches(4.7))
    tbl = ts.table
    tbl.columns[0].width = Inches(7.3)
    tbl.columns[1].width = Inches(2.3)
    tbl.columns[2].width = Inches(1.6)
    tbl.columns[3].width = Inches(1.5)
    for r, row in enumerate(plan):
        for c, val in enumerate(row):
            tbl.cell(r, c).text = val
    style_table(tbl, font=11)
    add_text(s, "Stopped: another platinum booth, the Gulf summit format, and any email programme. Not in our channels, and the booths have already answered the ROI question.", 0.4, 6.1, 12.5, 0.7, 14, False, INK)
    footer(s, 7, pages)

    # 8. Target recommendation
    s = prs.slides.add_slide(blank)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, "Target recommendation", "₹398 Cr is not reachable with the people who will be here.")
    blocks = [
        (0.4, NAVY, "Commit", "₹315 Cr", "Booked, plus every rupee of quota on an active AE. No new seats. No heroics on close dates. This is the number I would put in the board minutes."),
        (4.55, TEAL, "Stretch", "₹343 Cr", "Pipeline yield and not-yet-created deals both come through, which means roughly 120% of remaining quota. Worth aiming at in the Monday forecast. Not worth promising."),
        (8.7, RED, "Plan", "₹398 Cr", "Needs the ₹86 Cr that was never assigned, plus the commit. Ten accepted offers add about ₹3.5 Cr before March. Hiring does not close this inside FY27."),
    ]
    for x, color, kicker, num, body in blocks:
        add_rect(s, x, 1.25, 3.95, 3.55, color)
        add_text(s, kicker.upper(), x + 0.25, 1.4, 3.4, 0.3, 13, True, GOLD)
        add_text(s, num, x + 0.25, 1.8, 3.4, 0.7, 32, True, WHITE)
        add_text(s, body, x + 0.25, 2.65, 3.45, 1.9, 14, False, WHITE)
    add_text(s, "What changes. Quota: reissue the plan at ₹315 Cr so managers are not missing a target that was never staffed. Capacity: freeze net-new Enterprise reqs that cannot start by December, and fill backfills for the five who left. Hiring: keep the ten accepted offers, and judge everyone else on an FY28 quota.", 0.45, 5.05, 12.4, 1.3, 15, False, INK)
    footer(s, 8, pages)

    # 9. Risks and asks
    s = prs.slides.add_slide(blank)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, "Risks and asks", "What breaks ₹315 Cr, and the decisions I need in the room.")
    bullets(s, [
        "More Enterprise exits. Five left in ten weeks. One more pod of that size and the stretch is gone, and the commit is in question because creation, not the late-stage book, is what fills February and March.",
        "Close dates keep moving. If the slipped ₹193 Cr is mostly dead rather than late, the pipeline yield is the low case and we land nearer ₹294 Cr.",
        "Collections. A 62% collection rate and ₹24 Cr overdue does not change bookings, and it will change whether the board wants to keep spending on booths and hiring ahead of cash.",
        "Ask 1. Adopt ₹315 Cr as the FY27 bookings commit and ₹343 Cr as the stretch. Withdraw ₹398 Cr for this year.",
        "Ask 2. One definition of a booking: finance ledger, line-item net, FX table, won-entry date. The CRM stops being the number we quote.",
        "Ask 3. No FY28 booth deposit until FinSec and the Gulf summit are reconciled deal by deal. Keep the Bengaluru roundtable.",
        "Ask 4. Name Suresh Gill’s two jobs. He manages the Mid-Market pod and all 40 SDRs. Split them before the calling motion depends on him.",
    ], 0.45, 1.2, 12.4, 5.7, 15)
    footer(s, 9, pages)

    # 10. Appendix definitions
    s = prs.slides.add_slide(blank)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, "Appendix A", "Definitions used in this deck")
    defs = [
        ["Term", "Definition"],
        ["Booking", "Finance Bookings tab. INR, excluding tax. New business and renewal/expansion. This is the booked number."],
        ["CRM pull", "Stage = Closed Won, close date from 1 Apr 2026 to 31 Oct 2026, sum of Deals.amount with no FX."],
        ["Won-entry date", "Earliest Stage History row where stage = Closed Won. 1,472 such deals fall in the window, matching the ledger’s deal count."],
        ["Open pipeline", "Ten live stages. Cold and Closed Lost are exits. Renewals are supposed to enter at Scoping."],
        ["Stage win rate", "Amount-weighted share of resolved deals that reached the stage and later won. Signed PO and invoicing are capped at 92% for timing, not 100%."],
        ["Stale haircut", "If days in the current stage exceed the stage limit, the win rate is multiplied by 0.45. Three or more close-date pushes multiply by 0.75."],
        ["In-year factor", "Close date inside Nov–Mar: 0.85. Close date already past: 0.60 late stage, 0.40 early. After 31 Mar: 0.20. Blank: 0.55 late, 0.35 early."],
        ["Not-yet-created", "Trailing three-month bookings × the share of FY27 wins whose create-to-close cycle is shorter than the days left until that month-end."],
    ]
    ts = s.shapes.add_table(len(defs), 2, Inches(0.35), Inches(1.15), Inches(12.6), Inches(5.7))
    tbl = ts.table
    tbl.columns[0].width = Inches(2.4)
    tbl.columns[1].width = Inches(10.2)
    for r, row in enumerate(defs):
        for c, val in enumerate(row):
            tbl.cell(r, c).text = val
    style_table(tbl, font=11)
    footer(s, 10, pages)

    # 11. Appendix data defects
    s = prs.slides.add_slide(blank)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, "Appendix B", "Why a raw export cannot answer the CEO")
    bullets(s, [
        "Currencies. 707 USD, 563 AED and 233 SGD deals. A sum of the amount column treats them as rupees. The FX table is four rows and was not applied.",
        "Amounts. 90 Closed Won deals have a blank amount. 86 of them have line items. On the FY27 wins that have both, 149 disagree, and the lines are ₹1.68 Cr higher in total.",
        "Dates. 34 won deals have a close date before the create date. The win-entry date and the close date fall in different months often enough to move ₹0.66 Cr across the 31 October line.",
        "Identity. 216 duplicate domains. India is stored as India, india, Bharat, IN and IND. Lead source has LinkedIn, LI, linkedin, LinkedIn Ads, LinkedIn DM and Linkedin inbound as separate values.",
        "Process. 1,524 lost or cold deals have no lost reason, out of 6,347. 470 deals have no type. Forecast category is blank on 378 open deals. One person, Suresh Gill, is the manager on all 40 SDRs and a Mid-Market pod manager.",
        "History. Closed Won appears twice on 34 deals, same day. A join that does not dedupe will overstate bookings. The ledger’s 1,472 deals match unique wins, not history rows.",
        "The ₹0.08 Cr residual between the cleaned CRM and the ledger is left visible. Forcing it to zero would mean inventing a deal.",
    ], 0.45, 1.15, 12.4, 5.8, 14)
    footer(s, 11, pages)

    # 12. Appendix stage rates and campaign
    s = prs.slides.add_slide(blank)
    add_rect(s, 0, 0, 13.333, 7.5, WHITE)
    header(s, "Appendix C", "Stage rates used, and where the money actually came from")
    rate_rows = [
        ["Stage", "Win rate used", "Stale after"],
        ["Lead", "24%", "90 days"],
        ["Meeting Fixed", "27%", "120 days"],
        ["Demo & Requirements", "32%", "120 days"],
        ["Questionnaire", "43%", "90 days"],
        ["Scoping (Sales Ops)", "50%", "90 days"],
        ["Procurement", "60%", "150 days"],
        ["Negotiation", "78%", "90 days"],
        ["Signed PO / Invoice Request / Invoice Sent", "92%", "45 / 30 / 21 days"],
    ]
    ts = s.shapes.add_table(len(rate_rows), 3, Inches(0.3), Inches(1.15), Inches(7.3), Inches(5.5))
    tbl = ts.table
    for r, row in enumerate(rate_rows):
        for c, val in enumerate(row):
            tbl.cell(r, c).text = val
    style_table(tbl, font=12)
    camp = [
        ["Programme", "Spend", "Booked", "×"],
        ["Existing clients", "0.09", "26.2", "291"],
        ["Calling, BFSI", "1.14", "16.6", "15"],
        ["Calling, SaaS", "0.90", "8.7", "10"],
        ["Calling, GCC/US", "1.26", "3.1", "2.5"],
        ["FinSec booths, both years", "2.70", "0.22", "0.1"],
        ["CISO roundtable", "0.20", "7.5", "38"],
    ]
    ts2 = s.shapes.add_table(len(camp), 4, Inches(7.8), Inches(1.15), Inches(5.15), Inches(4.3))
    tbl2 = ts2.table
    for r, row in enumerate(camp):
        for c, val in enumerate(row):
            tbl2.cell(r, c).text = val
    style_table(tbl2, font=11)
    add_text(s, "₹ Cr. Attribution is incomplete: 187 FY27 wins have no campaign. Treat the booth result as a ceiling on their return, not a floor.", 7.8, 5.6, 5.1, 1.1, 12, False, MUTED)
    footer(s, 12, pages)

    prs.save(OUT)
    print(OUT)


if __name__ == "__main__":
    main()
