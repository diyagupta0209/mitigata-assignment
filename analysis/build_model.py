"""Capacity and forecast model. Yellow cells on Inputs are the ones a reader changes."""

from pathlib import Path

import xlsxwriter

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "output" / "PartB_Capacity_Model.xlsx"


def main() -> None:
    wb = xlsxwriter.Workbook(OUT)
    yellow = wb.add_format({"bg_color": "#FFF2CC", "border": 1, "num_format": "#,##0"})
    yellow_pct = wb.add_format({"bg_color": "#FFF2CC", "border": 1, "num_format": "0.0%"})
    yellow_n = wb.add_format({"bg_color": "#FFF2CC", "border": 1, "num_format": "0.00"})
    label = wb.add_format({"bold": True})
    header = wb.add_format({"bold": True, "bg_color": "#0B3A4A", "font_color": "white", "border": 1})
    num = wb.add_format({"num_format": "#,##0", "border": 1})
    cr = wb.add_format({"num_format": "0.00", "border": 1})
    text = wb.add_format({"border": 1, "text_wrap": True, "valign": "top"})
    section = wb.add_format({"bold": True, "font_size": 14, "font_color": "#0B3A4A"})
    note = wb.add_format({"italic": True, "font_color": "#5C5A55", "text_wrap": True})

    inp = wb.add_worksheet("Inputs")
    inp.set_column("A:A", 62)
    inp.set_column("B:B", 22)
    inp.set_column("C:C", 78)
    inp.write("A1", "Change the yellow cells. Everything else in this workbook reads them.", section)
    inp.write("A2", "Figures are INR unless the row says Cr. Snapshot 31 Oct 2026. FY27 is Apr 2026–Mar 2027.", note)

    rows = [
        (4, "Finance bookings, Apr–Oct 2026 (INR)", 1730727640, "From the Finance Bookings tab, FY27. This is the booked number."),
        (5, "Remaining quota on active AEs, Nov–Mar (INR)", 1420380000, "Targets tab, role = Account Executive, status = Active, month after Oct 2026."),
        (6, "Forward quota attainment you want to underwrite", None, "1.00 means they hit the quota already on their heads. YTD actual was 1.017."),
        (7, "Open-pipeline expected value (INR)", 1035148205, "Stage rate × staleness × pushes × in-year factor. See Stage rates."),
        (8, "Not-yet-created flow (INR)", 668752000, "Trailing 3-month run-rate × short-cycle share, summed over Nov–Mar."),
        (9, "Low-case pipeline keep", None, "Share of the pipeline yield kept in the low case."),
        (10, "Low-case creation keep", None, "Share of the not-yet-created flow kept in the low case."),
        (11, "Offer-accepted hire contribution (INR)", 35205000, "Ten accepted offers. Ramp 0/25/50/75. About ₹3.5 Cr. Not in the commit."),
        (12, "Board plan (INR)", 3980000000, "Annual Plan, FY27, all pods."),
    ]
    inp.write("A3", "Input", header)
    inp.write("B3", "Value", header)
    inp.write("C3", "Where it comes from", header)
    for r, name, value, where in rows:
        inp.write(f"A{r}", name, label)
        if r == 6:
            inp.write_number(f"B{r}", 1.0, yellow_pct)
        elif r in (9, 10):
            inp.write_number(f"B{r}", 0.85 if r == 9 else 0.50, yellow_pct)
        else:
            inp.write_number(f"B{r}", value, yellow)
        inp.write(f"C{r}", where, text)

    inp.write("A14", "Commit (INR)", label)
    inp.write_formula("B14", "=B4+B5*B6", num)
    inp.write("C14", "Booked + remaining quota × the attainment you underwrite.", text)
    inp.write("A15", "Commit (₹ Cr)", label)
    inp.write_formula("B15", "=B14/10000000", cr)
    inp.write("A16", "Stretch (INR)", label)
    inp.write_formula("B16", "=B4+B7+B8", num)
    inp.write("C16", "Booked + pipeline yield + not-yet-created. Ignores the quota ceiling.", text)
    inp.write("A17", "Stretch (₹ Cr)", label)
    inp.write_formula("B17", "=B16/10000000", cr)
    inp.write("A18", "Low (INR)", label)
    inp.write_formula("B18", "=B4+B7*B9+B8*B10", num)
    inp.write("A19", "Low (₹ Cr)", label)
    inp.write_formula("B19", "=B18/10000000", cr)
    inp.write("A20", "Gap from commit to the plan (₹ Cr)", label)
    inp.write_formula("B20", "=(B12-B14)/10000000", cr)
    inp.write("A21", "Stretch plus accepted hires (₹ Cr)", label)
    inp.write_formula("B21", "=(B16+B11)/10000000", cr)
    inp.write("A23", "Do not type over the formulas in column B from row 14 down. Type over the yellow cells only.", note)

    pods = wb.add_worksheet("Pods")
    pods.set_column("A:A", 24)
    pods.set_column("B:H", 18)
    headers = ["Pod", "Plan INR", "Booked INR", "Quota left INR", "Active AEs", "Planned AEs", "Commit INR", "Commit ₹ Cr"]
    for c, h in enumerate(headers):
        pods.write(0, c, h, header)
    data = [
        ("Enterprise Pod", 2290000000, 800685000, 716340000, 25, 39),
        ("Mid-Market Pod", 655000000, 382070000, 241590000, 31, 40),
        ("Partnerships Pod", 545000000, 333380000, 226580000, 18, 23),
        ("International Pod", 320000000, 129993000, 166520000, 24, 32),
        ("SMB Pod", 170000000, 84600000, 69350000, 25, 33),
    ]
    for i, (pod, plan, booked, left, aes, planned) in enumerate(data, start=1):
        pods.write(i, 0, pod, text)
        pods.write_number(i, 1, plan, yellow)
        pods.write_number(i, 2, booked, yellow)
        pods.write_number(i, 3, left, yellow)
        pods.write_number(i, 4, aes, yellow_n)
        pods.write_number(i, 5, planned, yellow_n)
        pods.write_formula(i, 6, f"=C{i+1}+D{i+1}*Inputs!$B$6", num)
        pods.write_formula(i, 7, f"=G{i+1}/10000000", cr)
    pods.write(6, 0, "Company", label)
    for col in ("B", "C", "D", "E", "F", "G"):
        pods.write_formula(6, ord(col) - 65, f"=SUM({col}2:{col}6)", num if col != "E" and col != "F" else yellow_n)
    pods.write_formula(6, 7, "=G7/10000000", cr)
    pods.write("A9", "Booked figures are rounded to the nearest thousand from the ledger. The company commit on Inputs uses the unrounded ledger and the unrounded quota, so it will not match this page to the rupee. Use Inputs for the number you say out loud.", note)
    pods.write("A11", "Enterprise is the whole miss. 25 AEs against a plan of 39, and ₹229 Cr of plan against ₹157 Cr of full-year quota.", note)

    rates = wb.add_worksheet("Stage rates")
    rates.set_column("A:A", 42)
    rates.set_column("B:D", 22)
    for c, h in enumerate(["Stage", "Amount-weighted win rate", "Stale after (days)", "In-year factor if close date is inside Nov–Mar"]):
        rates.write(0, c, h, header)
    stages = [
        ("Lead", 0.243, 90),
        ("Meeting Fixed", 0.266, 120),
        ("Demo & Requirements", 0.317, 120),
        ("Questionnaire", 0.428, 90),
        ("Scoping (Sales Ops)", 0.502, 90),
        ("Procurement", 0.603, 150),
        ("Negotiation", 0.782, 90),
        ("Signed PO Received", 0.92, 45),
        ("Invoice Request", 0.92, 30),
        ("Invoice Sent", 0.92, 21),
    ]
    for i, (name, rate, days) in enumerate(stages, start=1):
        rates.write(i, 0, name, text)
        rates.write_number(i, 1, rate, yellow_pct)
        rates.write_number(i, 2, days, yellow_n)
        rates.write_number(i, 3, 0.85, yellow_pct)
    rates.write("A13", "Resolved-deal history, amount-weighted. Signed PO and both invoice stages are capped at 92% because a historical 100% has no room for a deal that dies after the snapshot. Stale deals are multiplied by 0.45 in the pipeline code. Three or more close-date pushes multiply by 0.75.", note)
    rates.set_row(12, 48)

    motion = wb.add_worksheet("Motions")
    motion.set_column("A:A", 55)
    motion.set_column("B:E", 24)
    for c, h in enumerate(["Motion", "Rupees in the commit (INR)", "Confidence", "Owner", "Notes"]):
        motion.write(0, c, h, header)
    motions = [
        ("Existing clients off the CRQ, hold the engine", 190000000, "Medium", "Maria Rao", "C20 did ₹26.2 Cr in seven months on ₹9 lakh. Five more months at that pace is about ₹19 Cr and is already inside the quota."),
        ("Existing clients, top-50 pilot, incremental only", 3140000, "Low", "Maria Rao", "10% close on the top 50 at the median price of the recommended SKU. Historical uninsured cyber close was ~0. This is a test, not a forecast."),
        ("LinkedIn, ads plus founder organic", 280000000, "Medium", "Suresh Gill", "Part of the ₹142 Cr, not on top of it."),
        ("Outbound calling, BFSI and SaaS kept", 220000000, "Medium", "Suresh Gill", "Shrink manufacturing and GCC/US. Those two returned 2.5–3.6× on spend. BFSI returned 15×."),
        ("Partners and referrals", 380000000, "Medium", "Pooja Mehta", "Already in the Partnerships quota. Do not build a parallel team."),
        ("Offer-accepted hires", 0, "Low for FY27", "Pod managers", "₹3.5 Cr shows up only in the stretch. A December start is at 0%, 25%, 50%, 75%."),
    ]
    for i, row in enumerate(motions, start=1):
        for c, val in enumerate(row):
            fmt = num if c == 1 else text
            if c == 1:
                motion.write_number(i, c, val, yellow)
            else:
                motion.write(i, c, val, text)
    motion.write("A9", "Do not add the motion rows. They are the mix inside the commit, except the ₹0.31 Cr pilot, which is the only incremental rupee I will claim above the quota maths, and only as a test.", note)
    motion.set_row(8, 32)

    how = wb.add_worksheet("How to read")
    how.set_column("A:A", 120)
    how.write("A1", "How to read this model", section)
    lines = [
        "The commit is booked money plus the quota already given to account executives who are still employed, times the attainment you are willing to sign.",
        "Default attainment is 100%. Year to date it has been 101.7% of active quota. Leave it at 100% unless you have a reason.",
        "The stretch ignores quota and adds the pipeline yield to the not-yet-created flow. It is about ₹343 Cr. It requires roughly 120% of remaining quota. I will run the Monday meeting against it. I will not put it in the minutes as the commit.",
        "The low case keeps 85% of the pipeline and half of the creation flow. Edit those two yellow percents.",
        "Pod quotas on the Pods sheet are rounded. The Inputs sheet holds the unrounded totals used in the deck: ₹173.07 Cr booked and ₹142.04 Cr of quota left.",
        "Nothing on this sheet creates the ₹398 Cr plan. The gap cell is the point.",
    ]
    for i, line in enumerate(lines, start=3):
        how.write(f"A{i}", line, note)
        how.set_row(i - 1, 32)
    wb.close()
    print(OUT)


if __name__ == "__main__":
    main()
