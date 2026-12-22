"""Read the three supplier workbooks beside this file and write a CAD snapshot.
Run: python ap_dashboard.py [YYYY-MM-DD]
Optional invoice columns: Disputed (Yes/No), Confirmed Duplicate (Yes/No),
Status (Disputed or Confirmed Duplicate). Mark only the redundant record.
Excel calculates the report formulas on opening. Rerun after source changes.
"""
import sys
from collections import Counter, defaultdict
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as col

ROOT = Path(__file__).resolve().parent
CAD = '"CAD $"#,##0.00;[Red]("CAD $"#,##0.00);"-"'
PCT = "0.0%"
NAVY, TEAL, RED = "16344F", "087B78", "A52A39"
BUCKETS = ["Not yet due", "1–30", "31–60", "61–90", "Over 90"]
RID, SID, NUM = "Invoice Record ID", "Supplier ID", "Invoice Number"
IA, PA = "Invoice Amount (CAD)", "Payment Amount (CAD)"
PID = "Payment ID"


def clean(value):
    return "" if value is None else str(value).strip()


def norm(value):
    return " ".join(clean(value).upper().split())


def day(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    try:
        return date.fromisoformat(clean(value))
    except ValueError:
        return None


def money(value):
    try:
        x = Decimal(clean(value))
        if x.is_finite() and 0 < x < 10**12 and x == x.quantize(Decimal(".01")):
            return x
    except InvalidOperation:
        pass
    return None


def read(kind, required):
    path = ROOT / f"supplier_{kind}.xlsx"
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = book.active.values
        headers = list(map(clean, next(rows, ())))
        missing = set(required) - set(headers)
        if missing or any(n > 1 for k, n in Counter(headers).items() if k):
            raise ValueError(f"{path.name}: missing {sorted(missing)} or duplicate headers")
        return [dict(zip(headers, row), _row=i) for i, row in enumerate(rows, 2)
                if any(clean(v) for v in row)]
    finally:
        book.close()


def reconcile(asof):
    master = read("master", [SID, "Supplier Name", "Supplier Category", "Payment Terms"])
    bills = read("invoices", [RID, NUM, SID, "Invoice Date", "Due Date", IA])
    payments = read("payments", [PID, RID, NUM, SID, "Payment Date", PA])
    issues, vendors, index = [], {}, {}
    holds = defaultdict(list)
    paid = defaultdict(Decimal)
    counts = Counter()
    totals = defaultdict(Decimal)

    def flag(source, row, reason, amount=None):
        issues.append([source, row["_row"], clean(row.get(SID)), clean(row.get(RID)),
                       clean(row.get(NUM)), clean(row.get(PID)), amount, reason])

    ids = Counter(norm(r[SID]) for r in master)
    for r in master:
        s = norm(r[SID])
        if not s or ids[s] != 1 or not clean(r["Supplier Name"]):
            flag("Master", r, "Missing or ambiguous supplier ID/name")
        else:
            vendors[s] = clean(r["Supplier Name"])
            if not clean(r["Supplier Category"]) or not clean(r["Payment Terms"]):
                flag("Master", r, "Missing category or payment terms")

    keys = Counter(norm(r[RID]) for r in bills)
    groups = defaultdict(list)
    for r in bills:
        k, s, n = map(norm, (r[RID], r[SID], r[NUM]))
        issued, due = day(r["Invoice Date"]), day(r["Due Date"])
        amt = money(r[IA])
        if issued and issued > asof:
            counts["future bills"] += 1
            continue
        if amt and issued:
            totals["gross"] += amt
        if not (k and keys[k] == 1 and n and amt and issued):
            flag("Invoices", r, "Missing/ambiguous ID, missing number, invalid amount or date", amt)
            counts["invalid bills"] += 1
            if amt and issued:
                totals["invalid"] += amt
            continue
        index[k] = r
        if s not in vendors:
            holds[k].append("Unknown or ambiguous supplier")
        if not due or due < issued:
            holds[k].append("Invalid due date")
        status = norm(r.get("Status"))
        for field, label in [("Confirmed Duplicate", "Confirmed duplicate"),
                             ("Disputed", "Disputed")]:
            mark = norm(r.get(field))
            if mark in {"YES", "Y", "TRUE", "1"} or status == label.upper():
                holds[k].append(label)
            elif mark not in {"", "NO", "N", "FALSE", "0"}:
                holds[k].append("Review " + field)
        if status in {"IN DISPUTE", "ON HOLD", "DISPUTE"}:
            holds[k].append("Disputed")
        if s:
            groups[s, n].append(k)

    for group in groups.values():
        if len(group) > 1:
            counts["groups"] += 1
            active = [k for k in group if "Confirmed duplicate" not in holds[k]]
            if len(active) > 1:
                for k in active:
                    holds[k].append("Potential duplicate")
                    counts["candidates"] += 1

    pids = Counter(norm(r[PID]) for r in payments)
    for p in payments:
        k, pid = norm(p[RID]), norm(p[PID])
        when, amt = day(p["Payment Date"]), money(p[PA])
        if when and when > asof:
            counts["future payments"] += 1
            continue
        if when and amt:
            totals["cash"] += amt
        bill = index.get(k)
        reasons = []
        if not pid or pids[pid] != 1 or not when or not amt:
            reasons.append("Invalid payment date/amount or missing/repeated payment ID")
        if bill is None:
            reasons.append("Unmatched payment")
        elif any(not norm(p[f]) or norm(p[f]) != norm(bill[f]) for f in (SID, NUM)):
            reasons.append("Supplier or invoice number mismatch")
        elif when and when < day(bill["Invoice Date"]):
            reasons.append("Payment predates invoice")
        if reasons:
            flag("Payments", p, " / ".join(reasons), amt)
            counts["invalid payments"] += 1
            if when and amt:
                totals["unapplied"] += amt
            if bill:
                holds[k].append("Payment review")
            else:
                for candidate in groups.get((norm(p[SID]), norm(p[NUM])), []):
                    holds[candidate].append("Payment review")
            continue
        paid[k] += amt
        counts["matched"] += 1

    history, aging, queue = [], [], []
    for k, r in index.items():
        s, n = norm(r[SID]), clean(r[NUM])
        issued, due, amt = day(r["Invoice Date"]), day(r["Due Date"]), money(r[IA])
        balance = amt - paid[k]
        if balance < 0:
            holds[k].append("Overpayment")
        for reason in dict.fromkeys(holds[k]):
            flag("Invoices", r, reason, -balance if reason == "Overpayment" else amt)
        status = next((x for x in ["Confirmed duplicate", "Disputed", "Potential duplicate"]
                       if x in holds[k]), "Review" if holds[k] else "Validated")
        base = [k, n, s, vendors.get(s, "Unknown"), issued, due]
        history.append(base + [amt, paid[k], "=ROUND(G@-H@,2)", status,
                               '=IF(J@="Validated",MAX(I@,0),0)',
                               '=IF(OR(J@="Validated",J@="Confirmed duplicate"),0,MAX(I@,0))',
                               '=IF(J@="Confirmed duplicate",MAX(I@,0),0)', '=MAX(-I@,0)'])
        if balance <= 0 or status == "Confirmed duplicate":
            continue
        days = (asof - due).days if due and due >= issued else None
        aging.append(base + [balance, status, days] + [
            f'=IF(AND(ISNUMBER(I@),{test}),G@,0)' for test in
            ["I@<=0", "I@>0,I@<=30", "I@>30,I@<=60", "I@>60,I@<=90", "I@>90"]
        ] + ['=IF(ISNUMBER(I@),0,G@)', '=ROUND(G@-SUM(J@:O@),2)'])
        if status == "Validated" and days >= -30:
            band = ("1 · Overdue" if days > 0 else "2 · Due today" if days == 0
                    else "3 · Within 7 days" if days >= -7 else
                    "4 · 8–14 days" if days >= -14 else "5 · 15–30 days")
            queue.append([band, k, n, s, vendors[s], due, -days, balance])
    queue.sort(key=lambda row: (row[5], -row[7]))
    return master, bills, payments, vendors, history, aging, queue, issues, counts, totals


def paint(cell, bg, fg="FFFFFF", size=10, bold=True):
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.font = Font(name="Calibri", size=size, color=fg, bold=bold)
    cell.alignment = Alignment(vertical="center", indent=1)


def banner(ws, row, start, end, text, bg=NAVY, size=11):
    ws.merge_cells(start_row=row, end_row=row, start_column=start, end_column=end)
    paint(ws.cell(row, start, text), bg, size=size)
    ws.row_dimensions[row].height = 29 if size > 12 else 23


def detail(ws, headers, rows, widths, amounts, note, highlight=None):
    end = len(headers)
    banner(ws, 1, 1, end, ws.title + "   /   CAD", size=16)
    banner(ws, 2, 1, end, note, TEAL)
    ws.freeze_panes = "C5"
    ws.row_dimensions[4].height = 32
    for j, name in enumerate(headers, 1):
        ws.column_dimensions[col(j)].width = widths[j-1]
        c = ws.cell(4, j, name)
        paint(c, NAVY)
        c.alignment = Alignment(vertical="center", wrap_text=True)
    formula_columns = {
        "Payment History": {9, 11, 12, 13, 14},
        "AP Aging": set(range(10, 17)),
        "Supplier Summary": set(range(3, 8)),
        "Control Checks": {2, 3, 4, 5},
    }.get(ws.title, set())
    for i, row in enumerate(rows, 5):
        ws.row_dimensions[i].height = 19
        for j, value in enumerate(row, 1):
            formula = j in formula_columns and isinstance(value, str) and value.startswith("=")
            if formula and "@" in value:
                value = value.replace("@", str(i))
            c = ws.cell(i, j, value)
            if isinstance(value, str) and not formula:
                c.data_type = "s"
            paint(c, "EBF3F7" if i % 2 else "FFFFFF", NAVY, bold=False)
            if j in amounts:
                c.number_format = CAD
            elif isinstance(value, date):
                c.number_format = "dd-mmm-yyyy"
    last = max(5, len(rows)+4)
    ws.auto_filter.ref = f"A4:{col(end)}{last}"
    if highlight:
        letter, op, threshold = highlight
        ws.conditional_formatting.add(f"{letter}5:{letter}{last}", CellIsRule(
            operator=op, formula=[threshold], fill=PatternFill("solid", fgColor="FCE2DC"),
            font=Font(color=RED, bold=True)))
    return last


def build(asof):
    master, bills, payments, vendors, history, aging, queue, issues, counts, totals = reconcile(asof)
    book = Workbook()
    dash = book.active
    dash.title = "Executive Dashboard"
    age, sup, priority, hist, exc, checks = [book.create_sheet(name) for name in
        ["AP Aging", "Supplier Summary", "Payment Priority", "Payment History",
         "Exceptions", "Control Checks"]]
    for ws in book:
        ws.sheet_view.showGridLines = False
        ws.sheet_properties.tabColor = TEAL if ws != exc else RED
        ws.sheet_view.zoomScale = 85
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.oddFooter.center.text = f"Accounts payable  |  {asof.isoformat()}  |  CAD"
        if ws != dash:
            ws.print_title_rows = "1:4"
    stamp = asof.isoformat() + "   /   "
    base = ["Record ID", "Invoice no.", "Supplier ID", "Supplier", "Issued", "Due date"]
    widths = [18, 24, 17, 42, 19, 19]
    h = detail(hist, base + ["Invoice", "Paid to date", "Net balance", "Review status",
        "Validated AP", "Held AP", "Excluded duplicate", "Excess paid"], history,
        widths + [22]*3 + [28] + [24]*4, {7,8,9,11,12,13,14},
        stamp + "Matched payments only. Negative balances are excess payments. See Exceptions for rejected rows.",
        ("I", "lessThan", "0"))
    a = detail(age, base + ["Open balance", "Review status", "Days past due"] + BUCKETS +
        ["Unaged", "Difference"], aging, widths + [22,28,16] + [22]*7,
        {7,10,11,12,13,14,15,16}, stamp +
        "Due today is current. Negative days indicate time remaining. Held items are shown separately by status.",
        ("I", "greaterThan", "0"))
    q = detail(priority, ["Suggested priority", "Record ID", "Invoice no.", "Supplier ID",
        "Supplier", "Due date", "Days until due", "Open balance"], queue,
        [28,18,24,18,42,20,18,22], {8}, stamp +
        "Validated invoices only. Review before payment. This list grants no payment authority.",
        ("G", "lessThan", "0"))
    e = detail(exc, ["Source", "Source row", "Supplier ID", "Record ID", "Invoice no.",
        "Payment ID", "Reference amount", "Review reason"], issues,
        [17,15,18,19,24,18,24,74], {7}, stamp +
        "One row per issue. Amounts may repeat and must not be summed. Overpayment shows excess only.",
        ("B", "greaterThan", "0"))

    def rng(sheet, letter, last):
        return f"'{sheet.title}'!${letter}$5:${letter}${last}"

    def H(c):
        return rng(hist, c, h)

    def A(c):
        return rng(age, c, a)

    def Q(c):
        return rng(priority, c, q)

    def validated(c):
        return f'SUMIF({A("H")},"Validated",{A(c)})'

    balances = Counter()
    for row in history:
        if row[9] == "Validated":
            balances[row[2]] += row[6] - row[7]
    suppliers = []
    for s in sorted(vendors, key=lambda x: (-balances[x], x)):
        suppliers.append([s, vendors[s], f'=SUMIF({H("C")},A@,{H("K")})',
            f'=SUMIFS({A("G")},{A("C")},A@,{A("H")},"Validated",{A("I")},">0")',
            '=ROUND(C@-D@,2)', f'=SUMIF({H("C")},A@,{H("L")})',
            f'=IF(SUM({H("K")})=0,0,C@/SUM({H("K")}))'])
    t = detail(sup, ["Supplier ID", "Supplier", "Validated AP", "Overdue",
        "Current", "Held AP", "Share of AP"], suppliers, [18,42,22,22,22,22,19],
        {3,4,5,6}, stamp + "Share uses validated AP. Unknown suppliers appear in Exceptions.",
        ("D", "greaterThan", "0"))
    for cell in sup["G"][4:]:
        cell.number_format = PCT

    def S(c):
        return rng(sup, c, t)

    overdue = f'SUMIFS({A("G")},{A("H")},"Validated",{A("I")},">0")'
    def upcoming(days):
        return f'SUMIFS({Q("H")},{Q("G")},">=0",{Q("G")},"<={days}")'

    tests = []
    def test(name, actual, expected, note):
        tests.append([name, actual, expected, "=ROUND(B@-C@,2)",
                      '=IF(D@=0,"PASS","REVIEW")', note])

    for name, data in [("Suppliers", master), ("Invoices", bills), ("Payments", payments)]:
        test(name + " loaded", len(data), "=MAX(1,B@)", "At least one nonblank source row required.")
    test("Invoice rows accounted for", f'=COUNTIF({H("A")},"<>")',
         len(bills)-counts["future bills"]-counts["invalid bills"], "Excludes future and rejected invoices.")
    test("Payment rows accounted for", counts["matched"]+counts["invalid payments"]+counts["future payments"],
         len(payments), "Matched, rejected and future payments.")
    test("Invoice value", f'=SUM({H("G")})', totals["gross"]-totals["invalid"], "Dated, positive in-scope invoices accepted into history.")
    test("Matched payments", f'=SUM({H("H")})', totals["cash"]-totals["unapplied"], "Dated positive payments less rejected amounts.")
    test("Net balance reconciliation", f'=SUM({H("K")})+SUM({H("L")})+SUM({H("M")})-SUM({H("N")})',
         f'=SUM({H("G")})-SUM({H("H")})', "Validated + held + confirmed duplicates less excess paid.")
    test("Supplier reconciliation", f'=SUM({S("C")})', f'=SUM({H("K")})', "Validated AP only.")
    test("Aging reconciliation", f'=SUM({A("G")})', f'=SUM({H("K")})+SUM({H("L")})', "Includes held balances.")
    test("Aging allocation errors", f'=COUNTIF({A("P")},"<>0")', 0, "Each open amount must be allocated once.")
    test("Unaged balance", f'=SUM({A("O")})', 0, "Investigate invalid due dates.")
    test("Overdue reconciliation", f'=SUM({S("D")})', f'={overdue}', "Validated overdue balances.")
    test("Priority coverage", f'=SUM({Q("H")})', f'=SUMIFS({A("G")},{A("H")},"Validated",{A("I")},">=-30")',
         "Overdue through 30 days ahead.")
    test("Duplicate groups", counts["groups"], 0, "Same normalized supplier ID and invoice number.")
    test("Duplicate flags", f'=COUNTIF({rng(exc,"H",e)},"Potential duplicate")',
         counts["candidates"], "All unresolved candidates must appear in Exceptions.")
    test("Rejected invoice rows", counts["invalid bills"], 0, "Inspect source rows in Exceptions.")
    test("Rejected payment rows", counts["invalid payments"], 0, "No rejected payment reduces an invoice.")
    test("Unapplied payment value", totals["unapplied"], 0, "Only dated positive amounts can be quantified.")
    test("Exception entries", f'=COUNTIF({rng(exc,"A",e)},"<>")', 0, "Review each reason before relying on the report.")
    detail(checks, ["Control", "Actual", "Expected", "Difference", "Result", "Scope"],
           tests, [36,24,24,24,17,72], set(), stamp +
           f'Future rows excluded: {counts["future bills"]} invoices and {counts["future payments"]} payments. Counts refer to loaded files.',
           ("E", "equal", '"REVIEW"'))
    for i in [6,7,8,9,10,12,13,14,19]:
        for j in range(2,5):
            checks.cell(i+4,j).number_format = CAD

    dash.freeze_panes = "A4"
    for j in range(1,13):
        dash.column_dimensions[col(j)].width = 14
    banner(dash, 1, 1, 12, "ACCOUNTS PAYABLE     /     Executive Dashboard", size=19)
    banner(dash, 2, 1, 12, stamp + "CAD    •    Upcoming totals include today and overlap. Held balances are excluded from payment priorities.", TEAL)
    metrics = [
        ("Validated outstanding AP", f'=SUM({H("K")})'),
        ("Overdue AP", f'={overdue}'),
        ("Overdue share", '=IF(A5=0,0,D5/A5)'),
        ("Largest supplier share", f'=MAX({S("G")})'),
        ("Due within 7 days", "="+upcoming(7)),
        ("Due within 14 days", "="+upcoming(14)),
        ("Due within 30 days", "="+upcoming(30)),
        ("Open validated invoices", f'=COUNTIF({H("K")},">0")'),
        ("Held for review", f'=SUM({H("L")})'),
        ("Disputed within held", f'=SUMIF({H("J")},"Disputed",{H("L")})'),
        ("Confirmed duplicate balance", f'=SUM({H("M")})'),
        ("Exception entries", f'=COUNTIF({rng(exc,"A",e)},"<>")'),
    ]
    for i, (label, formula) in enumerate(metrics):
        r, c = 4 + 3*(i//4), 1 + 3*(i%4)
        banner(dash,r,c,c+2,label,TEAL if i<8 else "865324")
        banner(dash,r+1,c,c+2,formula,"EAF2F6",15)
        cell = dash.cell(r+1,c)
        cell.font = Font(name="Calibri", size=15, bold=True, color=NAVY)
        cell.number_format = PCT if i in (2,3) else "#,##0" if i in (7,11) else CAD
    banner(dash,13,1,6,"Validated aging   /   CAD")
    banner(dash,13,7,12,"Largest validated balances   /   CAD")
    for i, label in enumerate(BUCKETS,14):
        for c, value in [(1,label),(4,"="+validated(col(i-4)))]:
            banner(dash,i,c,c+2,value,"EFF5FA")
        if i-14 < len(suppliers):
            # Keep the ranking independent of how users sort Supplier Summary.
            supplier_id = suppliers[i-14][0].replace('"', '""')
            name = suppliers[i-14][1]
            banner(dash,i,7,9,name,"EFF5FA")
            dash.cell(i,7).data_type = "s"
            banner(dash,i,10,12,f'=SUMIF({S("A")},"{supplier_id}",{S("C")})',"EFF5FA")
        for c in (1,4,7,10):
            cell = dash.cell(i,c)
            cell.font = Font(name="Calibri",size=10,color=NAVY)
            if c in (4,10):
                cell.number_format = CAD
    for c, anchor, title, colour in [(1,"A20","Validated AP by age",TEAL),
                                      (7,"G20","Top suppliers by AP",NAVY)]:
        chart = BarChart()
        chart.type = "bar"
        chart.title = title
        chart.legend = None
        chart.width, chart.height = 15.2, 8.2
        chart.add_data(Reference(dash,min_col=c+3,min_row=14,max_row=18))
        chart.set_categories(Reference(dash,min_col=c,min_row=14,max_row=18))
        chart.series[0].graphicalProperties.solidFill = colour
        chart.y_axis.numFmt = '"$"#,##0'
        chart.y_axis.title = "CAD"
        dash.add_chart(chart,anchor)
    banner(dash,38,1,12,"Potential duplicates remain on hold until reviewed. See Exceptions and Control Checks before using these figures.",TEAL)
    book.calculation.fullCalcOnLoad = True
    book.calculation.calcMode = "auto"
    book.save(ROOT / "ap_dashboard.xlsx")


if __name__ == "__main__":
    build(date.fromisoformat(sys.argv[1]) if len(sys.argv)>1 else date(2026,12,31))
