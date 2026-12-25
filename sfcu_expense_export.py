"""Local Jupyter add-on: export a single SFCU Expense Ratio sheet from reviewed transactions.

Keep the original SFCU template in the same folder as this module and the notebook.
No data is transmitted. The export uses the current dashboard labels and month selection.
"""
from pathlib import Path
from copy import copy
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP
from datetime import date
import calendar
from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Font
from openpyxl.workbook.properties import CalcProperties

TEMPLATE = "Copy of Unsecured Loan Application.xlsx"
SHEET = "2.1 Expense Ratio (L)"
INCOME = [(15,"Payroll"),(17,"Benefits or pension"),(19,"Interest"),(21,"Other verified income")]
EXPENSES = [
    (15,"Housing"),(17,"Food (groceries & dining)"),(19,"Utilities"),
    (21,"Transportation"),(23,"Insurance & medical"),(25,"Shopping & subscriptions"),
    (27,"Observed debt payments"),(28,"Other spending"),(29,"Refunds / reimbursements")]
CASH = '$#,##0.00;($#,##0.00);$0.00'
PERCENT = '0.00%'
EXP_MAP = {
    "Housing":"Housing", "Groceries":"Food (groceries & dining)", "Dining":"Food (groceries & dining)",
    "Utilities":"Utilities","Transport":"Transportation","Transportation":"Transportation",
    "Insurance":"Insurance & medical","Medical":"Insurance & medical",
    "Shopping":"Shopping & subscriptions","Subscriptions":"Shopping & subscriptions",
    "Debt payment":"Observed debt payments","Debt payments":"Observed debt payments",
}
REFUND_CATEGORIES = {"refund or return","reimbursement","reimbursements","refund","refunds"}

def month_key(value):
    return str(value)[:7]

def average(amount, n):
    return float((amount / Decimal(n)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))

def reviewed_amounts(txns, selected_months):
    selected = {month_key(m) for m in selected_months}
    if not selected:
        raise ValueError("Select at least one month in the dashboard before exporting.")
    income, expenses = defaultdict(Decimal), defaultdict(Decimal)
    review = 0
    for t in txns:
        if t.when.strftime("%Y-%m") not in selected:
            continue
        amount = Decimal(str(t.amount))
        if t.kind == "Review" or not t.sign_known:
            review += 1
        elif t.kind == "Income" and amount > 0:
            category = t.category if t.category in dict(INCOME).values() else "Other verified income"
            income[category] += amount
        elif t.kind == "Expense" and amount < 0:
            expenses[EXP_MAP.get(t.category, "Other spending")] += -amount
        elif t.kind == "Excluded" and amount > 0 and t.category.strip().lower() in REFUND_CATEGORIES:
            expenses["Refunds / reimbursements"] -= amount
        elif t.kind in ("Income","Expense"):
            review += 1
    return ({k:average(v,len(selected)) for k,v in income.items()},
            {k:average(v,len(selected)) for k,v in expenses.items()}, review, selected)

def copy_format(source, target):
    target.font = copy(source.font)
    target.fill = copy(source.fill)
    target.border = copy(source.border)
    target.alignment = copy(source.alignment)
    target.number_format = source.number_format
    target.protection = copy(source.protection)

def text(ws, addr, value):
    # Treat names and labels as text, even if they begin with a spreadsheet operator.
    ws[addr] = str(value)
    ws[addr].data_type = "s"

def fresh_form(template):
    """Rebuild only the supplied sheet's formatting in a clean workbook.
    Do not carry over any other tab, named range, borrower entry, link, or formula.
    """
    original = load_workbook(template, keep_links=False)
    if SHEET not in original.sheetnames:
        raise ValueError(f"Template must contain the tab {SHEET!r}.")
    src = original[SHEET]
    wb = Workbook()
    if original.loaded_theme:
        wb.loaded_theme = original.loaded_theme
    out = wb.active
    out.title = SHEET
    for row in src.iter_rows():
        for c in row:
            if c.has_style:
                copy_format(c, out[c.coordinate])
    for r in src.merged_cells.ranges:
        out.merge_cells(str(r))
    # Copy styles again after merging, preserving the original merged-cell borders.
    for row in src.iter_rows():
        for c in row:
            if c.has_style:
                copy_format(c, out[c.coordinate])
    for key, d in src.column_dimensions.items():
        dst = out.column_dimensions[key]
        dst.width = d.width
        dst.hidden = d.hidden
        dst.min, dst.max = d.min, d.max
    for key, d in src.row_dimensions.items():
        dst = out.row_dimensions[key]
        dst.height = d.height
        dst.hidden = d.hidden
    out.sheet_format = copy(src.sheet_format)
    out.sheet_view.showGridLines = src.sheet_view.showGridLines
    out.page_setup.orientation = src.page_setup.orientation
    out.page_setup.paperSize = src.page_setup.paperSize
    out.page_setup.fitToWidth = 1
    out.page_setup.fitToHeight = 1
    out.sheet_properties.pageSetUpPr.fitToPage = True
    out.print_area = "A1:I42"
    # Only permit known static text; never copy values from other cases.
    for address in ("A1","H1","H2","H5","H6","G9","G10","G11","G12","A14","G14"):
        text(out,address,src[address].value)
    original.close()
    wb.calculation = CalcProperties(calcMode="auto", fullCalcOnLoad=True, forceFullCalc=True)
    return wb, out

def next_path(folder):
    path = Path(folder) / "SFCU_Expense_Ratio.xlsx"
    i = 2
    while path.exists():
        path = Path(folder) / f"SFCU_Expense_Ratio_v{i}.xlsx"
        i += 1
    return path

def export_sfcu(txns, selected_months, case_folder, statements, applicant="", note_number="", template=None):
    """Export one standalone .xlsx. Original template remains untouched."""
    template = Path(template) if template else Path(__file__).resolve().parent / TEMPLATE
    if not template.is_file():
        raise FileNotFoundError(f"Put {TEMPLATE} next to the notebook and this Python file.")
    income, expenses, review, selected = reviewed_amounts(txns, selected_months)
    wb,s = fresh_form(template)
    text(s,"I1",note_number)
    text(s,"I2",applicant)
    text(s,"A5","Months reviewed")
    s["C5"] = ", ".join(sorted(selected))
    s["C5"].alignment = copy(s["C5"].alignment)
    s["C5"].alignment = s["C5"].alignment.copy(wrap_text=True)
    s.row_dimensions[5].height = max(16, 14 * ((len(selected)+2)//3))
    text(s,"A6","Period end")
    y,m = map(int,max(selected).split("-"))
    s["C6"] = date(y,m,calendar.monthrange(y,m)[1])
    for row,label in INCOME:
        text(s,f"A{row}",label)
        s[f"D{row}"] = income.get(label,0)
        s[f"D{row}"].number_format = CASH
    for row,label in EXPENSES:
        text(s,f"G{row}",label)
        s[f"I{row}"] = expenses.get(label,0)
        s[f"I{row}"].number_format = CASH
    # Keep the template's pre-existing summary positions and merged blocks.
    for addr,label in (("A8","Net monthly income"),("A9","Net monthly expenses"),("A10","Monthly surplus"),("A11","Expense / income")):
        text(s,addr,label)
    s["D8"] = "=SUM(" + ",".join(f"D{r}" for r,_ in INCOME) + ")"
    s["D9"] = "=SUM(" + ",".join(f"I{r}" for r,_ in EXPENSES) + ")"
    s["D10"] = "=D8-D9"
    s["D11"] = '=IF(D8>0,D9/D8,"")'
    for addr in ("D8","D9","D10"): s[addr].number_format=CASH
    s["D11"].number_format=PERCENT
    # Blank loan fields remain editable; zero annual rate is valid.
    text(s,"H7","Annual interest rate:")
    copy_format(s["H6"], s["H7"])
    copy_format(s["I6"], s["I7"])
    s["I5"].number_format=CASH
    s["I6"].number_format="0"
    s["I7"].number_format=PERCENT
    s["I9"] = '=IF(OR(COUNT(I5:I7)<3,I5<=0,I6<=0,I7<0),"",-PMT(I7/12,I6,I5))'
    s["I10"] = '=IF(D8>0,D9/D8,"")'
    s["I11"] = '=IF(AND(D8>0,ISNUMBER(I9)),(D9+I9)/D8,"")'
    s["I12"] = '=IF(AND(ISNUMBER(I9),ISNUMBER(I33),ISNUMBER(I35),I33>=0,I35>0),(I33+I9)/I35,"")'
    s["I9"].number_format=CASH
    for addr in ("I10","I11","I12"): s[addr].number_format=PERCENT
    # These are separate DTI inputs, not additional expenses.
    text(s,"G32","DTI inputs & review checks")
    text(s,"G33","Existing required debt / month")
    text(s,"G35","Gross qualifying income / month")
    text(s,"G37","Unresolved transactions (selected months)")
    text(s,"G39","Statements flagged (all uploaded)")
    text(s,"G41","Export status")
    s["I33"].number_format=CASH
    s["I35"].number_format=CASH
    flagged = sum(bool(x.problems) for x in statements)
    s["I37"]=review
    s["I39"]=flagged
    s["I37"].number_format=s["I39"].number_format="0"
    s["I41"] = "DRAFT — verify"
    # Classification checks only; no automated lending decision.
    path=next_path(case_folder)
    wb.save(path)
    return path

def show_export(txns, month_picker, case_folder, statements):
    """Attach a local export panel in a new notebook code cell."""
    import ipywidgets as w
    from IPython.display import display, clear_output, Markdown
    applicant=w.Text(description="Applicant",placeholder="Enter applicant name")
    note=w.Text(description="Note number",placeholder="Optional")
    button=w.Button(description="Export SFCU Expense Ratio",button_style="success",icon="download",layout=w.Layout(width="245px"))
    output=w.Output()
    def on_export(_):
        with output:
            clear_output(wait=True)
            try:
                path=export_sfcu(txns,month_picker.value,case_folder,statements,applicant.value,note.value)
                print(f"Exported {path.resolve()}")
                print("Open in Excel; enter the proposed loan terms and independently verified DTI inputs.")
                print("The selected months, manual labels and verified reimbursements from this dashboard were used.")
            except Exception as exc:
                print(f"Export failed: {exc}")
    button.on_click(on_export)
    display(Markdown("### SFCU Expense Ratio export"),applicant,note,button,output)
