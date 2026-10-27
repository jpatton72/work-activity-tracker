"""
make_template.py — builds a stand-in for the FSE Weekly Status Report
template with the same structure the writer relies on (labels, named
tables, dropdowns, formulas, merged cells, row heights, print area).
The real template is a DMP document and isn't part of this repo.
"""

from openpyxl import Workbook
from openpyxl.styles import Border, Font, Side, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

REGIONS = "Federal,Northwest,Southwest,South Central,North Central,Southeast,Northeast"
TYPES = "Demo,Design Review,Discovery,Dealer Training,POC,Internal,Other"


def build(path):
    wb = Workbook()
    wb.active.title = "Instructions"
    wb.active["B1"] = "FSE Weekly Status Report (test stand-in)"
    ws = wb.create_sheet("Weekly Report")
    bold = Font(bold=True)
    thin = Side(style="thin")

    ws["B1"] = "FSE Weekly Status Report"
    for coord, text in (("A5", "Week of"), ("C5", "FSE"), ("A6", "Region"), ("C6", "Summary")):
        ws[coord] = text
        ws[coord].font = bold
    ws["B5"].number_format = "mm/dd/yyyy"
    ws.merge_cells("D5:F5")
    ws.merge_cells("D6:F6")
    dv_region = DataValidation(type="list", formula1=f'"{REGIONS}"')
    dv_region.add("B6")
    ws.add_data_validation(dv_region)

    ws["A8"] = "Numbers (this week)"
    for col, text in zip("ABCDE", ("Demos", "Design reviews", "Dealer trainings",
                                   "SE requests open", "Accounts supported")):
        ws[f"{col}9"] = text
    ws["A10"] = '=COUNTIF(Activities[Type],"Demo")'
    ws["B10"] = '=COUNTIF(Activities[Type],"Design Review")'
    ws["C10"] = '=COUNTIF(Activities[Type],"Dealer Training")'
    ws["E10"] = ('=SUMPRODUCT((Activities[Dealer / Account]<>"")/'
                 'COUNTIF(Activities[Dealer / Account],Activities[Dealer / Account]&""))')
    dv_num = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0")
    dv_num.add("D10")
    ws.add_data_validation(dv_num)

    ws["A12"] = "This Week's Recap"
    ws["A21"] = '="Next Week\'s Scheduled Activities"&IF($B$5="",""," (Wk of "&TEXT($B$5+7,"mm/dd")&")")'
    ws["A29"] = '="2 Weeks Out"&IF($B$5="",""," (Wk of "&TEXT($B$5+14,"mm/dd")&")")'
    ws["A37"] = "Risks / Follow-ups"

    plan_cols = ["Date", "Planned activity", "Type", "Dealer / Account", "Notes", "Travel"]
    tables = [
        ("Activities", 13, 19, ["Date", "Dealer / Account", "Type",
                                "Sales contact (RSM, AM or VSS)", "Outcome / next step"]),
        ("NextWeek", 22, 27, plan_cols),
        ("TwoWeeksOut", 30, 35, plan_cols),
        ("Risks", 38, 41, ["Raised", "Item", "Owner", "Due", "Ask (who, what)"]),
    ]
    for name, top, bottom, cols in tables:
        for i, c in enumerate(cols, 1):
            ws.cell(top, i, c).font = bold
        for r in range(top + 1, bottom + 1):
            ws.row_dimensions[r].height = 30
            for i in range(1, len(cols) + 1):
                cell = ws.cell(r, i)
                cell.border = Border(bottom=thin)
                cell.alignment = Alignment(wrap_text=True)
                if i == 1:
                    cell.number_format = "mm/dd"
        last = chr(ord("A") + len(cols) - 1)
        t = Table(displayName=name, ref=f"A{top}:{last}{bottom}")
        t.tableStyleInfo = TableStyleInfo(name="TableStyleLight1")
        ws.add_table(t)
        ws.row_dimensions[top].height = 24
    for r in (12, 21, 29, 37):
        ws.row_dimensions[r].height = 20

    dv_type = DataValidation(type="list", formula1=f'"{TYPES}"')
    dv_type.add("C14:C19")
    dv_type.add("C23:C27")
    dv_type.add("C31:C35")
    ws.add_data_validation(dv_type)
    dv_travel = DataValidation(type="list", formula1='"Y,N,TBD"')
    dv_travel.add("F23:F27")
    dv_travel.add("F31:F35")
    ws.add_data_validation(dv_travel)
    ws.print_area = "A1:F41"
    wb.save(path)
    return path
