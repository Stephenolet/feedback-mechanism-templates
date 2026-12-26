"""Build templates/feedback-log.xlsx, a log for feedback and complaints with response deadlines.

    python build-log.py

The log works out the response due date from the priority, counts the days each case has
been open (or took to answer), flags cases answered after the deadline or still waiting past it, and summarises cases by category, channel and status.
Sensitive cases (safeguarding, sexual exploitation and abuse, fraud) are recorded by
reference only and handled through the confidential route described in the procedure.
"""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

TEAL, GREY, RED, AMBER = "176B67", "F2F4F4", "FDE2E1", "FFF1D6"
THIN = Side(style="thin", color="C9D3D2")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
ROWS = 300

LISTS = {
    "Channel": ["Help desk", "Phone line", "Suggestion box", "Community meeting", "Staff in the field", "Email or message", "Other"],
    "Category": ["Request for information", "Request for assistance", "Minor dissatisfaction", "Major dissatisfaction",
                 "Sensitive: safeguarding or code of conduct", "Sensitive: fraud or diversion",
                 "About another organisation", "Positive feedback", "Other"],
    "Priority": ["Critical", "High", "Medium", "Low"],
    "Group": ["Woman", "Girl", "Man", "Boy", "Group or community", "Not given"],
    "Status": ["Open", "Referred", "Responded", "Closed", "Not actionable"],
    "Yes or no": ["Yes", "No"],
}
DAYS = {"Critical": 1, "High": 3, "Medium": 7, "Low": 14}


def head(ws, r, c, text, width):
    cell = ws.cell(row=r, column=c, value=text)
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor=TEAL)
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BOX
    ws.column_dimensions[cell.column_letter].width = width


def main():
    wb = Workbook()
    log = wb.active
    log.title = "Log"
    lists = wb.create_sheet("Lists")
    for j, (name, items) in enumerate(LISTS.items(), start=1):
        lists.cell(row=1, column=j, value=name).font = Font(bold=True)
        for i, item in enumerate(items, start=2):
            lists.cell(row=i, column=j, value=item)
        lists.column_dimensions[lists.cell(row=1, column=j).column_letter].width = 34
    lists.cell(row=1, column=8, value="Priority").font = Font(bold=True)
    lists.cell(row=1, column=9, value="Days to respond").font = Font(bold=True)
    for i, (p, d) in enumerate(DAYS.items(), start=2):
        lists.cell(row=i, column=8, value=p)
        lists.cell(row=i, column=9, value=d)

    log["A1"] = "Feedback and complaints log"
    log["A1"].font = Font(bold=True, size=14, color=TEAL)
    log["A2"] = ("Record sensitive cases by reference number only and pass them at once to the focal point named in the "
                 "procedure. Do not write names or details of sensitive cases in this log.")
    log["A2"].font = Font(italic=True, color="B42318")
    cols = [("Reference", 12), ("Date received", 12), ("Site", 10), ("Channel", 16), ("Group", 14), ("Anonymous", 11),
            ("Category", 30), ("Summary (no names; none for sensitive cases)", 40), ("Priority", 10), ("Response due", 12),
            ("Referred to (role or organisation)", 22), ("Date referred", 12), ("Response given", 34), ("Date responded", 12),
            ("Status", 12), ("Days open", 9), ("Past deadline", 10), ("Recorded by (role)", 16)]
    for j, (h, w) in enumerate(cols, start=1):
        head(log, 4, j, h, w)
    log.freeze_panes = "B5"
    for r in range(5, 5 + ROWS):
        for j in range(1, len(cols) + 1):
            c = log.cell(row=r, column=j)
            c.border = BOX
            if j in (2, 10, 12, 14):
                c.number_format = "yyyy-mm-dd"
        log.cell(row=r, column=10, value=f'=IF(OR(B{r}="",I{r}=""),"",B{r}+VLOOKUP(I{r},Lists!$H$2:$I$5,2,FALSE))')
        log.cell(row=r, column=16, value=f'=IF(B{r}="","",IF(N{r}<>"",N{r},TODAY())-B{r})')
        log.cell(row=r, column=17, value=f'=IF(OR(J{r}="",O{r}="Not actionable"),"",IF(IF(N{r}<>"",N{r},TODAY())>J{r},"Yes","No"))')
        for j in (10, 16, 17):
            log.cell(row=r, column=j).fill = PatternFill("solid", fgColor=GREY)
    last = 4 + ROWS
    for col, name in [("D", "Channel"), ("G", "Category"), ("I", "Priority"), ("E", "Group"), ("O", "Status"), ("F", "Yes or no")]:
        k = list(LISTS).index(name) + 1
        letter = lists.cell(row=1, column=k).column_letter
        dv = DataValidation(type="list", formula1=f"=Lists!${letter}$2:${letter}${len(LISTS[name]) + 1}", allow_blank=True)
        log.add_data_validation(dv)
        dv.add(f"{col}5:{col}{last}")
    log.conditional_formatting.add(f"Q5:Q{last}", FormulaRule(formula=['Q5="Yes"'], fill=PatternFill("solid", fgColor=RED)))
    log.conditional_formatting.add(f"G5:G{last}", FormulaRule(formula=['LEFT(G5,9)="Sensitive"'], fill=PatternFill("solid", fgColor=AMBER)))

    s = wb.create_sheet("Summary", 0)
    s["A1"] = "Feedback summary"
    s["A1"].font = Font(bold=True, size=14, color=TEAL)
    r = 3
    for name, column in [("Category", "G"), ("Channel", "D"), ("Status", "O"), ("Group", "E")]:
        head(s, r, 1, name, 40)
        head(s, r, 2, "Cases", 10)
        head(s, r, 3, "Past deadline", 12)
        r += 1
        for item in LISTS[name]:
            s.cell(row=r, column=1, value=item).border = BOX
            s.cell(row=r, column=2, value=f'=COUNTIF(Log!{column}5:{column}{last},A{r})').border = BOX
            s.cell(row=r, column=3, value=f'=COUNTIFS(Log!{column}5:{column}{last},A{r},Log!Q5:Q{last},"Yes")').border = BOX
            r += 1
        r += 1
    s.cell(row=r, column=1, value="Cases closed within the deadline, %").font = Font(bold=True)
    s.cell(row=r, column=2, value=f'=IFERROR(COUNTIFS(Log!O5:O{last},"Closed",Log!Q5:Q{last},"No")/COUNTIF(Log!O5:O{last},"Closed"),"")').number_format = "0%"

    for ws in wb.worksheets:
        ws.page_setup.orientation = "landscape"
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
    Path("templates").mkdir(exist_ok=True)
    wb.save("templates/feedback-log.xlsx")
    print("Wrote templates/feedback-log.xlsx")


if __name__ == "__main__":
    main()
