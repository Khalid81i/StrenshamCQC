"""Builds the styled Excel workbook from checklist data (with live statuses if provided)."""
import io, math
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from checklist_data import CHECKLIST, SECTION_META

NAVY = "203864"
STATUS_FILL = {"✔ Done": ("C6EFCE", "006100"), "In progress": ("FFEB9C", "9C6500"),
               "Not started": ("FFC7CE", "9C0006"), "N/A": ("D9D9D9", "595959")}
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
BASE = Font(name="Arial", size=10)
HDR_F = Font(name="Arial", size=10, bold=True, color="FFFFFF")
HDR_FILL = PatternFill("solid", start_color=NAVY)
WIDTHS = {"A": 6, "B": 24, "C": 46, "D": 30, "E": 60, "F": 13, "G": 13, "H": 12, "I": 30}
HEADERS = ["Ref", "Quality statement / area", "Check item", "Evidence / what good looks like",
           "How to meet it (actions)", "Owner", "Status", "Date checked", "Notes"]


def _height(b, c, d, e):
    lines = 1
    for txt, w in ((b, 24), (c, 46), (d, 30), (e, 60)):
        lines = max(lines, sum(math.ceil(max(len(p), 1) / (w - 2)) for p in txt.split("\n")))
    return max(15, min(lines * 13.5, 320))


def build_workbook(state=None):
    """state: optional dict ref -> (status, owner, date_checked, notes)."""
    state = state or {}
    wb = Workbook()
    dash = wb.active
    dash.title = "Dashboard"
    dash.sheet_properties.tabColor = NAVY
    tab_colors = {"Safe": "C00000", "Effective": "ED7D31", "Caring": "70AD47", "Responsive": "7030A0",
                  "Well-led": "2E75B6", "Evidence Pack": "808080", "Day Prep": "595959"}
    for name, items in CHECKLIST.items():
        ws = wb.create_sheet(name)
        ws.sheet_properties.tabColor = tab_colors[name]
        for col, w in WIDTHS.items():
            ws.column_dimensions[col].width = w
        for j, h in enumerate(HEADERS, 1):
            cell = ws.cell(row=1, column=j, value=h)
            cell.font, cell.fill, cell.border = HDR_F, HDR_FILL, BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[1].height = 26
        prefix = SECTION_META[name]["prefix"]
        for i, (qs, item, ev, actions) in enumerate(items, 2):
            ref = f"{prefix}{i-1}"
            status, owner, dchk, notes = state.get(ref, ("Not started", "", "", ""))
            act_txt = "• " + "\n• ".join(a.strip() for a in actions.split("•") if a.strip())
            vals = [ref, qs, item, ev, act_txt, owner, status, dchk, notes]
            for j, v in enumerate(vals, 1):
                cell = ws.cell(row=i, column=j, value=v)
                cell.font, cell.border = BASE, BORDER
                cell.alignment = Alignment(vertical="top", wrap_text=(j in (2, 3, 4, 5, 9)),
                                           horizontal="center" if j in (1, 7, 8) else "left")
            if status in STATUS_FILL:
                fill, txt = STATUS_FILL[status]
                sc = ws.cell(row=i, column=7)
                sc.fill = PatternFill("solid", start_color=fill)
                sc.font = Font(name="Arial", size=10, color=txt, bold=(status == "✔ Done"))
            ws.row_dimensions[i].height = _height(qs, item, ev, act_txt)
        last = len(items) + 1
        dv = DataValidation(type="list", formula1='"Not started,In progress,✔ Done,N/A"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"G2:G{last}")
        for sname, (fill, txt) in STATUS_FILL.items():
            ws.conditional_formatting.add(f"G2:G{last}", CellIsRule(
                operator="equal", formula=[f'"{sname}"'],
                fill=PatternFill("solid", start_color=fill),
                font=Font(name="Arial", size=10, color=txt, bold=(sname == "✔ Done"))))
        ws.auto_filter.ref = f"A1:I{last}"
        ws.freeze_panes = "A2"
    # Dashboard
    for col, w in {"A": 24, "B": 13, "C": 11, "D": 13, "E": 13, "F": 9, "G": 13}.items():
        dash.column_dimensions[col].width = w
    dash["A1"] = "CQC Inspection Readiness Tracker - Strensham Road Surgery"
    dash["A1"].font = Font(name="Arial", size=14, bold=True, color=NAVY)
    dash.merge_cells("A1:G1")
    dash["A2"] = "Every check includes 'How to meet it' actions: what to put in place and how to prove it."
    dash["A2"].font = Font(name="Arial", size=9, italic=True, color="595959")
    dash.merge_cells("A2:G2")
    hr = 4
    for j, h in enumerate(["Section", "Total checks", "✔ Done", "In progress", "Not started", "N/A", "% complete"], 1):
        cell = dash.cell(row=hr, column=j, value=h)
        cell.font, cell.fill, cell.border = HDR_F, HDR_FILL, BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    dash.row_dimensions[hr].height = 24
    r = hr + 1
    for name in CHECKLIST:
        q = f"'{name}'"
        dash.cell(row=r, column=1, value=name)
        dash.cell(row=r, column=2, value=f"=COUNTA({q}!$A$2:$A$300)")
        for j, s in ((3, "✔ Done"), (4, "In progress"), (5, "Not started"), (6, "N/A")):
            dash.cell(row=r, column=j, value=f'=COUNTIF({q}!$G$2:$G$300,"{s}")')
        dash.cell(row=r, column=7, value=f"=IF(B{r}-F{r}<=0,0,C{r}/(B{r}-F{r}))")
        r += 1
    dash.cell(row=r, column=1, value="TOTAL")
    for j, col in zip(range(2, 7), "BCDEF"):
        dash.cell(row=r, column=j, value=f"=SUM({col}{hr+1}:{col}{r-1})")
    dash.cell(row=r, column=7, value=f"=IF(B{r}-F{r}<=0,0,C{r}/(B{r}-F{r}))")
    for row in dash.iter_rows(min_row=hr + 1, max_row=r, min_col=1, max_col=7):
        for cell in row:
            cell.border = BORDER
            cell.font = Font(name="Arial", size=10, bold=(cell.row == r))
            if cell.column > 1:
                cell.alignment = Alignment(horizontal="center")
            if cell.column == 7:
                cell.number_format = "0%"
    dash.conditional_formatting.add(f"G{hr+1}:G{r}", ColorScaleRule(
        start_type="num", start_value=0, start_color="F8696B",
        mid_type="num", mid_value=0.5, mid_color="FFEB84",
        end_type="num", end_value=1, end_color="63BE7B"))
    return wb


def workbook_bytes(state=None):
    buf = io.BytesIO()
    build_workbook(state).save(buf)
    return buf.getvalue()


if __name__ == "__main__":
    build_workbook().save("CQC_Readiness_Tracker_Strensham_Road_Surgery_v2.xlsx")
    print("written")
