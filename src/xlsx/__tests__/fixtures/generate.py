#!/usr/bin/env python3
"""Files other programs write, as `fixtures.test.ts` reads them.

    pip install openpyxl XlsxWriter
    python3 src/xlsx/__tests__/fixtures/generate.py

libreoffice.xlsx needs `soffice` too; it is openpyxl.xlsx opened and saved by it.
The files called filters-….xlsx have the same filters over formulas, for
`filters.test.ts`: with an empty value for each formula (openpyxl), with 0
(XlsxWriter), and with the right ones (XlsxWriter, LibreOffice).
"""
import datetime
import pathlib
import subprocess
import tempfile

import openpyxl
import xlsxwriter
from openpyxl.chart import BarChart, LineChart, PieChart, Reference, ScatterChart, Series
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, FormulaRule, IconSetRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.filters import AutoFilter, CustomFilter, CustomFilters, DateGroupItem, DynamicFilter, FilterColumn, Filters, Top10
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.table import Table, TableStyleInfo

HERE = pathlib.Path(__file__).parent
ROWS = [("Ann", "North", 120, 80.5), ("Bob", "South", 95, 60), ("Cem", "North", 143, 99.25), ("Dee", "West", 60, 71), ("Eva", "South", 188, 120)]


def with_openpyxl(path):
    book = openpyxl.Workbook()
    book.properties.title = "Fixture"
    sheet = book.active
    sheet.title = "Data"
    sheet.append(["Name", "Region", "Sales", "Cost", "Margin"])
    for i, row in enumerate(ROWS, start=2):
        sheet.append([*row, f"=C{i}-D{i}"])
    sheet["A1"].font = Font(name="Arial", bold=True, color="FF0000", size=12)
    sheet["B1"].fill = PatternFill("solid", start_color="FFFF00")
    sheet["C1"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    sheet["D1"].border = Border(bottom=Side(style="thin"))
    sheet["E1"].alignment = Alignment(text_rotation=45, indent=1)
    sheet["C2"].number_format = '"$"#,##0.00'
    sheet["D2"].number_format = "0.0%"
    sheet["C3"].number_format = "[Red]0.00;(0.00)"
    sheet["C4"].protection = Protection(locked=False)
    sheet["G1"] = datetime.datetime(2026, 1, 5, 14, 30)
    sheet["G2"] = datetime.date(2026, 1, 5)
    sheet["G3"] = True
    sheet["G4"] = "#N/A"
    sheet["G5"] = "'quoted"
    sheet["G6"] = '=IF(C2>100,"high","low")'
    sheet["G7"] = "=SUM(People[Sales])*Rate"
    sheet["G8"] = ArrayFormula("G8:G10", "=C2:C4*2")
    sheet["G11"] = "=[1]Other!A1"
    sheet["G12"] = "=NOSUCHFUNCTION(1)"
    sheet.merge_cells("I1:J2")
    sheet["I1"] = "merged"
    sheet["I4"] = "link"
    sheet["I4"].hyperlink = "https://example.com/"
    sheet["I5"] = "note"
    sheet["I5"].comment = Comment("A note", "Ann")
    validation = DataValidation(type="list", formula1='"a,b"')
    sheet.add_data_validation(validation)
    validation.add("I6")
    sheet.freeze_panes = "B2"
    sheet.column_dimensions["A"].width = 20
    sheet.column_dimensions["H"].hidden = True
    sheet.row_dimensions[3].height = 30
    sheet.row_dimensions[14].hidden = True
    sheet.sheet_properties.tabColor = "00FF00"
    table = Table(displayName="People", ref="A1:E6")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
    sheet.add_table(table)
    red = PatternFill(bgColor="FFC7CE")
    rules = sheet.conditional_formatting
    rules.add("C2:C6", CellIsRule(operator="between", formula=["100", "150"], fill=red, font=Font(bold=True, color="9C0006")))
    rules.add("A2:A6 B2:B6", FormulaRule(formula=['$C2>150'], fill=red, stopIfTrue=True))
    rules.add("D2:D6", ColorScaleRule(start_type="min", start_color="FFFFFF", mid_type="percentile", mid_value=50, mid_color="FFFF00", end_type="max", end_color="FF0000"))
    rules.add("E2:E6", DataBarRule(start_type="num", start_value=0, end_type="max", color="638EC6"))
    rules.add("C2:C6", IconSetRule("3TrafficLights1", "percent", [0, 33, 67]))

    charts = book.create_sheet("Charts")
    names = Reference(sheet, min_col=1, min_row=2, max_row=6)
    bar = BarChart()
    bar.title = "Sales and cost"
    bar.y_axis.title = "Euro"
    bar.y_axis.scaling.min = 0
    bar.add_data(Reference(sheet, min_col=3, max_col=4, min_row=1, max_row=6), titles_from_data=True)
    bar.set_categories(names)
    bar.series[0].graphicalProperties.solidFill = "112233"
    charts.add_chart(bar, "B2")
    apart = LineChart()
    apart.grouping = "percentStacked"
    apart.add_data(Reference(sheet, min_col=5, min_row=1, max_row=6), titles_from_data=True)
    apart.set_categories(names)
    charts.add_chart(apart, "B20")
    pie = PieChart()
    pie.add_data(Reference(sheet, min_col=3, min_row=1, max_row=6), titles_from_data=True)
    pie.set_categories(names)
    charts.add_chart(pie, "K2")
    scatter = ScatterChart()
    scatter.series.append(Series(Reference(sheet, min_col=4, min_row=2, max_row=6), Reference(sheet, min_col=3, min_row=2, max_row=6), title="Cost by sales"))
    charts.add_chart(scatter, "K20")

    protected = book.create_sheet("Protected")
    protected["A1"] = "locked"
    protected.protection.sheet = True
    protected.protection.password = "secret"
    protected.protection.autoFilter = False
    protected.auto_filter.ref = "A1:B4"
    hidden = book.create_sheet("Hidden")
    hidden["A1"] = 7
    hidden.sheet_state = "hidden"
    chart_sheet = book.create_chartsheet("Chart sheet")
    other = BarChart()
    other.add_data(Reference(sheet, min_col=3, min_row=1, max_row=6), titles_from_data=True)
    chart_sheet.add_chart(other)
    book.defined_names["Rate"] = DefinedName("Rate", attr_text="1.2")
    sheet.defined_names["Local"] = DefinedName("Local", attr_text="Data!$C$2:$C$6")
    book.active = 1
    book.save(path)


def with_xlsxwriter(path):
    book = xlsxwriter.Workbook(path, {"in_memory": True})
    book.set_properties({"created": datetime.datetime(2026, 1, 1)})
    sheet = book.add_worksheet("Report")
    bold = book.add_format({"bold": True, "italic": True, "underline": 1, "font_strikeout": True, "font_color": "#123456", "bg_color": "#ABCDEF"})
    money = book.add_format({"num_format": "$#,##0.00"})
    day = book.add_format({"num_format": "yyyy-mm-dd"})
    sheet.write_row(0, 0, ["Name", "Region", "Sales", "Cost"], bold)
    for i, row in enumerate(ROWS):
        sheet.write_row(i + 1, 0, row)
    sheet.add_table("A9:D15", {"name": "Totals", "total_row": True, "style": "Table Style Light 11", "banded_columns": True, "data": ROWS, "columns": [
        {"header": "Who", "total_string": "All"}, {"header": "Where"}, {"header": "Sum", "total_function": "sum", "format": money}, {"header": "Double", "formula": "=Totals[@[Sum]]*2", "total_function": "average"}]})
    sheet.write_dynamic_array_formula("F1:F3", "=_xlfn._xlws.SORT(_xlfn.UNIQUE(B2:B6))", None, "North")
    sheet.write("F2", "South")
    sheet.write("F3", "West")
    sheet.write_formula("F5", '=_xlfn.XLOOKUP("Bob",A2:A6,C2:C6)', None, 95)
    sheet.write_formula("F6", "=_xlfn.LET(_xlpm.x,C2,_xlpm.x*2)", None, 240)
    sheet.write_datetime("F7", datetime.datetime(2026, 1, 5), day)
    sheet.write_rich_string("G1", "plain ", bold, "bold")
    sheet.autofilter("A1:D6")
    sheet.filter_column("C", "x > 100")
    for i, row in enumerate(ROWS):
        if row[2] <= 100:
            sheet.set_row(i + 1, options={"hidden": True})
    sheet.set_column("A:C", 15)
    sheet.set_column("H:XFD", 5)
    for i in range(1, 6):
        sheet.add_sparkline(i, 8, {"range": f"Report!C{i + 1}:D{i + 1}", "type": "column", "series_color": "#FF0000"})
    sheet.add_sparkline("J2", {"range": "Report!C2:C6", "markers": True, "high_point": True})
    sheet.conditional_format("C2:C6", {"type": "data_bar", "bar_color": "#63C384", "bar_solid": True, "data_bar_2010": True})
    sheet.conditional_format("D2:D6", {"type": "icon_set", "icon_style": "4_arrows"})
    sheet.conditional_format("A2:A6", {"type": "text", "criteria": "begins with", "value": "A", "format": bold})
    sheet.conditional_format("D2:D6", {"type": "top", "value": 2, "format": bold})
    sheet.conditional_format("D2:D6", {"type": "average", "criteria": "1 std dev above", "format": bold})

    combined = book.add_chart({"type": "column", "subtype": "stacked"})
    combined.add_series({"name": "=Report!$C$1", "categories": "=Report!$A$2:$A$6", "values": "=Report!$C$2:$C$6"})
    line = book.add_chart({"type": "line"})
    line.add_series({"name": "=Report!$D$1", "categories": "=Report!$A$2:$A$6", "values": "=Report!$D$2:$D$6", "y2_axis": True, "trendline": {"type": "linear"}})
    combined.combine(line)
    combined.set_title({"name": "Combined"})
    combined.set_legend({"position": "bottom"})
    sheet.insert_chart("L2", combined, {"description": "Sales as columns, cost as a line"})
    radar = book.add_chart({"type": "radar"})
    radar.add_series({"values": "=Report!$C$2:$C$6"})
    sheet.insert_chart("L20", radar)
    rows = book.add_chart({"type": "bar"})
    rows.add_series({"name": "Ann", "categories": "=Report!$C$1:$D$1", "values": "=Report!$C$2:$D$2"})
    rows.add_series({"name": "Cem", "categories": "=Report!$C$1:$D$1", "values": "=Report!$C$4:$D$4"})
    rows.set_legend({"none": True})
    sheet.insert_chart("L38", rows)
    sheet.insert_textbox("L60", "A text box")
    book.define_name("Factor", "=Report!$C$2")
    book.close()


def with_libreoffice(source, path):
    with tempfile.TemporaryDirectory() as folder:
        out = pathlib.Path(folder)
        subprocess.run(["soffice", f"-env:UserInstallation=file://{out}/profile", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(out), str(source)], check=True, timeout=180)
        path.write_bytes((out / source.name).read_bytes())


# Units and prices; the formulas beside them are the total, its size, a day, and the total with a format
SOLD = [(1, 10), (2, 500), (3, 4000), (50, 300), (4, 25), (5, 0), (6, 2000), (7, -10)]
HEADERS = ["Units", "Price", "Total", "Size", "Day", "Money"]


def size(total):
    return "big" if total > 1000 else "mid" if total >= 100 else ""


def custom(col, *tests, both=False):
    return FilterColumn(colId=col, customFilters=CustomFilters(_and=both or None, customFilter=[CustomFilter(operator=op, val=val) for op, val in tests]))


def listed(col, values=(), **more):
    return FilterColumn(colId=col, filters=Filters(filter=list(values), **more))


# What each filter is for openpyxl, for XlsxWriter where that has one, and the rows it leaves of those above, from 0
FILTERS = {
    "list": ([listed(3, ["big"])], [(3, ["big"])], [2, 3, 6]),
    "list of numbers": ([listed(2, ["12000"])], [(2, ["12000"])], [2, 6]),
    "list of formatted": ([listed(5, ["12,000.00", "10.00"])], [(5, ["12,000.00", "10.00"])], [0, 2, 6]),
    "list and blanks": ([listed(3, ["mid"], blank=True)], [(3, ["mid", "blanks"])], [0, 1, 4, 5, 7]),
    "by hand too": ([listed(3, ["big"])], [(3, ["big"])], [2, 6]),
    "greater": ([custom(2, ("greaterThan", "1000"))], [(2, "x > 1000")], [2, 3, 6]),
    "between": ([custom(2, ("greaterThanOrEqual", "100"), ("lessThanOrEqual", "12000"), both=True)], [(2, "x >= 100 and x <= 12000")], [1, 2, 4, 6]),
    "either": ([custom(2, ("lessThan", "0"), ("equal", "15000"))], [(2, "x < 0 or x == 15000")], [3, 7]),
    "not": ([custom(3, ("notEqual", "big"))], [(3, "x != big")], [0, 1, 4, 5, 7]),
    "begins with": ([custom(3, ("equal", "m*"))], [(3, "x == m*")], [1, 4]),
    "blanks": ([listed(3, blank=True)], [(3, "x == Blanks")], [0, 5, 7]),
    "no blanks": ([custom(3, ("notEqual", " "))], [(3, "x == NonBlanks")], [1, 2, 3, 4, 6]),
    "top 2": ([FilterColumn(colId=2, top10=Top10(top=True, val=2))], None, [2, 3, 6]),
    "bottom 25%": ([FilterColumn(colId=2, top10=Top10(top=False, percent=True, val=25))], None, [5, 7]),
    "above average": ([FilterColumn(colId=2, dynamicFilter=DynamicFilter(type="aboveAverage"))], None, [2, 3, 6]),
    "first quarter": ([FilterColumn(colId=4, dynamicFilter=DynamicFilter(type="Q1"))], None, [0, 1, 2, 3]),
    "this month": ([FilterColumn(colId=4, dynamicFilter=DynamicFilter(type="thisMonth", val=46082, maxVal=46113))], None, [2]),
    "dates": ([listed(4, dateGroupItem=[DateGroupItem(year=2026, month=3, dateTimeGrouping="month"), DateGroupItem(year=2030, dateTimeGrouping="year")])], None, [2, 3]),
    "two columns": ([custom(1, ("lessThan", "1000")), custom(2, ("greaterThan", "1000"))], [(1, "x < 1000"), (2, "x > 1000")], [3]),
}


def formulas(row):
    """Those of a row, with the values they have."""
    units, price = SOLD[(row - 2) % 10]
    total = units * price
    day = (datetime.date(2026 + (units - 1) // 12, (units - 1) % 12 + 1, 15) - datetime.date(1899, 12, 30)).days
    return [(f"=A{row}*B{row}", total), (f'=IF(C{row}>1000,"big",IF(C{row}>=100,"mid",""))', size(total)), (f"=DATE(2026,A{row},15)", day), (f"=C{row}", total)]


def filters_with_openpyxl(path):
    book = openpyxl.Workbook()
    book.remove(book.active)

    def fill(sheet, top, hidden, shown):
        for col, header in enumerate(HEADERS, 1):
            sheet.cell(top, col, header)
        for i, values in enumerate(SOLD):
            row = top + 1 + i
            for col, value in enumerate([*values, *(f for f, _ in formulas(row))], 1):
                sheet.cell(row, col, value)
            sheet.cell(row, 5).number_format = "yyyy-mm-dd"
            sheet.cell(row, 6).number_format = "#,##0.00"
            sheet.row_dimensions[row].hidden = hidden and i not in shown

    for hidden in (True, False):
        for name, (columns, _, shown) in FILTERS.items():
            sheet = book.create_sheet(f"{name}{'' if hidden else ', all shown'}")
            fill(sheet, 1, hidden, shown)
            sheet.auto_filter = AutoFilter(ref="A1:F9", filterColumn=columns)
        sheet = book.create_sheet("tables" if hidden else "tables, all shown")
        for n, (columns, _, shown) in enumerate(FILTERS.values()):
            top = 10 * n + 1
            fill(sheet, top, hidden, shown)
            sheet.add_table(Table(displayName=f"Sold{len(sheet.tables) + 1 + (0 if hidden else 100)}", ref=f"A{top}:F{top + 8}", autoFilter=AutoFilter(ref=f"A{top}:F{top + 8}", filterColumn=columns)))
    book.save(path)


def filters_with_xlsxwriter(path, values):
    book = xlsxwriter.Workbook(path, {"in_memory": True})
    book.set_properties({"created": datetime.datetime(2026, 1, 1)})
    formats = [None, None, book.add_format({"num_format": "yyyy-mm-dd"}), book.add_format({"num_format": "#,##0.00"})]
    for hidden in (True, False):
        for name, (_, columns, shown) in FILTERS.items():
            if not columns:
                continue
            sheet = book.add_worksheet(f"{name}{'' if hidden else ', all shown'}")
            sheet.write_row(0, 0, HEADERS)
            for i, sold in enumerate(SOLD):
                sheet.write_row(i + 1, 0, sold)
                for n, (formula, value) in enumerate(formulas(i + 2)):
                    sheet.write_formula(i + 1, 2 + n, formula, formats[n], value if values else 0)
                if hidden and i not in shown:
                    sheet.set_row(i + 1, options={"hidden": True})
            sheet.autofilter("A1:F9")
            for col, rule in columns:
                (sheet.filter_column if isinstance(rule, str) else sheet.filter_column_list)(col, rule)
    book.close()


if __name__ == "__main__":
    with_openpyxl(HERE / "openpyxl.xlsx")
    with_xlsxwriter(HERE / "xlsxwriter.xlsx")
    with_libreoffice(HERE / "openpyxl.xlsx", HERE / "libreoffice.xlsx")
    filters_with_openpyxl(HERE / "filters-openpyxl.xlsx")
    filters_with_xlsxwriter(HERE / "filters-xlsxwriter.xlsx", False)
    filters_with_xlsxwriter(HERE / "filters-xlsxwriter-values.xlsx", True)
    with_libreoffice(HERE / "filters-openpyxl.xlsx", HERE / "filters-libreoffice.xlsx")
