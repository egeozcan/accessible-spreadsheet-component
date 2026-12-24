"""The half of check-xlsx-interop.mjs that needs openpyxl.

    inspect FILE WANTED.json   compare a file of ours with the workbook it was written from
    strip FILE OUT             take the calculated values of formulas out, so whoever opens it has to calculate
    values FILE                the values of a file as JSON
"""
import datetime
import json
import re
import sys
import warnings
import zipfile

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

warnings.filterwarnings("ignore", message=".*extension is not supported.*")


def plain(value):
    if isinstance(value, (datetime.datetime, datetime.date, datetime.time, datetime.timedelta)):
        return to_excel(value)
    return value


def values(path):
    book = openpyxl.load_workbook(path, data_only=True)
    return {s.title: {c.coordinate: plain(c.value) for row in s.iter_rows() for c in row if c.value is not None} for s in book.worksheets}


def strip(source, target):
    with zipfile.ZipFile(source) as old, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as new:
        for name in old.namelist():
            data = old.read(name)
            if name.startswith("xl/worksheets/sheet"):
                data = re.sub(rb"(</f>|<f [^>]*/>)<v>[^<]*</v>", rb"\1", data)
            new.writestr(name, data)


def inspect(path, wanted_path):
    with open(wanted_path, encoding="utf-8") as file:
        wanted = json.load(file)
    problems = []

    def same(what, a, b):
        close = isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(a - b) <= 1e-9 * max(1, abs(a), abs(b))
        if not close and a != b:
            problems.append(f"{what}: {b!r} instead of {a!r}")

    found = values(path)
    count = 0
    for sheet, cells in wanted["values"].items():
        for ref, value in cells.items():
            count += 1
            same(f"{sheet}!{ref}", value, found[sheet].get(ref))
    book = openpyxl.load_workbook(path)
    styled = 0
    for sheet in wanted["workbook"]["sheets"]:
        ws = book[sheet["name"]]
        for key, stored in sheet["cells"].items():
            row, col = map(int, key.split(":"))
            cell = ws.cell(row + 1, col + 1)
            fmt = stored.get("format", {})
            where = f"{sheet['name']}!{cell.coordinate}"
            styled += bool(fmt)
            same(f"{where} bold", fmt.get("bold", False), bool(cell.font.b))
            same(f"{where} italic", fmt.get("italic", False), bool(cell.font.i))
            same(f"{where} size", fmt["fontSize"] * 0.75 if "fontSize" in fmt else 11, cell.font.sz)
            if "textColor" in fmt:
                same(f"{where} colour", "FF" + fmt["textColor"][1:].upper(), cell.font.color.rgb)
            if "backgroundColor" in fmt:
                same(f"{where} fill", ("solid", "FF" + fmt["backgroundColor"][1:].upper()), (cell.fill.fill_type, cell.fill.fgColor.rgb))
            same(f"{where} align", fmt.get("textAlign"), cell.alignment.horizontal)
            same(f"{where} wrap", fmt.get("wrap", False), bool(cell.alignment.wrap_text))
            same(f"{where} indent", fmt.get("indent", 0), cell.alignment.indent)
            same(f"{where} font", fmt["fontFamily"].split(",")[0].strip('"') if "fontFamily" in fmt else "Calibri", cell.font.name)
            for side in ("left", "right", "top", "bottom"):
                edge = fmt.get("borders", {}).get(side, {})
                line = getattr(cell.border, side)
                same(f"{where} {side} border", edge.get("style"), line.style)
                if "color" in edge:
                    same(f"{where} {side} border colour", "FF" + edge["color"][1:].upper(), line.color.rgb)
            same(f"{where} locked", not stored.get("unlocked", False), cell.protection.locked is not False)
            kind = fmt.get("numberFormat", {}).get("type")
            if kind == "date":
                same(f"{where} is a date", True, cell.is_date)
            elif kind == "custom":
                same(f"{where} number format", fmt["numberFormat"]["code"], cell.number_format)
            elif kind is None and not stored["rawValue"].startswith("="):
                same(f"{where} number format", "General", cell.number_format)
        for col, width in sheet.get("colWidths", {}).items():
            same(f"{sheet['name']} width {col}", True, abs(ws.column_dimensions[get_column_letter(int(col) + 1)].width * 7 + 5 - width) < 8)
        pane = ws.freeze_panes
        same(f"{sheet['name']} panes", f"{get_column_letter(sheet.get('frozenCols', 0) + 1)}{sheet.get('frozenRows', 0) + 1}" if sheet.get("frozenRows") or sheet.get("frozenCols") else None, pane)
        same(f"{sheet['name']} tables", sorted(t["name"] for t in sheet.get("tables", [])), sorted(ws.tables))
        same(f"{sheet['name']} rules", len(sheet.get("conditionalFormats", [])), sum(len(c.rules) for c in ws.conditional_formatting))
        same(f"{sheet['name']} protection", "protection" in sheet, bool(ws.protection.sheet))
        same(f"{sheet['name']} charts", len(sheet.get("charts", [])), len(ws._charts))
    same("names", sorted(n["name"] for n in wanted["workbook"].get("names", [])), sorted(book.defined_names))
    if problems:
        sys.exit("openpyxl\n" + "\n".join(problems))
    print(f"openpyxl: {count} values and {styled} formats compared")


if __name__ == "__main__":
    command, *args = sys.argv[1:]
    if command == "values":
        print(json.dumps(values(*args)))
    else:
        {"inspect": inspect, "strip": strip}[command](*args)
