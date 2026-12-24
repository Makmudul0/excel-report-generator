"""Make a simple Excel report from a csv file.

Only the standard library is used. The xlsx file is written directly
so there is nothing to install.
"""

import argparse
import csv
import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape


def col_name(index):
    # 1 -> A, 27 -> AA
    name = ""
    while index:
        index, rest = divmod(index - 1, 26)
        name = chr(65 + rest) + name
    return name


def as_number(value):
    text = value.strip()
    # codes like 00123 and phone numbers should stay text
    if text.startswith("+"):
        return None
    whole = text.lstrip("-").split(".")[0].split(",")[0]
    if len(whole) > 1 and whole[0] == "0" and whole[1].isdigit():
        return None
    # semicolon csv files often write amounts like 1.250,50
    if "," in text and "." in text and text.rfind(",") > text.rfind("."):
        text = text.replace(".", "").replace(",", ".")
    elif "," in text and "." in text:
        text = text.replace(",", "")
    elif "," in text and "." not in text:
        parts = text.split(",")
        # 1250,50 is a decimal comma but 1,250 is a thousands comma
        if len(parts) == 2 and len(parts[1]) != 3:
            text = text.replace(",", ".")
        else:
            text = text.replace(",", "")
    try:
        return float(text)
    except ValueError:
        return None


def fmt_number(number):
    # plain text form, :g rounds big amounts like 999999999.99
    if number == int(number) and abs(number) < 10**15:
        return str(int(number))
    return f"{number:.10f}".rstrip("0").rstrip(".")


def cell_xml(row, col, value, style=None):
    ref = f"{col_name(col)}{row}"
    style_part = f' s="{style}"' if style is not None else ""
    number = as_number(value)
    if number is not None and value.strip() != "":
        return f'<c r="{ref}"{style_part}><v>{fmt_number(number)}</v></c>'
    text = escape(value)
    return f'<c r="{ref}" t="inlineStr"{style_part}><is><t>{text}</t></is></c>'


def sheet_xml(rows, widths, freeze=True, use_filter=True):
    cols = "".join(
        f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>'
        for i, w in enumerate(widths, 1)
    )
    pane = '<sheetViews><sheetView workbookViewId="0">'
    if freeze:
        pane += '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
    pane += "</sheetView></sheetViews>"

    body = []
    for r, row in enumerate(rows, 1):
        cells = []
        for c, value in enumerate(row, 1):
            style = 1 if r == 1 else None
            cells.append(cell_xml(r, c, str(value), style))
        body.append(f'<row r="{r}">{"".join(cells)}</row>')

    last = f"{col_name(len(widths))}{len(rows)}"
    filter_xml = f'<autoFilter ref="A1:{last}"/>' if use_filter else ""
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f"{pane}<cols>{cols}</cols>"
        f'<sheetData>{"".join(body)}</sheetData>'
        f"{filter_xml}</worksheet>"
    )


def summary_rows(header, data):
    rows = [["item", "value"]]
    rows.append(["rows", str(len(data))])
    rows.append(["columns", str(len(header))])
    rows.append([])
    rows.append(["numeric column", "count", "sum", "average", "min", "max"])
    for i, name in enumerate(header):
        numbers = []
        for row in data:
            if i < len(row):
                number = as_number(row[i])
                if number is not None:
                    numbers.append(number)
        if numbers:
            total = sum(numbers)
            rows.append([
                name,
                str(len(numbers)),
                fmt_number(total),
                f"{total / len(numbers):.2f}",
                fmt_number(min(numbers)),
                fmt_number(max(numbers)),
            ])
    return rows


def widths_for(rows):
    widths = []
    for row in rows:
        for i, value in enumerate(row):
            size = min(max(len(str(value)) + 2, 10), 42)
            if i >= len(widths):
                widths.append(size)
            else:
                widths[i] = max(widths[i], size)
    return widths


STYLES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>
<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FF2F5496"/></patternFill></fill></fills>
<borders count="1"><border/></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>"""

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>"""

RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""

WORKBOOK_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""


def write_xlsx(path, sheet_name, header, data):
    summary = summary_rows(header, data)
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets><sheet name="{escape(sheet_name)}" sheetId="1" r:id="rId1"/>'
        '<sheet name="summary" sheetId="2" r:id="rId2"/></sheets></workbook>'
    )
    all_rows = [header] + data
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as book:
        book.writestr("[Content_Types].xml", CONTENT_TYPES)
        book.writestr("_rels/.rels", RELS)
        book.writestr("xl/workbook.xml", workbook)
        book.writestr("xl/_rels/workbook.xml.rels", WORKBOOK_RELS)
        book.writestr("xl/styles.xml", STYLES)
        book.writestr("xl/worksheets/sheet1.xml", sheet_xml(all_rows, widths_for(all_rows)))
        book.writestr("xl/worksheets/sheet2.xml", sheet_xml(summary, widths_for(summary), use_filter=False))


def main():
    parser = argparse.ArgumentParser(description="Make an Excel report from a csv file")
    parser.add_argument("csv_file", help="input csv file")
    parser.add_argument("-o", "--output", default="report.xlsx", help="output xlsx file")
    parser.add_argument("--sheet", default="data", help="name of the data sheet")
    parser.add_argument("--delimiter", default=None,
                        help="column separator, guessed from the file if not given")
    args = parser.parse_args()

    source = Path(args.csv_file)
    if not source.exists():
        print(f"file not found: {source}", file=sys.stderr)
        return 2

    with source.open(newline="", encoding="utf-8-sig") as handle:
        sample = handle.read(8192)
        handle.seek(0)
        delimiter = args.delimiter
        if delimiter is None:
            try:
                delimiter = csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
            except csv.Error:
                delimiter = ","
        reader = csv.reader(handle, delimiter=delimiter)
        rows = [row for row in reader if any(cell.strip() for cell in row)]

    if not rows:
        print("csv file is empty", file=sys.stderr)
        return 2

    header = [cell.strip() for cell in rows[0]]
    data = rows[1:]
    write_xlsx(args.output, args.sheet[:31], header, data)
    print(f"wrote {len(data)} rows to {args.output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
