#!/usr/bin/env python3
"""Build the Excel workbook of all samplings from data/records/.

Usage:
  build-workbook.py <new.xlsx> [--compare <old.xlsx>] [--unclear "<cell>: <text>"]...
                    [--overwrite]

Sheets: the newest sampling (tables, summary, charts against the previous
sampling), "Samplings" (one row each) and "All readings" (one row per depth).

--compare   list what the old workbook holds that the records don't: edited
            cells, rows, columns and sheets. The old file is only read.
--unclear   mark a reading of the newest sampling with a cell comment and list
            it under the tables, e.g. "Hague 14 SPC: 50.3, last digit
            overwritten". Repeat for each reading.
--overwrite allow <new.xlsx> to replace an existing file.

Needs openpyxl.
"""

import argparse
import json
import re
import sys
from datetime import date, datetime, time
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import Reference, ScatterChart, Series
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

RECORDS_DIR = Path(__file__).resolve().parents[4] / "data" / "records"
LAKES = ["Gunflint", "Hague"]

SAMPLING_COLUMNS = [
    ("Lake", 11), ("Date", 12), ("Time", 11), ("Station", 9), ("Samplers", 24),
    ("Weather", 30), ("Air temperature (°C)", 13), ("Secchi 1 (m)", 10),
    ("Secchi 2 (m)", 10), ("Nitrogen", 10), ("Phosphorus", 12),
    ("Deepest reading (m)", 12), ("Notes", 70),
]
READING_COLUMNS = [
    ("Lake", 11), ("Date", 12), ("Depth (m)", 10), ("Temperature (°C)", 14),
    ("Dissolved oxygen", 12), ("Oxygen unit", 10),
    ("Conductivity SPC (µS/cm)", 15), ("TDS (mg/L)", 11), ("pH", 8),
]
READING_FORMATS = [None, "yyyy-mm-dd", None, "0.0", "0.00", None, "0.0", "0.00", "0.00"]
PROFILE = [
    ("depth", "Depth (m)", "General"), ("temperature", "Temperature (°C)", "0.0"),
    ("DO", "Dissolved oxygen (mg/L)", "0.00"),
    ("SPC", "Conductivity SPC (µS/cm)", "0.0"), ("TDS", "TDS (mg/L)", "0.00"),
    ("PH", "pH", "0.00"),
]
# mg/L readings stay near 20 or below; a few early samplings hold % saturation
PERCENT_DO_ABOVE = 30

HEADER_FILL = PatternFill("solid", fgColor="1F4E5F")
THIN = Border(bottom=Side(style="thin", color="D9D9D9"))
OLD_COLOR, NEW_COLOR = "E08E45", "1F6F8B"


def font(**kwargs):
    return Font(name="Arial", **{"size": 10, **kwargs})


def long_date(day):
    return f"{day:%B} {day.day}, {day.year}"


def clock(value):
    return f"{value.hour % 12 or 12}:{value:%M %p}"


def load_records():
    samplings = []
    for lake in LAKES:
        for path in sorted((RECORDS_DIR / lake.lower()).glob("*.json")):
            record = json.loads(path.read_text(encoding="utf-8"))
            # The written local time is wanted, so the offset is ignored
            when = datetime.fromisoformat(record["date"][:19])
            samplings.append({**record, "day": when.date(), "time": when.time()})
    return samplings


def oxygen_unit(record):
    values = [m["DO"] for m in record["measurements"] if m.get("DO") is not None]
    return "%" if values and max(values) > PERCENT_DO_ABOVE else "mg/L"


def sampling_row(record):
    secchi = (list(record.get("secchi_depth") or []) + [None, None])[:2]
    return [
        record["lake"], record["day"], record["time"], record.get("station"),
        ", ".join(record.get("samplers") or []) or None, record.get("weather"),
        record.get("air_temperature"), *secchi, record.get("nitrogen"),
        record.get("phosphorus"), None, record.get("data_notes"),
    ]


def reading_rows(record):
    unit = oxygen_unit(record)
    return [
        [record["lake"], record["day"], m["depth"], m.get("temperature"),
         m.get("DO"), unit, m.get("SPC"), m.get("TDS"), m.get("PH")]
        for m in record["measurements"]
    ]


def style_header(ws, row, first, titles, height):
    for i, title in enumerate(titles):
        cell = ws.cell(row, first + i, title)
        cell.font = font(bold=True, color="FFFFFF")
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = height


def page_setup(ws):
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0


def finish_list(ws, columns):
    style_header(ws, 1, 1, [title for title, _ in columns], 32)
    for i, (_, width) in enumerate(columns, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = ws.dimensions
    ws.print_title_rows = "1:1"
    page_setup(ws)


def fill_readings(ws, samplings):
    """Writes every reading; returns {(lake, day): (first row, last row)}."""
    ranges, row = {}, 2
    for record in samplings:
        first = row
        for values in reading_rows(record):
            for col, (value, fmt) in enumerate(zip(values, READING_FORMATS), 1):
                cell = ws.cell(row, col, value)
                cell.font = font()
                if fmt:
                    cell.number_format = fmt
            row += 1
        ranges[record["lake"], record["day"]] = (first, row - 1)
    finish_list(ws, READING_COLUMNS)
    return ranges


def fill_samplings(ws, samplings, ranges):
    for row, record in enumerate(samplings, 2):
        values = sampling_row(record)
        first, last = ranges[record["lake"], record["day"]]
        if last >= first:
            values[11] = f"=MAX('All readings'!C{first}:C{last})"
        for col, value in enumerate(values, 1):
            cell = ws.cell(row, col, value)
            cell.font = font()
            cell.alignment = Alignment(vertical="top", wrap_text=True if col in (5, 6, 13) else None)
        ws.cell(row, 2).number_format = "yyyy-mm-dd"
        ws.cell(row, 3).number_format = "h:mm AM/PM"
    finish_list(ws, SAMPLING_COLUMNS)


def profile_chart(readings, title, axis_title, column, periods, ranges, lake, x_max, depth_max):
    chart = ScatterChart()
    chart.title, chart.style = title, 2
    chart.width, chart.height = 15.5, 9.5
    chart.legend.position = "b"
    for day, color, dash in periods:
        first, last = ranges[lake, day]
        xs = Reference(readings, min_col=column, min_row=first, max_row=last)
        ys = Reference(readings, min_col=3, min_row=first, max_row=last)
        series = Series(ys, xs, title=f"{day:%b} {day.day}, {day.year}")
        series.graphicalProperties.line.solidFill = color
        series.graphicalProperties.line.dashStyle = dash
        series.graphicalProperties.line.width = 24000
        series.marker.symbol, series.marker.size = "circle", 5
        series.marker.graphicalProperties = GraphicalProperties(solidFill=color)
        series.marker.graphicalProperties.line.solidFill = color
        series.smooth = False
        chart.series.append(series)
    chart.x_axis.title, chart.y_axis.title = axis_title, "Depth (m)"
    # Surface at the top, with the value axis at the bottom edge
    chart.y_axis.scaling.orientation = "maxMin"
    chart.y_axis.crosses, chart.x_axis.crosses = "min", "max"
    chart.x_axis.majorGridlines = None
    for axis, top in ((chart.x_axis, x_max), (chart.y_axis, depth_max)):
        axis.scaling.min, axis.scaling.max = 0, top
        axis.majorUnit = 2 if top <= 20 else 5
        axis.number_format, axis.delete = "0", False
    return chart


def parse_unclear(entries, newest):
    """'Hague 14 SPC: text' -> (lake, depth, field, text), checked against the records."""
    fields = {key.lower(): key for key, _, _ in PROFILE[1:]}
    known = {(r["lake"], m["depth"]) for r in newest for m in r["measurements"]}
    parsed = []
    for entry in entries:
        match = re.match(r"(\w+)\s+([\d.]+)\s*m?,?\s+(\w+)\s*:\s*(.+)", entry)
        lake, depth, field, text = match.groups() if match else (None,) * 4
        key = (lake.capitalize(), float(depth)) if match else None
        if key not in known or field.lower() not in fields:
            sys.exit(f"--unclear {entry!r}: expected '<lake> <depth> <{'|'.join(fields.values())}>: "
                     "<text>' for a depth in the newest sampling")
        parsed.append((*key, fields[field.lower()], text))
    return parsed


def fill_newest(ws, samplings, readings, ranges, unclear):
    day = max(r["day"] for r in samplings)
    newest = [r for r in samplings if r["day"] == day]
    unclear = parse_unclear(unclear, newest)
    ws.title = f"{day:%b} {day.day} {day.year}"
    ws.sheet_view.showGridLines = False
    page_setup(ws)
    for col in range(1, 14):
        ws.column_dimensions[get_column_letter(col)].width = 4 if col == 7 else 13.5

    def put(row, col, value, **kwargs):
        cell = ws.cell(row, col, value)
        cell.font = font(**kwargs)
        return cell

    put(1, 1, f"New sampling: {long_date(day)}", size=14, bold=True)
    put(2, 1, "Transcribed from the field sheet."
        + (" Unclear readings are listed below the tables." if unclear else ""),
        italic=True, color="555555")

    top = 13
    bottom = top + max(len(r["measurements"]) for r in newest) - 1
    for i, record in enumerate(newest):
        left = 1 + 7 * i
        put(4, left, f"{record['lake']} Lake", size=12, bold=True, color="1F4E5F")
        secchi = [s for s in record.get("secchi_depth") or [] if s is not None]
        details = [
            ("Time", clock(record["time"])),
            ("Samplers", ", ".join(record.get("samplers") or [])),
            ("Weather", record.get("weather")),
            ("Air temperature (°C)", record.get("air_temperature")),
            ("Secchi depth (m)", " and ".join(str(float(s)) for s in secchi)),
        ]
        for row, (label, value) in enumerate(details, 5):
            put(row, left, label, bold=True)
            put(row, left + 2, value if value not in (None, "") else "not recorded"
                ).alignment = Alignment(horizontal="left")

        titles = [title for _, title, _ in PROFILE]
        if oxygen_unit(record) == "%":
            titles[2] = "Dissolved oxygen (%)"
        style_header(ws, top - 1, left, titles, 42)
        last = top + len(record["measurements"]) - 1
        for row, m in enumerate(record["measurements"], top):
            for col, (key, _, fmt) in enumerate(PROFILE, left):
                cell = put(row, col, m.get(key))
                cell.number_format, cell.border = fmt, THIN
                cell.alignment = Alignment(horizontal="center")
                for lake, depth, field, text in unclear:
                    if (lake, depth, field) == (record["lake"], m["depth"], key):
                        cell.comment = Comment(text, "Field sheet check")
        for row, (label, function) in enumerate(
                [("Average", "AVERAGE"), ("Lowest", "MIN"), ("Highest", "MAX")], bottom + 2):
            put(row, left, label, bold=True).alignment = Alignment(horizontal="center")
            for col, (key, _, fmt) in enumerate(PROFILE[1:], left + 1):
                if all(m.get(key) is None for m in record["measurements"]):
                    continue
                letter = get_column_letter(col)
                cell = put(row, col, f"={function}({letter}{top}:{letter}{last})", bold=True)
                cell.number_format = fmt
                cell.alignment = Alignment(horizontal="center")

    row = bottom + 7
    names = {"temperature": "temperature", "DO": "dissolved oxygen", "PH": "pH"}
    sections = [
        ("Unclear readings", [f"{lake} {depth:g} m, {names.get(field, field)}: {text}"
                              for lake, depth, field, text in unclear]),
        ("Notes", [f"{r['lake']}: {r['data_notes']}" for r in newest if r.get("data_notes")]),
    ]
    for heading, lines in sections:
        if lines:
            put(row, 1, heading, size=12, bold=True)
            for row, line in enumerate(lines, row + 1):
                put(row, 1, line)
            row += 2

    put(row, 1, "Compared with the previous sampling", size=12, bold=True)
    for i, record in enumerate(newest):
        lake = record["lake"]
        earlier = [r for r in samplings if r["lake"] == lake and r["day"] < day]
        shown = ([earlier[-1]] if earlier else []) + [record]
        periods = [(r["day"], NEW_COLOR, "solid") if r is record else (r["day"], OLD_COLOR, "dash")
                   for r in shown]
        depth_max = 2 * (int(max(m["depth"] for r in shown for m in r["measurements"])) // 2 + 1)
        specs = [("temperature", "temperature", "Temperature (°C)", 4)]
        # % and mg/L can't share an axis
        if all(oxygen_unit(r) == "mg/L" for r in shown):
            specs.append(("DO", "dissolved oxygen", "Dissolved oxygen (mg/L)", 5))
        for n, (key, name, axis_title, column) in enumerate(specs):
            values = [m[key] for r in shown for m in r["measurements"] if m.get(key) is not None]
            if not values:
                continue
            chart = profile_chart(readings, f"{lake}: {name}", axis_title, column, periods,
                                  ranges, lake, 2 * (int(max(values)) // 2 + 1), depth_max)
            ws.add_chart(chart, f"{get_column_letter(1 + 7 * i)}{row + 2 + 20 * n}")


def plain(value):
    if isinstance(value, datetime):
        return value.date()
    return None if value == "" else value


def compare(old_path, samplings):
    """Lists what the old workbook has that a rebuilt one would not."""
    old = load_workbook(old_path)
    found = []
    expected = {
        "Samplings": (SAMPLING_COLUMNS, 2, [sampling_row(r) for r in samplings]),
        "All readings": (READING_COLUMNS, 3, [row for r in samplings for row in reading_rows(r)]),
    }
    for name, (columns, key_size, rows) in expected.items():
        if name not in old.sheetnames:
            found.append(f"no sheet named {name!r}, so it was not compared")
            continue
        ws = old[name]
        titles = [title for title, _ in columns]
        header = [cell.value for cell in ws[1]]
        found += [f"{name}: extra column {h!r}" for h in header if h is not None and h not in titles]
        found += [f"{name}: no column {t!r}" for t in titles if t not in header]
        if any(t not in header for t in titles[:key_size]):
            continue
        by_key = {tuple(row[:key_size]): row for row in rows}
        for number, cells in enumerate(ws.iter_rows(min_row=2), 2):
            values = {h: plain(c.value) for h, c in zip(header, cells)}
            if all(v is None for v in values.values()):
                continue
            key = tuple(values[t] for t in titles[:key_size])
            if key not in by_key:
                found.append(f"{name} row {number}: {key[0]} {key[1]} is not in the records")
                continue
            for title, want in zip(titles, by_key[key]):
                # The deepest reading is a formula, not data
                if title in header and title != "Deepest reading (m)" and values[title] != want:
                    found.append(f"{name} row {number} ({', '.join(map(str, key))}), {title}: "
                                 f"workbook {values[title]!r}, records {want!r}")
            found += [f"{name} row {number}: comment {c.comment.text!r}" for c in cells if c.comment]
    newest_like = re.compile(r"[A-Z][a-z]{2} \d{1,2} \d{4}")
    found += [f"extra sheet {s!r}" for s in old.sheetnames
              if s not in expected and not newest_like.fullmatch(s)]
    return found


def main():
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("output", type=Path)
    parser.add_argument("--compare", type=Path, metavar="OLD")
    parser.add_argument("--unclear", action="append", default=[])
    parser.add_argument("--overwrite", action="store_true")
    args = parser.parse_args()
    if args.output.exists() and not args.overwrite:
        sys.exit(f"{args.output} already exists; pass --overwrite to replace it")

    samplings = load_records()
    # Compare first: the output may replace the old workbook
    differences = compare(args.compare, samplings) if args.compare else []

    workbook = Workbook()
    newest = workbook.active
    summary = workbook.create_sheet("Samplings")
    readings = workbook.create_sheet("All readings")
    ranges = fill_readings(readings, samplings)
    fill_samplings(summary, samplings, ranges)
    fill_newest(newest, samplings, readings, ranges, args.unclear)
    workbook.save(args.output)

    counts = ", ".join(f"{lake} {sum(r['lake'] == lake for r in samplings)}" for lake in LAKES)
    print(f"Wrote {args.output} ({counts}; {readings.max_row - 1} readings)")
    if args.compare:
        print(f"{len(differences)} differences from {args.compare}")
        for line in differences:
            print(f"  {line}")


if __name__ == "__main__":
    main()
