"""Import tabular data as text. Retain the source of every decision."""

import csv
import re
from collections import Counter
from contextlib import contextmanager
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


@dataclass(frozen=True)
class Record:
    source: str
    line: int
    fields: tuple[str, ...]


@dataclass
class Batch:
    columns: list[str]
    rows: list[Record]


@dataclass(frozen=True)
class Decision:
    row: Record
    status: str
    note: str = ""


def value(cell):
    if cell.data_type in ("f", "e"):
        raise ValueError(f"{cell.coordinate}: formula or error. Paste values first.")
    x = cell.value
    if x is None:
        return ""
    if isinstance(x, datetime) and x.time() == datetime.min.time():
        x = x.date()
    return x.isoformat() if isinstance(x, date) else str(x)


def read_records(path):
    if path.suffix.lower() == ".csv":
        with path.open(encoding="utf-8-sig", newline="") as stream:
            yield from csv.reader(stream, strict=True)
    elif path.suffix.lower() == ".xlsx":
        wb = load_workbook(path, read_only=True, data_only=False, keep_links=False)
        try:
            for row in wb.worksheets[0].iter_rows():
                yield [value(c) for c in row]
        finally:
            wb.close()
    else:
        raise ValueError("Select CSV or XLSX files.")


def load_batch(paths):
    columns, records, names = [], [], set()
    for path in map(Path, paths):
        if path.name.casefold() in names:
            raise ValueError(
                f"Duplicate filename: {path.name}. Rename one source first."
            )
        names.add(path.name.casefold())
        reader = read_records(path)
        try:
            headers = [s.strip() for s in next(reader, [])]
            keys = [h.casefold() for h in headers]
            if not headers or "" in keys or len(keys) != len(set(keys)):
                raise ValueError("Header row must have unique, nonempty names.")
            if not columns:
                columns = headers
            if set(keys) != {h.casefold() for h in columns}:
                raise ValueError("Column names differ from the first file.")
            order = [keys.index(h.casefold()) for h in columns]
            for n, row in enumerate(reader, 2):
                if len(row) > len(keys):
                    raise ValueError(f"Extra field in record {n}. Check the delimiter.")
                row += [""] * (len(keys) - len(row))
                records.append(Record(path.name, n, tuple(row[i] for i in order)))
        except (UnicodeError, ValueError, csv.Error) as exc:
            raise ValueError(f"{path.name}: {exc}") from exc
        finally:
            reader.close()
    if not records:
        raise ValueError("No data rows found.")
    return Batch(columns, records)


def classify(batch, key=None, trim=True, deduplicate=True):
    """With a key, quarantine *all* conflicting variants, irrespective of order."""
    column = batch.columns.index(key) if key is not None else None
    rows = [
        Record(r.source, r.line, tuple(s.strip() for s in r.fields)) if trim else r
        for r in batch.rows
    ]
    first, conflicts = {}, set()
    if column is not None:
        for row in rows:
            k = row.fields[column]
            if k and first.setdefault(k, row.fields) != row.fields:
                conflicts.add(k)
    seen = set()
    results = []
    for row in rows:
        fields = row.fields
        if not any(fields):
            result = Decision(row, "Blank", "Empty record")
        elif column is not None and not fields[column]:
            result = Decision(row, "Review", f"Missing {key}")
        elif column is not None and fields[column] in conflicts:
            result = Decision(row, "Review", f"Conflicting {key}")
        elif deduplicate and fields in seen:
            result = Decision(row, "Duplicate", "Repeated record")
        else:
            result = Decision(row, "Ready")
        seen.add(fields)
        results.append(result)
    return results


def csv_text(s):
    # Neutralize spreadsheet formula prefixes, keeping ordinary signed numbers.
    if re.fullmatch(r"[+-]\d+(?:\.\d+)?", s):
        return s
    if s.lstrip().startswith(
        ("=", "+", "-", "@", "＝", "＋", "－", "＠")
    ) or s.startswith(("\t", "\r", "\n")):
        return "'" + s
    return s


@contextmanager
def new_file(path, binary=False):
    path = Path(path)
    if path.exists():
        raise FileExistsError("Choose a new filename. Existing files are protected.")
    stream = (
        path.open("xb") if binary else path.open("x", encoding="utf-8-sig", newline="")
    )
    try:
        with stream:
            yield stream
    except BaseException:
        path.unlink(missing_ok=True)
        raise


def export_csv(path, columns, decisions):
    with new_file(path) as stream:
        writer = csv.writer(stream)
        writer.writerow(map(csv_text, columns))
        for d in decisions:
            if d.status == "Ready":
                writer.writerow(map(csv_text, d.row.fields))


def export_book(path, columns, decisions):
    counts = Counter(d.status for d in decisions)
    wb = Workbook()
    wb.properties.creator = wb.properties.lastModifiedBy = ""
    wb.remove(wb.active)

    def sheet(name, header, rows, color):
        ws = wb.create_sheet(name)
        ws.sheet_properties.tabColor = color
        ws.freeze_panes = "A2"
        ws.sheet_view.showGridLines = False
        widths = [len(h) for h in header]

        def append(values, n):
            for col, val in enumerate(values, 1):
                if isinstance(val, str) and len(val) > 32767:
                    raise ValueError(
                        "Excel cell limit exceeded. Use CSV or shorten the field."
                    )
                cell = ws.cell(n, col, val)
                if isinstance(val, str):
                    cell.data_type = "s"
                widths[col - 1] = max(widths[col - 1], len(str(val)))
                if n == 1:
                    cell.fill = PatternFill("solid", fgColor=color)
                    cell.font = Font(color="FFFFFF", bold=True)
                    cell.alignment = Alignment(vertical="center")
                elif n % 2 == 0:
                    cell.fill = PatternFill("solid", fgColor="EDF6F4")

        append(header, 1)
        ws.row_dimensions[1].height = 24
        for n, row in enumerate(rows, 2):
            append(row, n)
        ws.auto_filter.ref = ws.dimensions
        for i, width in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = min(
                54, max(14, width + 4)
            )

    sheet(
        "Summary",
        ["Classification", "Records"],
        [(k, counts[k]) for k in ("Ready", "Review", "Duplicate", "Blank")]
        + [("Total", len(decisions))],
        "173C37",
    )
    sheet(
        "Clean",
        columns,
        (d.row.fields for d in decisions if d.status == "Ready"),
        "087865",
    )
    sheet(
        "Audit",
        ["Status", "Reason", "Source file", "Record no.", *columns],
        (
            [d.status, d.note, d.row.source, d.row.line, *d.row.fields]
            for d in decisions
        ),
        "9D5423",
    )
    with new_file(path, binary=True) as stream:
        wb.save(stream)
