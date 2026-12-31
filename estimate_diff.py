"""Compare two normalized construction estimates without sending data anywhere."""
from __future__ import annotations

import argparse
import re
import sys
from collections import Counter
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP, localcontext
from pathlib import Path
from zipfile import BadZipFile
from xml.etree.ElementTree import ParseError

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException

VERSION = "0.1.0"
FIELDS = {
    "id": {"id", "item id", "item code", "код позиции", "идентификатор", "код", "позиция"},
    "description": {"description", "item description", "наименование", "описание"},
    "unit": {"unit", "uom", "ед. изм.", "ед. изм", "единица измерения", "единица"},
    "quantity": {"quantity", "qty", "количество", "объем", "объём"},
    "unit_price": {"unit price", "unit_price", "rate", "цена за единицу", "цена ед.", "расценка"},
}
NUM_FORMAT = "#,##0.00;[Red](#,##0.00)"
DECIMAL_FORMAT = "#,##0.########;[Red](#,##0.########)"
NUMERIC = re.compile(r"[+-]?(?:[0-9]+(?:[.,][0-9]+)?|[.,][0-9]+)\Z")
MAX_AMOUNT = Decimal("9999999999999.99")


class EstimateError(ValueError):
    """Input needs attention; no report should be written."""


@dataclass(frozen=True)
class Item:
    id: str
    description: str
    unit: str
    quantity: Decimal
    unit_price: Decimal
    source: str

    @property
    def amount(self) -> Decimal:
        with localcontext() as ctx:
            ctx.prec = 60
            result = (self.quantity * self.unit_price).quantize(
                Decimal("0.01"), rounding=ROUND_HALF_UP
            )
        if abs(result) > MAX_AMOUNT:
            raise EstimateError(f"{self.source}: line amount exceeds supported range")
        return result


def parse_number(value, where: str) -> Decimal:
    if isinstance(value, bool) or value is None:
        raise EstimateError(f"{where}: expected a number, got {value!r}")
    if isinstance(value, str):
        value = value.strip()
        # Accept spaces only as correctly grouped thousands separators.
        value = value.replace("\u00a0", " ").replace("\u202f", " ")
        if " " in value:
            if not re.fullmatch(r"[+-]?[0-9]{1,3}(?: [0-9]{3})+(?:[.,][0-9]+)?", value):
                raise EstimateError(f"{where}: invalid grouped number {value!r}")
            value = value.replace(" ", "")
        if not NUMERIC.fullmatch(value):
            raise EstimateError(f"{where}: invalid number {value!r}")
        value = value.replace(",", ".")
    elif not isinstance(value, (int, float, Decimal)):
        raise EstimateError(f"{where}: expected a number, got {value!r}")
    try:
        result = Decimal(str(value))
    except InvalidOperation as exc:
        raise EstimateError(f"{where}: invalid number {value!r}") from exc
    if not result.is_finite() or abs(result) > MAX_AMOUNT:
        raise EstimateError(f"{where}: number out of supported range")
    if result and (len(result.normalize().as_tuple().digits) > 15 or result.normalize().as_tuple().exponent < -8):
        raise EstimateError(f"{where}: use at most 15 significant digits and 8 decimal places")
    return result


def cell_value(cell, where: str):
    if cell.data_type in {"f", "e"}:
        raise EstimateError(f"{where}: formulas and Excel errors are unsupported; paste verified values into a copy")
    return cell.value


def required_text(value, where: str, *, identifier: bool = False) -> str:
    if identifier and isinstance(value, (int, float)) and not isinstance(value, bool):
        if int(value) != value or abs(value) > 999999999999999:
            raise EstimateError(f"{where}: store non-integer or long identifiers as text")
        value = str(int(value))
    if not isinstance(value, str) or not value.strip():
        raise EstimateError(f"{where}: expected non-empty text")
    return value.strip()


def read_estimate(path: Path, sheet: str | None = None, header_row: int = 1) -> dict[str, Item]:
    if path.suffix.lower() != ".xlsx":
        raise EstimateError(f"{path.name}: only .xlsx workbooks are supported")
    if header_row < 1:
        raise EstimateError("header row must be >= 1")
    workbook = load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        if sheet is None:
            ws = workbook.active
        elif sheet in workbook.sheetnames:
            ws = workbook[sheet]
        else:
            raise EstimateError(f"{path.name}: unknown worksheet {sheet!r}")
        rows = ws.iter_rows(min_row=header_row)
        headers = next(rows, None)
        if not headers:
            raise EstimateError(f"{path.name}: missing header row")
        found: dict[str, int] = {}
        for i, cell in enumerate(headers):
            if isinstance(cell.value, str):
                header = " ".join(cell.value.strip().casefold().split())
                for field, aliases in FIELDS.items():
                    if header in aliases:
                        if field in found:
                            raise EstimateError(f"{path.name}: ambiguous columns for {field}")
                        found[field] = i
        missing = FIELDS.keys() - found.keys()
        if missing:
            raise EstimateError(f"{path.name}: missing columns: {', '.join(sorted(missing))}")
        items: dict[str, Item] = {}
        for rowno, row in enumerate(rows, start=header_row + 1):
            if all(row[found[f]].value is None for f in FIELDS):
                continue
            source = f"{ws.title}!{rowno}"
            def read(field):
                return cell_value(row[found[field]], f"{path.name}:{source}:{field}")
            ident = required_text(read("id"), f"{path.name}:{source}:id", identifier=True)
            if ident in items:
                raise EstimateError(f"{path.name}:{source}: duplicate ID {ident!r} (first seen at {items[ident].source})")
            item = Item(
                ident,
                required_text(read("description"), f"{path.name}:{source}:description"),
                required_text(read("unit"), f"{path.name}:{source}:unit"),
                parse_number(read("quantity"), f"{path.name}:{source}:quantity"),
                parse_number(read("unit_price"), f"{path.name}:{source}:unit_price"),
                source,
            )
            _ = item.amount
            items[ident] = item
        return items
    finally:
        workbook.close()


@dataclass(frozen=True)
class Difference:
    id: str
    before: Item | None
    after: Item | None
    status: str
    changes: tuple[str, ...]

    @property
    def delta(self) -> Decimal:
        delta = (self.after.amount if self.after else Decimal(0)) - (
            self.before.amount if self.before else Decimal(0)
        )
        if abs(delta) > MAX_AMOUNT:
            raise EstimateError(f"{self.id}: line delta exceeds supported range")
        return delta


def compare(before: dict[str, Item], after: dict[str, Item]) -> list[Difference]:
    result = []
    for ident in dict.fromkeys([*before, *after]):
        left, right = before.get(ident), after.get(ident)
        if left is None:
            status, changes = "added", ()
        elif right is None:
            status, changes = "removed", ()
        else:
            changes = tuple(field for field in ("description", "unit", "quantity", "unit_price")
                            if getattr(left, field) != getattr(right, field))
            status = "changed" if changes else "unchanged"
        result.append(Difference(ident, left, right, status, changes))
    return result


def summarize(differences: list[Difference]) -> dict:
    counts = Counter(row.status for row in differences)
    before = sum((row.before.amount for row in differences if row.before), Decimal(0))
    after = sum((row.after.amount for row in differences if row.after), Decimal(0))
    delta = sum((row.delta for row in differences), Decimal(0))
    if after - before != delta:
        raise EstimateError("internal reconciliation failed")
    if any(abs(n) > MAX_AMOUNT for n in (before, after, delta)):
        raise EstimateError("report total exceeds supported range")
    return {"before": before, "after": after, "delta": delta,
            **{status: counts[status] for status in ("added", "removed", "changed", "unchanged")}}


def append_safe(ws, values, row_number=None):
    """Write text literally, including text starting with '=' or error tokens."""
    ws.append(values)
    row = ws[row_number if row_number is not None else ws.max_row]
    for cell, value in zip(row, values):
        if isinstance(value, str):
            cell.data_type = "s"


def style_header(ws):
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor="183A50")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "A2"


def write_report(differences: list[Difference], output: Path):
    totals = summarize(differences)
    if output.suffix.lower() != ".xlsx":
        raise EstimateError("output must end in .xlsx")
    if output.exists():
        raise EstimateError("output already exists; choose another file name")
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    append_safe(summary, ["Metric", "Value"])
    for key in ("before", "after", "delta", "added", "removed", "changed", "unchanged"):
        append_safe(summary, [key, totals[key]])
    for r in range(2, 5):
        summary.cell(r, 2).number_format = NUM_FORMAT
    append_safe(summary, ["Money rounding", "Each line: 2 decimals, half up"])
    append_safe(summary, ["Matching", "Exact trimmed ID; case-sensitive"])
    append_safe(summary, ["Unit changes", "Review manually; monetary delta is not like-for-like"])
    append_safe(summary, ["Currency", "Assumed identical across both inputs"])
    style_header(summary)
    summary.column_dimensions["A"].width = 24
    summary.column_dimensions["B"].width = 72
    ws = wb.create_sheet("Differences")
    columns = ["ID", "Status", "Changed fields", "Before description", "After description",
               "Before unit", "After unit", "Before quantity", "After quantity",
               "Before unit price", "After unit price", "Before amount", "After amount",
               "Amount delta", "Before source", "After source", "Review"]
    append_safe(ws, columns)
    def get(item, field):
        return getattr(item, field) if item else None
    for row_number, d in enumerate(differences, 2):
        b, a = d.before, d.after
        append_safe(ws, [d.id, d.status, ", ".join(d.changes), get(b, "description"),
                         get(a, "description"), get(b, "unit"), get(a, "unit"), get(b, "quantity"),
                         get(a, "quantity"), get(b, "unit_price"), get(a, "unit_price"),
                         get(b, "amount"), get(a, "amount"), d.delta, get(b, "source"),
                         get(a, "source"), "UNIT CHANGED" if "unit" in d.changes else None], row_number)
    style_header(ws)
    ws.auto_filter.ref = ws.dimensions
    for col, width in enumerate([18, 14, 26, 44, 44, 15, 15, 19, 19, 20, 20, 20, 20, 20, 24, 24, 20], 1):
        ws.column_dimensions[get_column_letter(col)].width = width
    for row in ws.iter_rows(min_row=2):
        for idx in range(7, 11):
            row[idx].number_format = DECIMAL_FORMAT
        for idx in range(11, 14):
            row[idx].number_format = NUM_FORMAT
    # Exclusive creation protects an existing report even if another process races us.
    try:
        with output.open("xb") as handle:
            try:
                wb.save(handle)
            except Exception:
                handle.close()
                output.unlink(missing_ok=True)
                raise
    finally:
        wb.close()
    return totals


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("before", type=Path)
    parser.add_argument("after", type=Path)
    parser.add_argument("--output", "-o", type=Path, required=True)
    parser.add_argument("--before-sheet")
    parser.add_argument("--after-sheet")
    parser.add_argument("--before-header", type=int, default=1)
    parser.add_argument("--after-header", type=int, default=1)
    parser.add_argument("--version", action="version", version=VERSION)
    args = parser.parse_args(argv)
    try:
        if args.output.resolve() in {args.before.resolve(), args.after.resolve()}:
            raise EstimateError("output must be separate from both input files")
        before = read_estimate(args.before, args.before_sheet, args.before_header)
        after = read_estimate(args.after, args.after_sheet, args.after_header)
        totals = write_report(compare(before, after), args.output)
    except (EstimateError, OSError, ValueError, KeyError, OverflowError,
            BadZipFile, ParseError, InvalidFileException) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2
    print(f"Before: {totals['before']}; after: {totals['after']}; delta: {totals['delta']}")
    print(f"Report: {args.output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
