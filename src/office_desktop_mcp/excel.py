"""Bounded, worksheet-scoped operations on an existing Excel COM workbook."""

from __future__ import annotations

import re
from typing import Annotated, Literal, Union

from pydantic import AfterValidator, BaseModel, ConfigDict, Field, model_validator

MAX_CELLS = 10_000
MAX_TEXT = 200_000
MAX_ROWS = 1_048_576
MAX_COLS = 16_384
_CELL = r"[A-Z]{1,3}[1-9][0-9]{0,6}"


def _cell(value: str) -> str:
    value = value.upper()
    if not re.fullmatch(_CELL, value):
        raise ValueError("Expected a single unqualified A1 cell, e.g. C3")
    row, col = _coordinates(value)
    if row > MAX_ROWS or col > MAX_COLS:
        raise ValueError("Address outside Excel worksheet")
    return value


def _coordinates(cell: str) -> tuple[int, int]:
    col = 0
    for index, char in enumerate(cell):
        if char.isdigit():
            return int(cell[index:]), col
        col = col * 26 + ord(char) - 64
    raise ValueError("Missing row")


def _area(value: str) -> str:
    first, _, last = value.partition(":")
    first = _cell(first)
    if ":" not in value:
        return first
    last = _cell(last)
    r1, c1 = _coordinates(first)
    r2, c2 = _coordinates(last)
    if r1 > r2 or c1 > c2 or (r2 - r1 + 1) * (c2 - c1 + 1) > MAX_CELLS:
        raise ValueError("Expected top-left to bottom-right, at most 10000 cells")
    return f"{first}:{last}"


def _sheet_name(value: str) -> str:
    if (
        not value.strip()
        or len(value) > 31
        or value.startswith("'")
        or value.endswith("'")
        or re.search(r"[\x00-\x1f\\/?*\[\]:]", value)
    ):
        raise ValueError("Invalid worksheet name")
    return value


def _formula(value: str) -> str:
    # Accept only one aggregate over a local range or one binary operation.
    # Disallow names, external references, functions such as INDIRECT and DDE.
    value = value.upper()
    aggregate = re.fullmatch(r"=(SUM|AVERAGE|COUNT|MIN|MAX|STDEV\.S)\(([^()]+)\)", value)
    if aggregate:
        return f"={aggregate[1]}({_area(aggregate[2])})"
    number = r"[0-9]{1,15}(?:\.[0-9]{1,15})?"
    pair = re.fullmatch(rf"=({_CELL}|{number})([-+*/])({_CELL}|{number})", value)
    if pair:
        for operand in (pair[1], pair[3]):
            if operand[0].isalpha():
                _cell(operand)
        return value
    raise ValueError("Use e.g. =SUM(B2:B10) or =B2*C2, with local A1 references")


Cell = Annotated[str, AfterValidator(_cell)]
Area = Annotated[str, AfterValidator(_area)]
SheetName = Annotated[str, AfterValidator(_sheet_name)]
SheetIndex = Annotated[int, Field(strict=True, ge=1, le=65535)]
Color = Annotated[str, Field(pattern=r"^#?[0-9A-Fa-f]{6}$")]
Value = Annotated[str, Field(max_length=32766)] | int | float | bool | None


class _Action(BaseModel):
    model_config = ConfigDict(extra="forbid", allow_inf_nan=False, strict=True)


class _SheetAction(_Action):
    sheet: SheetIndex | SheetName = Field(default=1, description="1-based index or exact worksheet name")


class Inspect(_Action):
    op: Literal["inspect"]


class Read(_SheetAction):
    op: Literal["read"]
    range: Area
    include_formulas: bool = False


class Markdown(_SheetAction):
    op: Literal["markdown"]
    range: Area


class Write(_SheetAction):
    op: Literal["write"]
    start: Cell = "A1"
    values: list[list[Value]] = Field(min_length=1, max_length=MAX_CELLS)

    @model_validator(mode="after")
    def rectangular(self):
        height, width = len(self.values), len(self.values[0])
        if not width or any(len(row) != width for row in self.values):
            raise ValueError("Write requires a non-empty rectangular matrix")
        row, col = _coordinates(self.start)
        if height * width > MAX_CELLS or row + height - 1 > MAX_ROWS or col + width - 1 > MAX_COLS:
            raise ValueError("Write exceeds the worksheet or 10000-cell limit")
        if any(isinstance(v, int) and abs(v) >= 10**15 for row in self.values for v in row):
            raise ValueError("Use strings for integers longer than Excel's 15 significant digits")
        _check_text(self.values)
        return self


class AddSheet(_Action):
    op: Literal["add_sheet"]
    name: SheetName


class RenameSheet(_SheetAction):
    op: Literal["rename_sheet"]
    name: SheetName


class Format(_SheetAction):
    op: Literal["format"]
    range: Area
    bold: bool | None = None
    font_size: float | None = Field(default=None, ge=1, le=409)
    font_color: Color | None = None
    fill: Color | None = None
    number_format: Literal["General", "0", "0.00", "0.000", "0.00%", "0.00E+00", "yyyy-mm-dd"] | None = None
    autofit: bool = False


class Formula(_SheetAction):
    op: Literal["formula"]
    cell: Cell
    formula: Annotated[str, Field(max_length=80), AfterValidator(_formula)] = Field(
        description="=SUM(A1:A8), AVERAGE, COUNT, MIN, MAX, STDEV.S or e.g. =B2*C2"
    )

    @model_validator(mode="after")
    def no_self_reference(self):
        refs = re.findall(_CELL, self.formula)
        if ":" in self.formula:
            row, col = _coordinates(self.cell)
            r1, c1 = _coordinates(refs[0])
            r2, c2 = _coordinates(refs[1])
            if r1 <= row <= r2 and c1 <= col <= c2:
                raise ValueError("Target cell is inside the aggregate range")
        elif self.cell in refs:
            raise ValueError("Formula refers to its own cell")
        return self


class Chart(_SheetAction):
    op: Literal["chart"]
    range: Area
    anchor: Cell
    kind: Literal["column", "bar", "line", "scatter", "pie"] = "column"
    title: str = Field(default="", max_length=200)
    width: float = Field(default=360, ge=72, le=2000)
    height: float = Field(default=220, ge=72, le=2000)


class ProjectColumns(_SheetAction):
    """Copy a permutation of columns as values to a new worksheet."""

    op: Literal["project_columns"]
    range: Area
    order: list[SheetIndex] = Field(min_length=1, max_length=MAX_CELLS)
    name: SheetName

    @model_validator(mode="after")
    def verify_order(self):
        bounds = self.range.split(":")
        width = _coordinates(bounds[-1])[1] - _coordinates(bounds[0])[1] + 1
        if sorted(self.order) != list(range(1, width + 1)):
            raise ValueError("Order must be a 1-based permutation of all selected columns")
        return self


ExcelAction = Annotated[
    Union[Inspect, Read, Markdown, Write, AddSheet, RenameSheet, Format, Formula, Chart, ProjectColumns],
    Field(discriminator="op"),
]


def _check_text(rows):
    strings = [v for row in rows for v in row if isinstance(v, str)]
    if any("\x00" in v for v in strings) or sum(map(len, strings)) > MAX_TEXT:
        raise ValueError("NUL or excessive text in range; request a smaller area")


def _color(text: str) -> int:
    return int.from_bytes(bytes.fromhex(text.lstrip("#")), "little")


def _resolve(doc, key):
    if isinstance(key, int):
        if key <= doc.Worksheets.Count:
            return doc.Worksheets.Item(key)
    else:
        for index in range(1, doc.Worksheets.Count + 1):
            candidate = doc.Worksheets.Item(index)
            if candidate.Name == key:
                return candidate
    raise ValueError("Worksheet not found. Use inspect for exact names and indices.")


def _add_sheet(doc, name):
    ws = doc.Worksheets.Add(After=doc.Worksheets.Item(doc.Worksheets.Count))
    ws.Name = name
    return ws


def _matrix(raw):
    return [list(row) for row in raw] if isinstance(raw, tuple) else [[raw]]


def _markdown(rows):
    def render(value):
        text = "" if value is None else str(value)
        return (
            text.replace("\\", "\\\\")
            .replace("|", "\\|")
            .replace("\r\n", "\n")
            .replace("\r", "\n")
            .replace("\n", "<br>")
        )

    lines = ["| " + " | ".join(map(render, row)) + " |" for row in rows]
    lines.insert(1, "| " + " | ".join("---" for _ in rows[0]) + " |")
    return "\n".join(lines)


def _write(ws, start, rows):
    # A leading apostrophe tells Excel to store the input as text, including
    # formula-like strings, dates and identifiers with leading zeroes.
    data = tuple(tuple("'" + v if isinstance(v, str) else v for v in row) for row in rows)
    r, c = _coordinates(start)
    dest = ws.Range(ws.Cells(r, c), ws.Cells(r + len(rows) - 1, c + len(rows[0]) - 1))
    dest.Value2 = data[0][0] if len(rows) == len(rows[0]) == 1 else data
    if dest.HasFormula not in (False, 0):
        raise ValueError("Expected a literal-only range")
    return {"sheet": ws.Name, "start": start, "rows": len(rows), "columns": len(rows[0])}


def apply(doc, action: ExcelAction) -> dict:
    """Perform one validated operation without relying on the active sheet."""
    if isinstance(action, Inspect):
        sheets = []
        for index in range(1, doc.Worksheets.Count + 1):
            ws = doc.Worksheets.Item(index)
            used = ws.UsedRange
            sheets.append(
                {
                    "index": index,
                    "name": ws.Name,
                    "rows": used.Rows.Count,
                    "columns": used.Columns.Count,
                    "charts": ws.ChartObjects().Count,
                }
            )
        return {"sheets": sheets}
    if isinstance(action, AddSheet):
        return {"sheet": _add_sheet(doc, action.name).Name}
    ws = _resolve(doc, action.sheet)
    if isinstance(action, RenameSheet):
        ws.Name = action.name
        return {"sheet": ws.Name}
    if isinstance(action, Write):
        return _write(ws, action.start, action.values)
    if isinstance(action, Formula):
        dest = ws.Range(action.cell)
        dest.Formula = action.formula
        if not dest.HasFormula:
            raise ValueError("Excel did not accept the formula; check the cell format")
        dest.Calculate()
        return {"sheet": ws.Name, "cell": action.cell, "value": dest.Value2}
    area = ws.Range(action.range)
    info = {"sheet": ws.Name, "range": action.range}
    if isinstance(action, (Read, Markdown, ProjectColumns)):
        rows = _matrix(area.Value2)
        _check_text(rows)
        if isinstance(action, Markdown):
            return {**info, "markdown": _markdown(rows)}
        if isinstance(action, ProjectColumns):
            values = [[row[i - 1] for i in action.order] for row in rows]
            return _write(_add_sheet(doc, action.name), "A1", values)
        if action.include_formulas:
            expressions = _matrix(area.Formula)
            _check_text(expressions)
            info["formulas_or_constants"] = expressions
        return {**info, "values": rows}
    if isinstance(action, Format):
        if action.bold is not None:
            area.Font.Bold = action.bold
        if action.font_size is not None:
            area.Font.Size = action.font_size
        if action.font_color is not None:
            area.Font.Color = _color(action.font_color)
        if action.fill is not None:
            area.Interior.Color = _color(action.fill)
        if action.number_format:
            area.NumberFormat = action.number_format
        if action.autofit:
            area.Columns.AutoFit()
        return info
    if isinstance(action, Chart):
        anchor = ws.Range(action.anchor)
        obj = ws.ChartObjects().Add(anchor.Left, anchor.Top, action.width, action.height)
        chart = obj.Chart
        chart.ChartType = {"column": 51, "bar": 57, "line": 4, "scatter": -4169, "pie": 5}[action.kind]
        chart.SetSourceData(area, 2)  # xlColumns
        if action.title:
            chart.HasTitle = True
            chart.ChartTitle.Text = action.title
        return {**info, "name": obj.Name, "kind": action.kind}
    raise TypeError("Unsupported Excel action")


EXAMPLE = [
    {"op": "rename_sheet", "name": "Results"},
    {
        "op": "write",
        "sheet": "Results",
        "start": "A1",
        "values": [["Sample", "Value"], ["A", 10], ["B", 20], ["C", 30], ["Total", None]],
    },
    {"op": "format", "range": "A1:B2", "autofit": True},
    {"op": "format", "range": "A1:B1", "bold": True, "fill": "#185882", "font_color": "#FFFFFF"},
    {"op": "formula", "cell": "B5", "formula": "=SUM(B2:B4)"},
    {"op": "chart", "range": "A1:B4", "anchor": "D2", "title": "Sample results"},
]
READBACK = [
    {"op": "inspect"},
    {"op": "read", "sheet": "Results", "range": "A1:B5", "include_formulas": True},
    {"op": "markdown", "range": "A1:B5"},
]
