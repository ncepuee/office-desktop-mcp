"""Word actions that operate only on the supplied document's main story."""

from typing import Annotated, Literal, Self, Union

from pydantic import BaseModel, ConfigDict, Field, model_validator


# Word treats carriage returns, end-of-cell marks and field delimiters as
# structural control characters. Keep text input separate from those controls.
Text = Annotated[str, Field(min_length=1, max_length=32000, pattern=r"^[^\x00-\x1f]+$")]
CellText = Annotated[str, Field(max_length=4096, pattern=r"^[^\x00-\x1f]*$")]
Needle = Annotated[str, Field(min_length=1, max_length=120, pattern=r"^[^\x00-\x1f]+$")]
Index = Annotated[int, Field(ge=1)]
Alignment = Literal["left", "center", "right", "justify"]


class _Action(BaseModel):
    model_config = ConfigDict(extra="forbid")


class Inspect(_Action):
    """Return a bounded excerpt and document counts. Positions are Word offsets."""

    op: Literal["inspect"]
    start: int = Field(default=0, ge=0)
    max_chars: int = Field(default=4000, ge=1, le=32000)


class AppendParagraph(_Action):
    """Append a paragraph. Use heading 1..9 for a built-in heading style."""

    op: Literal["append_paragraph"]
    text: Text
    heading: int = Field(default=0, ge=0, le=9)


class Replace(_Action):
    """Replace up to limit literal, case-sensitive, non-overlapping matches."""

    op: Literal["replace"]
    find: Needle
    replacement: CellText
    limit: int = Field(default=1, ge=1, le=500)


class Format(_Action):
    """Target one text occurrence, 1-based paragraph or table, or [start, end)."""

    op: Literal["format"]
    text: Needle | None = None
    occurrence: Index = 1
    paragraph: Index | None = None
    table: Index | None = None
    start: int | None = Field(default=None, ge=0)
    end: int | None = Field(default=None, ge=1)
    font: Needle | None = None
    font_east_asia: Needle | None = None
    size_pt: float | None = Field(default=None, ge=1, le=1638)
    bold: bool | None = None
    italic: bool | None = None
    alignment: Alignment | None = None

    @model_validator(mode="after")
    def validate_target(self) -> Self:
        if (self.start is None) != (self.end is None):
            raise ValueError("Supply both start and end")
        if self.start is not None and self.start >= self.end:
            raise ValueError("The range must be nonempty")
        targets = (self.text, self.paragraph, self.table, self.start)
        if sum(v is not None for v in targets) != 1:
            raise ValueError("Choose exactly one text, paragraph, table or offset range")
        if self.occurrence != 1 and self.text is None:
            raise ValueError("occurrence applies to text only")
        styles = (self.font, self.font_east_asia, self.size_pt, self.bold, self.italic, self.alignment)
        if all(v is None for v in styles):
            raise ValueError("Specify at least one format property")
        return self


class AddTable(_Action):
    """Append a rectangular table of plain strings, optionally with a header."""

    op: Literal["add_table"]
    rows: list[Annotated[list[CellText], Field(min_length=1, max_length=63)]] = Field(
        min_length=1, max_length=500
    )
    header: bool = True
    borders: bool = True
    three_line: bool = Field(default=False, description="Use only top, header and bottom rules")

    @model_validator(mode="after")
    def validate_grid(self) -> Self:
        if len({len(row) for row in self.rows}) != 1:
            raise ValueError("All rows must have the same width")
        if len(self.rows) * len(self.rows[0]) > 2000:
            raise ValueError("Use at most 2000 cells per table")
        if self.three_line and (not self.header or not self.borders or len(self.rows) < 2):
            raise ValueError("Three-line layout requires borders, a header and at least one data row")
        return self


class ReadTable(_Action):
    """Read a rectangular region from a regular table, 1-based."""

    op: Literal["read_table"]
    table: Index = 1
    start_row: Index = 1
    max_rows: int = Field(default=30, ge=1, le=100)


class Comment(_Action):
    """Anchor a new Word comment to an exact text occurrence."""

    op: Literal["comment"]
    text: Needle
    occurrence: Index = 1
    comment: Text


class Equation(_Action):
    """Append a native Word equation using Word linear UnicodeMath syntax."""

    op: Literal["equation"]
    linear: Text


class MathType(_Action):
    """Insert editable MathType OLE from LaTeX. Append here, or fill one existing body marker.
    Numbered by default. Each inline reference marker must occur exactly once in body text.
    MathType blocks are materialized after all ordinary Word actions.
    """

    op: Literal["mathtype"]
    latex: str = Field(min_length=1, max_length=8000)
    marker: Needle | None = None
    numbered: bool = True
    references: list[Needle] = Field(default_factory=list, max_length=12)

    @model_validator(mode="after")
    def validate_block(self) -> Self:
        if not self.latex.strip() or "\0" in self.latex:
            raise ValueError("Provide nonempty LaTeX without NUL characters")
        if self.references and not self.numbered:
            raise ValueError("References require a numbered MathType object")
        tokens = self.references + ([self.marker] if self.marker is not None else [])
        if len(set(tokens)) != len(tokens) or any(token.strip() != token for token in tokens):
            raise ValueError("Use unique, trimmed markers")
        return self


WordAction = Annotated[
    Union[Inspect, AppendParagraph, Replace, Format, AddTable, ReadTable, Comment, Equation, MathType],
    Field(discriminator="op"),
]


def _matches(doc, text: str, limit: int):
    """Use Word's own offsets. Do not use Python string indices as COM positions."""
    cursor = 0
    end = doc.Content.End - 1
    found = []
    while cursor < end and len(found) < limit:
        rng = doc.Range(cursor, end)
        finder = rng.Find
        finder.ClearFormatting()
        # Escape carets to disable Word's special codes such as ^p and ^t.
        if not finder.Execute(text.replace("^", "^^"), True, False, False, False, False, True, 0, False):
            break
        if rng.Start < cursor or rng.End > end or rng.End <= cursor:
            raise ValueError("Word search escaped the requested range")
        if rng.Text == text:
            found.append((rng.Start, rng.End))
        cursor = rng.End
    return found


def _occurrence(doc, text: str, index: int):
    if index > 500:
        raise ValueError("At most 500 occurrences can be searched")
    matches = _matches(doc, text, index)
    if len(matches) < index:
        raise ValueError("Requested text occurrence not found")
    return doc.Range(*matches[-1])


def _append_point(doc, heading: int = 0):
    last = doc.Paragraphs.Last.Range
    # A paragraph between adjacent tables keeps Word from merging the tables.
    if last.Text != "\r" or (doc.Tables.Count and doc.Tables(doc.Tables.Count).Range.End == last.Start):
        end = doc.Content.End - 1
        doc.Range(end, end).InsertAfter("\r")
    last = doc.Paragraphs.Last.Range
    last.Style = -1 - heading  # wdStyleNormal=-1, wdStyleHeading1..9=-2..-10
    return doc.Range(last.Start, last.Start)


def _format_range(doc, action: Format):
    if action.text is not None:
        return _occurrence(doc, action.text, action.occurrence)
    if action.paragraph is not None:
        if action.paragraph > doc.Paragraphs.Count:
            raise ValueError("Paragraph index out of bounds")
        return doc.Paragraphs(action.paragraph).Range
    if action.table is not None:
        if action.table > doc.Tables.Count:
            raise ValueError("Table index out of bounds")
        return doc.Tables(action.table).Range
    if action.end > doc.Content.End - 1:
        raise ValueError("Range exceeds the main story")
    return doc.Range(action.start, action.end)


def apply(doc, action: WordAction) -> dict:
    """Run a validated action. The caller owns document and app lifecycle."""
    if isinstance(action, Inspect):
        length = doc.Content.End - 1
        if action.start > length:
            raise ValueError("Start exceeds the main story")
        end = min(length, action.start + action.max_chars)
        objects = 0
        for idx in range(1, doc.InlineShapes.Count + 1):
            shape = doc.InlineShapes(idx)
            if shape.Type == 1 and str(shape.OLEFormat.ProgID).casefold() == "equation.dsmt4":
                objects += 1
        return {
            "text": doc.Range(action.start, end).Text or "",
            "start": action.start,
            "end": end,
            "length": length,
            "paragraphs": doc.Paragraphs.Count,
            "tables": doc.Tables.Count,
            "comments": doc.Comments.Count,
            "equations": doc.OMaths.Count,
            "mathtype": objects,
        }

    if isinstance(action, AppendParagraph):
        point = _append_point(doc, action.heading)
        start = point.Start
        point.InsertAfter(action.text)
        return {"start": start, "end": doc.Content.End - 1, "heading": action.heading}

    if isinstance(action, Replace):
        matches = _matches(doc, action.find, action.limit)
        if not matches:
            raise ValueError("No matching text to replace")
        for start, end in reversed(matches):
            doc.Range(start, end).Text = action.replacement
        return {"replaced": len(matches)}

    if isinstance(action, Format):
        rng = _format_range(doc, action)
        if action.font is not None:
            rng.Font.Name = action.font
        if action.font_east_asia is not None:
            rng.Font.NameFarEast = action.font_east_asia
        if action.size_pt is not None:
            rng.Font.Size = action.size_pt
        if action.bold is not None:
            rng.Font.Bold = -1 if action.bold else 0
        if action.italic is not None:
            rng.Font.Italic = -1 if action.italic else 0
        if action.alignment is not None:
            rng.ParagraphFormat.Alignment = ["left", "center", "right", "justify"].index(action.alignment)
        return {"start": rng.Start, "end": rng.End}

    if isinstance(action, AddTable):
        rows, cols = len(action.rows), len(action.rows[0])
        table = doc.Tables.Add(_append_point(doc), rows, cols)
        table.Borders.Enable = -1 if action.borders and not action.three_line else 0
        for r, row in enumerate(action.rows, 1):
            for c, value in enumerate(row, 1):
                table.Cell(r, c).Range.Text = value
        if action.header:
            table.Rows(1).Range.Font.Bold = -1
            table.Rows(1).HeadingFormat = -1
        if action.three_line:
            # wdBorderTop=-1, wdBorderBottom=-3. Word stores widths in eighths of a point.
            for owner, edge, width in ((table, -1, 12), (table, -3, 12), (table.Rows(1), -3, 6)):
                border = owner.Borders(edge)
                border.LineStyle = 1  # wdLineStyleSingle
                border.LineWidth = width
        return {"table": doc.Tables.Count, "rows": rows, "columns": cols}

    if isinstance(action, ReadTable):
        if action.table > doc.Tables.Count:
            raise ValueError("Table index out of bounds")
        table = doc.Tables(action.table)
        nrows, ncols = table.Rows.Count, table.Columns.Count
        if not table.Uniform or action.start_row > nrows:
            raise ValueError("Expected a uniform table and an existing start row")
        end = min(nrows, action.start_row + action.max_rows - 1)
        rows = [
            [table.Cell(r, c).Range.Text.removesuffix("\r\x07") for c in range(1, ncols + 1)]
            for r in range(action.start_row, end + 1)
        ]
        return {"rows": rows, "total_rows": nrows, "columns": ncols, "end_row": end}

    if isinstance(action, Comment):
        rng = _occurrence(doc, action.text, action.occurrence)
        added = doc.Comments.Add(rng, action.comment)
        return {"comment": added.Index}

    if isinstance(action, Equation):
        point = _append_point(doc)
        start = point.Start
        point.InsertAfter(action.linear)
        equation = doc.OMaths.Add(doc.Range(start, doc.Content.End - 1))
        equation.OMaths(1).BuildUp()
        return {"equations": doc.OMaths.Count}

    raise ValueError("Unknown Word action")


EXAMPLE: list[dict] = [
    {"op": "append_paragraph", "text": "Research notes", "heading": 1},
    {"op": "append_paragraph", "text": "Draft result"},
    {"op": "replace", "find": "Draft", "replacement": "Verified"},
    {"op": "format", "text": "Verified result", "bold": True, "size_pt": 12},
    {"op": "comment", "text": "Verified", "comment": "Checked against the table."},
    {"op": "equation", "linear": "x^2+y^2=z^2"},
    {"op": "add_table", "rows": [["Sample", "Value"], ["A", "17"], ["B", "29"]], "three_line": True},
]
READBACK: list[dict] = [{"op": "inspect"}, {"op": "read_table", "table": 1}]
