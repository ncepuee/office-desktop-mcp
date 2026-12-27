"""Native PowerPoint operations. Coordinates and type sizes are in points."""

from typing import Annotated, Literal, Union

from pydantic import BaseModel, ConfigDict, Field, model_validator

Name = Annotated[str, Field(min_length=1, max_length=200, pattern=r"^[^\x00-\x1f]+$")]
Color = Annotated[str, Field(pattern=r"^#?[0-9a-fA-F]{6}$")]
Index = Annotated[int, Field(ge=1, le=100000)]
Text = Annotated[str, Field(max_length=16000)]
Size = Annotated[float, Field(gt=0, le=4032)]
Coord = Annotated[float, Field(ge=0, lt=4032)]
FontSize = Annotated[float, Field(ge=1, le=400)]
Align = Literal["left", "center", "right"]
Cell = Annotated[str, Field(max_length=2000)]


class _Action(BaseModel):
    model_config = ConfigDict(extra="forbid", allow_inf_nan=False)


class Read(_Action):
    """Read one slide by index, or a bounded page of slides and their native objects."""

    op: Literal["read"]
    slide: Index | None = None
    start: Index = 1
    limit: int = Field(default=5, ge=1, le=20)
    max_shapes: int = Field(default=50, ge=1, le=200)


class PageSize(_Action):
    """Set a new deck's canvas before adding slides. Width and height are in points."""

    op: Literal["page_size"]
    width: float = Field(ge=72, le=4032)
    height: float = Field(ge=72, le=4032)


class AddSlide(_Action):
    """Append a blank slide, or insert one at a 1-based position."""

    op: Literal["add_slide"]
    position: Index | None = None
    background: Color | None = None


class _OnSlide(_Action):
    slide: Index


class Background(_OnSlide):
    """Set this slide's solid background, using #RRGGBB."""

    op: Literal["background"]
    color: Color


class _Named(_OnSlide):
    name: Name


class _Box(_Named):
    x: Coord
    y: Coord
    width: Size
    height: Size


class _Label(_Box):
    font: Name = "Arial"
    size: FontSize = 18
    color: Color = "152D43"
    bold: bool = False
    align: Align = "left"


class TextBox(_Label):
    """Add an editable text box, with a name unique on its slide."""

    op: Literal["text_box"]
    text: Text


class Shape(_Label):
    """Add an editable AutoShape, optionally with centered text."""

    op: Literal["shape"]
    kind: Literal["rectangle", "rounded", "ellipse", "diamond", "arrow"] = "rectangle"
    text: Text = ""
    fill: Color | None = "E2EFF2"
    outline: Color | None = None
    align: Align = "center"


class Connect(_Named):
    """Connect two named shapes on this slide. Omit both sites for auto-routing."""

    op: Literal["connect"]
    source: Name
    target: Name
    source_site: Index | None = None
    target_site: Index | None = None
    style: Literal["straight", "elbow", "curve"] = "straight"
    color: Color = "197977"
    weight: float = Field(default=2, gt=0, le=50)
    arrow: bool = True

    @model_validator(mode="after")
    def check_endpoints(self):
        if self.source.casefold() == self.target.casefold():
            raise ValueError("A connector requires two different shape names")
        if (self.source_site is None) != (self.target_site is None):
            raise ValueError("Specify both connection sites or neither")
        return self


class Table(_Box):
    """Add an editable table. Pass a rectangular array of strings."""

    op: Literal["table"]
    rows: list[Annotated[list[Cell], Field(min_length=1, max_length=30)]] = Field(min_length=1, max_length=75)
    font: Name = "Arial"
    size: FontSize = 15
    header: bool = True

    @model_validator(mode="after")
    def check_widths(self):
        if any(len(row) != len(self.rows[0]) for row in self.rows):
            raise ValueError("Table rows must have the same number of columns")
        return self


class SetText(_Named):
    """Replace a named text box or AutoShape's text and optionally restyle it."""

    op: Literal["set_text"]
    text: Text
    font: Name | None = None
    size: FontSize | None = None
    bold: bool | None = None
    color: Color | None = None
    align: Align | None = None


class Move(_Box):
    """Set a named object's position and dimensions, in points."""

    op: Literal["move"]


PowerPointAction = Annotated[
    Union[Read, PageSize, AddSlide, Background, TextBox, Shape, Connect, Table, SetText, Move],
    Field(discriminator="op"),
]


def _rgb(value: str) -> int:
    # Office stores RGB channels in little-endian order.
    return int.from_bytes(bytes.fromhex(value.removeprefix("#")), "little")


def _hex(value: int) -> str:
    return f"#{(value & 0xFFFFFF).to_bytes(3, 'little').hex().upper()}"


def _fill(fill, color):
    fill.Visible = -1 if color else 0
    if color:
        fill.Solid()
        fill.ForeColor.RGB = _rgb(color)


def _background(slide, color):
    slide.FollowMasterBackground = 0
    _fill(slide.Background.Fill, color)


def _find(shapes, name, *, creating=False):
    found = None
    for i in range(1, shapes.Count + 1):
        shape = shapes.Item(i)
        if shape.Name.casefold() == name.casefold():
            if creating or found is not None:
                raise ValueError(f"Name is not unique on the slide: {name!r}")
            found = shape
    if not creating and found is None:
        raise ValueError(f"Shape not found: {name!r}")
    return found


def _text(shape, text, font, size, bold, color, align):
    frame = shape.TextFrame
    span = frame.TextRange
    span.Text = text.replace("\r\n", "\r").replace("\n", "\r")
    if font is not None:
        span.Font.Name = font
        span.Font.NameFarEast = font
    if size is not None:
        span.Font.Size = size
    if bold is not None:
        span.Font.Bold = -1 if bold else 0
    if color is not None:
        span.Font.Color.RGB = _rgb(color)
    if align is not None:
        span.ParagraphFormat.Alignment = {"left": 1, "center": 2, "right": 3}[align]


def _label(shapes, action):
    coords = (action.x, action.y, action.width, action.height)
    if isinstance(action, Shape):
        kind = {"rectangle": 1, "rounded": 5, "ellipse": 9, "diamond": 4, "arrow": 33}
        obj = shapes.AddShape(kind[action.kind], *coords)
        _fill(obj.Fill, action.fill)
        obj.Line.Visible = -1 if action.outline else 0
        if action.outline:
            obj.Line.ForeColor.RGB = _rgb(action.outline)
    else:
        obj = shapes.AddTextbox(1, *coords)
        obj.Line.Visible = 0
        obj.Fill.Visible = 0
    obj.Shadow.Visible = 0
    if action.text:
        frame = obj.TextFrame
        frame.AutoSize = 0
        frame.WordWrap = -1
        frame.VerticalAnchor = 3
        frame.MarginLeft = frame.MarginRight = 0
        frame.MarginTop = frame.MarginBottom = 0
        _text(obj, action.text, action.font, action.size, action.bold, action.color, action.align)
    return obj


def _connect(shapes, action):
    a, b = _find(shapes, action.source), _find(shapes, action.target)
    start, end = action.source_site or 1, action.target_site or 1
    if start > a.ConnectionSiteCount or end > b.ConnectionSiteCount:
        raise ValueError("Connection site does not exist on this shape")
    style = {"straight": 1, "elbow": 2, "curve": 3}[action.style]
    obj = shapes.AddConnector(style, 0, 0, 1, 1)
    obj.ConnectorFormat.BeginConnect(a, start)
    obj.ConnectorFormat.EndConnect(b, end)
    if action.source_site is None:
        obj.RerouteConnections()
    obj.Line.ForeColor.RGB = _rgb(action.color)
    obj.Line.Weight = action.weight
    obj.Line.EndArrowheadStyle = 2 if action.arrow else 1
    return obj


def _table(shapes, action):
    obj = shapes.AddTable(
        len(action.rows), len(action.rows[0]), action.x, action.y, action.width, action.height
    )
    table = obj.Table
    for r, row in enumerate(action.rows, 1):
        header = action.header and r == 1
        for c, text in enumerate(row, 1):
            cell = table.Cell(r, c).Shape
            _fill(cell.Fill, "174561" if header else ("EAF2F4" if r % 2 == 0 else "FFFFFF"))
            _text(cell, text, action.font, action.size, header, "FFFFFF" if header else "152D43", "center")
    return obj


def _geometry(shape):
    return {
        "x": round(shape.Left, 2),
        "y": round(shape.Top, 2),
        "width": round(shape.Width, 2),
        "height": round(shape.Height, 2),
    }


def _describe(shape):
    data = {"name": shape.Name, "id": shape.Id, **_geometry(shape)}
    if shape.Connector:
        data["kind"] = "connector"
        link = shape.ConnectorFormat
        if link.BeginConnected:
            data["source"] = link.BeginConnectedShape.Name
        if link.EndConnected:
            data["target"] = link.EndConnectedShape.Name
    elif shape.HasTable:
        table = shape.Table
        rows, cols = table.Rows.Count, table.Columns.Count
        data.update(kind="table", row_count=rows, column_count=cols)
        data["preview"] = [
            [table.Cell(r, c).Shape.TextFrame.TextRange.Text[:120] for c in range(1, min(cols, 8) + 1)]
            for r in range(1, min(rows, 5) + 1)
        ]
    else:
        data["kind"] = {1: "shape", 17: "text_box", 13: "picture"}.get(shape.Type, "other")
        if shape.HasTextFrame and shape.TextFrame.HasText:
            text = shape.TextFrame.TextRange.Text
            data["text"] = text[:2000]
            data["truncated"] = len(text) > 2000
    return data


def _read(doc, action):
    count = doc.Slides.Count
    first = action.slide or action.start
    if first > count and (count or action.slide is not None):
        raise ValueError(f"Slide {first} does not exist ({count} slides)")
    last = first if action.slide else min(count, first + action.limit - 1)
    slides = []
    for i in range(first, last + 1):
        slide = doc.Slides.Item(i)
        shapes = slide.Shapes
        n = shapes.Count
        entry = {
            "slide": i,
            "shape_count": n,
            "shapes": [_describe(shapes.Item(j)) for j in range(1, min(n, action.max_shapes) + 1)],
        }
        if not slide.FollowMasterBackground and slide.Background.Fill.Type == 1:
            entry["background"] = _hex(slide.Background.Fill.ForeColor.RGB)
        slides.append(entry)
    return {
        "slide_count": count,
        "width": doc.PageSetup.SlideWidth,
        "height": doc.PageSetup.SlideHeight,
        "slides": slides,
    }


def apply(doc, action: PowerPointAction) -> dict:
    """Apply one validated action to a caller-owned presentation."""
    if isinstance(action, Read):
        return _read(doc, action)
    if isinstance(action, PageSize):
        if doc.Slides.Count:
            raise ValueError("Set page_size before creating slides")
        doc.PageSetup.SlideWidth = action.width
        doc.PageSetup.SlideHeight = action.height
        return {"width": doc.PageSetup.SlideWidth, "height": doc.PageSetup.SlideHeight}
    if isinstance(action, AddSlide):
        position = action.position or doc.Slides.Count + 1
        if position > doc.Slides.Count + 1:
            raise ValueError("Slide position is past the end of the deck")
        slide = doc.Slides.Add(position, 12)  # ppLayoutBlank
        if action.background:
            _background(slide, action.background)
        return {"slide": position}
    if action.slide > doc.Slides.Count:
        raise ValueError(f"Slide {action.slide} does not exist")
    slide = doc.Slides.Item(action.slide)
    if isinstance(action, Background):
        _background(slide, action.color)
        return {"slide": action.slide, "background": _hex(_rgb(action.color))}
    if isinstance(action, _Box):
        if (
            action.x + action.width > doc.PageSetup.SlideWidth + 0.01
            or action.y + action.height > doc.PageSetup.SlideHeight + 0.01
        ):
            raise ValueError(f"Object {action.name!r} extends beyond the slide")
    shapes = slide.Shapes
    if isinstance(action, (Move, SetText)):
        obj = _find(shapes, action.name)
        if isinstance(action, Move):
            if obj.Connector:
                raise ValueError("Move the connector's endpoint shapes instead")
            original_lock = obj.LockAspectRatio
            obj.LockAspectRatio = 0
            try:
                obj.Width, obj.Height = action.width, action.height
                obj.Left, obj.Top = action.x, action.y
            finally:
                obj.LockAspectRatio = original_lock
        else:
            if not obj.HasTextFrame or obj.Connector or obj.HasTable:
                raise ValueError("set_text requires a text box or AutoShape")
            _text(obj, action.text, action.font, action.size, action.bold, action.color, action.align)
    else:
        _find(shapes, action.name, creating=True)
        if isinstance(action, (TextBox, Shape)):
            obj = _label(shapes, action)
        elif isinstance(action, Connect):
            obj = _connect(shapes, action)
        elif isinstance(action, Table):
            obj = _table(shapes, action)
        else:
            raise ValueError("Unsupported presentation operation")
        obj.Name = action.name
    return {"slide": action.slide, "name": obj.Name, "id": obj.Id, **_geometry(obj)}


def _example() -> list[dict]:
    actions = [
        {"op": "page_size", "width": 960, "height": 540},
        {"op": "add_slide", "background": "F5F8F9"},
        {
            "op": "text_box",
            "slide": 1,
            "name": "section",
            "x": 60,
            "y": 48,
            "width": 840,
            "height": 24,
            "text": "METHODS     /     01",
            "size": 14,
            "color": "13716F",
            "bold": True,
        },
        {
            "op": "text_box",
            "slide": 1,
            "name": "title",
            "x": 60,
            "y": 86,
            "width": 840,
            "height": 64,
            "text": "From measurements to validation",
            "size": 38,
            "bold": True,
        },
    ]
    for i, (name, label, note, color) in enumerate(
        [
            ("measure", "Measure", "Record test signals", "173A55"),
            ("estimate", "Estimate", "Fit model parameters", "195B70"),
            ("validate", "Validate", "Check unseen cases", "14746F"),
        ]
    ):
        x = 60 + i * 306
        actions.extend(
            [
                {
                    "op": "shape",
                    "slide": 1,
                    "name": name,
                    "kind": "rounded",
                    "x": x,
                    "y": 217,
                    "width": 228,
                    "height": 92,
                    "fill": color,
                    "text": label,
                    "size": 24,
                    "bold": True,
                    "color": "FFFFFF",
                },
                {
                    "op": "text_box",
                    "slide": 1,
                    "name": name + "_note",
                    "x": x,
                    "y": 325,
                    "width": 228,
                    "height": 48,
                    "text": note,
                    "color": "395469",
                    "size": 17,
                    "align": "center",
                },
            ]
        )
    for src, dst in [("measure", "estimate"), ("estimate", "validate")]:
        actions.append(
            {
                "op": "connect",
                "slide": 1,
                "name": src + "_to_" + dst,
                "source": src,
                "target": dst,
                "weight": 2.5,
            }
        )
    return actions


EXAMPLE: list[dict] = _example()
READBACK: list[dict] = [{"op": "read", "slide": 1}]
