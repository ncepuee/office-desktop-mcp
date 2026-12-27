"""Validate Excel operation schemas and behavior without a Windows host."""

import unittest
from types import SimpleNamespace
from unittest.mock import MagicMock

from pydantic import TypeAdapter, ValidationError

from office_desktop_mcp.excel import EXAMPLE, READBACK, ExcelAction, apply

decode = TypeAdapter(ExcelAction).validate_python


class ExcelTest(unittest.TestCase):
    def setUp(self):
        self.sheet = MagicMock()
        self.sheet.Name = "Measurements"
        self.book = SimpleNamespace(Worksheets=MagicMock())
        self.book.Worksheets.Count = 1
        self.book.Worksheets.Item.return_value = self.sheet

    def perform(self, **request):
        return apply(self.book, decode(request))

    def test_samples(self):
        for request in EXAMPLE + READBACK:
            self.assertEqual(decode(request).op, request["op"])

    def test_bad_address(self):
        invalid = (
            "XFE1",
            "A1048577",
            "A0",
            "G7:F2",
            "A1:A10001",
            "A1:",
            "A1;B1",
            "foo!A1",
            "[Book]Sheet!A1",
            "Sheet1!B4",
            "A:A",
            "x",
            "=A1",
        )
        for address in invalid:
            with self.subTest(address=address), self.assertRaises(ValidationError):
                decode({"op": "read", "range": address})
        self.assertEqual(decode({"op": "read", "range": "xfd1048576"}).range, "XFD1048576")

    def test_no_implicit_fallback(self):
        for key in (2, "measurements", "1", "Missing"):
            with self.subTest(sheet=key), self.assertRaises(ValueError):
                self.perform(op="read", sheet=key, range="A1")
        self.sheet.Range.assert_not_called()
        for key in (False, True, "", "x/y", 0):
            with self.subTest(sheet=key), self.assertRaises(ValidationError):
                decode({"op": "read", "sheet": key, "range": "A1"})

    def test_literals(self):
        area = self.sheet.Range.return_value
        area.HasFormula = False
        self.perform(op="write", values=[["=A2*2", "+123", "001", "@item", -1]])
        self.assertEqual(area.Value2, (("'=A2*2", "'+123", "'001", "'@item", -1),))
        area.HasFormula = None  # mixed formula/text result is unsafe
        with self.assertRaises(ValueError):
            self.perform(op="write", values=[["=A2*2", 3]])

    def test_write_shape_and_bounds(self):
        for data in ([], [[]], [[0], []], [[1], [1, 2]], [[float("inf")]], [["\x00"]], [[10**15]]):
            with self.subTest(data=data), self.assertRaises(ValidationError):
                decode({"op": "write", "values": data})
        with self.assertRaises(ValidationError):
            decode({"op": "write", "start": "XFD1", "values": [[1, 2]]})
        with self.assertRaises(ValidationError):
            decode({"op": "write", "values": [[1]], "formula": "=A1+B1"})

    def test_supported_formulas_only(self):
        bad = (
            "=SUM([other]sheet!B1:B3)",
            "=B1+D8",
            "=SUM(A1:E9)",
            "=SUM(A1:A10001)",
            "=INDIRECT(A1)",
            "=AVERAGE(foo)",
            "=XFE1*2",
            "=B1*2+2",
            "42",
            "=A1!B4",
            "=A1|B2",
        )
        for expr in bad:
            with self.subTest(formula=expr), self.assertRaises(ValidationError):
                decode({"op": "formula", "cell": "D8", "formula": expr})
        for expr in ("=sum(a1:a9)", "=B3*1.5", "=A1+XFD1", "=STDEV.S(B1:B8)"):
            got = decode({"op": "formula", "cell": "D8", "formula": expr})
            self.assertEqual(got.formula, expr.upper())

    def test_projection_copies_without_deleting_columns(self):
        source = self.sheet.Range.return_value
        source.Value2 = (("a", "b"), (1, 2))
        output = self.book.Worksheets.Add.return_value
        output.Range.return_value.HasFormula = False
        args = {"op": "project_columns", "range": "C2:D3", "name": "Summary"}
        for bad in ([1], [1, 1], [0, 1]):
            with self.assertRaises(ValidationError):
                decode({**args, "order": bad})
        self.perform(**args, order=[2, 1])
        self.assertEqual(output.Range.return_value.Value2, (("'b", "'a"), (2, 1)))
        self.sheet.Columns.assert_not_called()
        self.assertEqual(source.Value2, (("a", "b"), (1, 2)))

    def test_read_and_markdown(self):
        area = self.sheet.Range.return_value
        area.Value2 = 42.0
        self.assertEqual(self.perform(op="read", range="B2")["values"], [[42.0]])
        area.Value2 = (("a", "b"), ("one|two", "a\nb"))
        actual = self.perform(op="markdown", range="A1:B2")["markdown"]
        self.assertEqual(actual, "| a | b |\n| --- | --- |\n| one\\|two | a<br>b |")
