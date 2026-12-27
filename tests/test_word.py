"""Offline tests for Word action validation and Range-based editing."""

from types import SimpleNamespace
import unittest
from unittest.mock import Mock

from pydantic import TypeAdapter, ValidationError

from office_desktop_mcp.word import EXAMPLE, READBACK, WordAction, apply

validate = TypeAdapter(WordAction).validate_python


class WordTests(unittest.TestCase):
    def test_examples_validate(self):
        for item in EXAMPLE + READBACK:
            self.assertEqual(validate(item).op, item["op"])

    def test_fail_closed_on_ambiguous_actions(self):
        invalid = [
            {"op": "append_paragraph", "text": "a\rb"},
            {"op": "append_paragraph", "text": "a", "heading": 10},
            {"op": "equation", "linear": ""},
            {"op": "inspect", "start": -1},
            {"op": "inspect", "extra": "x"},
            {"op": "replace", "find": "x", "replacement": "\x07"},
            {"op": "format", "font": "Arial"},
            {"op": "format", "text": "x"},
            {"op": "format", "text": "x", "paragraph": 1, "bold": True},
            {"op": "format", "table": 0, "bold": True},
            {"op": "format", "start": 9, "end": 9, "italic": True},
            {"op": "format", "end": 9, "italic": True},
            {"op": "add_table", "rows": [["one"], ["two", "three"]]},
            {"op": "add_table", "rows": [["x"] * 20] * 101},
            {"op": "add_table", "rows": [["x"]], "three_line": True},
            {"op": "add_table", "rows": [["x"], ["y"]], "three_line": True, "header": False},
            {"op": "read_table", "start_row": 0},
            {"op": "comment", "text": "", "comment": "review"},
        ]
        for item in invalid:
            with self.subTest(op=item["op"]), self.assertRaises(ValidationError):
                validate(item)

    def test_format_preserves_unspecified_attributes(self):
        rng = SimpleNamespace(Start=0, End=3, Font=SimpleNamespace(Italic=-1))
        doc = SimpleNamespace(Content=SimpleNamespace(End=4), Range=Mock(return_value=rng))
        action = validate({"op": "format", "start": 0, "end": 3, "bold": False})
        self.assertEqual(apply(doc, action), {"start": 0, "end": 3})
        doc.Range.assert_called_once_with(0, 3)
        self.assertEqual(vars(rng.Font), {"Bold": 0, "Italic": -1})

    def test_replacements_are_literal_and_applied_in_reverse_order(self):
        doc = Mock()
        doc.Content.End = 6
        first, last = Mock(Start=0, End=2, Text="^p"), Mock(Start=3, End=5, Text="^p")
        edit_last, edit_first = Mock(), Mock()
        doc.Range.side_effect = [first, last, edit_last, edit_first]
        action = validate({"op": "replace", "find": "^p", "replacement": "fixed", "limit": 2})
        self.assertEqual(apply(doc, action), {"replaced": 2})
        self.assertEqual(first.Find.Execute.call_args.args[0], "^^p")
        self.assertEqual([c.args for c in doc.Range.call_args_list[-2:]], [(3, 5), (0, 2)])
        self.assertEqual((edit_last.Text, edit_first.Text), ("fixed", "fixed"))

    def test_empty_search_result_cannot_edit(self):
        target = Mock()
        target.Find.Execute.return_value = False
        doc = SimpleNamespace(Content=SimpleNamespace(End=6), Range=Mock(return_value=target))
        action = validate({"op": "replace", "find": "absent", "replacement": "test"})
        with self.assertRaises(ValueError):
            apply(doc, action)
        doc.Range.assert_called_once_with(0, 5)

    def test_read_table_strips_only_the_word_cell_terminator(self):
        doc = Mock()
        doc.Tables.Count = 1
        table = doc.Tables.return_value
        table.Uniform = True
        table.Rows.Count = 2
        table.Columns.Count = 1
        table.Cell.return_value.Range.Text = " a \r\x07"
        result = apply(doc, validate({"op": "read_table", "start_row": 2}))
        self.assertEqual(result["rows"], [[" a "]])
        table.Cell.assert_called_once_with(2, 1)

    def test_three_line_table_has_separate_header_rule(self):
        doc = Mock()
        doc.Tables.Count = 0
        doc.Paragraphs.Last.Range.Text = "\r"
        table = doc.Tables.Add.return_value
        top, bottom, header = Mock(), Mock(), Mock()
        table.Borders.side_effect = {-1: top, -3: bottom}.__getitem__
        table.Rows.return_value.Borders.return_value = header
        apply(doc, validate({"op": "add_table", "rows": [["n"], ["7"]], "three_line": True}))
        self.assertEqual(table.Borders.Enable, 0)
        self.assertEqual((top.LineWidth, bottom.LineWidth, header.LineWidth), (12, 12, 6))
        table.Rows.return_value.Borders.assert_called_once_with(-3)

    def test_inspect_bounds(self):
        doc = Mock()
        doc.Content.End = 17
        doc.InlineShapes.Count = 3
        doc.InlineShapes.side_effect = [
            Mock(Type=1, OLEFormat=Mock(ProgID="Equation.DSMT4")),
            Mock(Type=1, OLEFormat=Mock(ProgID="Excel.Sheet.12")),
            Mock(Type=3),
        ]
        doc.Range.return_value.Text = "body"
        result = apply(doc, validate({"op": "inspect", "start": 12, "max_chars": 10}))
        self.assertEqual(result["end"], 16)
        self.assertEqual(result["mathtype"], 1)
        doc.Range.assert_called_once_with(12, 16)
        with self.assertRaises(ValueError):
            apply(doc, validate({"op": "inspect", "start": 17}))


if __name__ == "__main__":
    unittest.main()
