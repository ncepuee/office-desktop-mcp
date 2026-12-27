"""Offline checks for PowerPoint validation, routing and object selection."""

import unittest
from types import SimpleNamespace
from unittest.mock import MagicMock

from pydantic import TypeAdapter, ValidationError

from office_desktop_mcp.powerpoint import (
    EXAMPLE,
    READBACK,
    PowerPointAction,
    _hex,
    _rgb,
    apply,
)

action = TypeAdapter(PowerPointAction).validate_python


def slide_with(*names):
    items = [SimpleNamespace(Name=name, ConnectionSiteCount=4) for name in names]
    shapes = MagicMock()
    shapes.Count = len(items)
    shapes.Item.side_effect = lambda i: items[i - 1]
    slide = SimpleNamespace(Shapes=shapes)
    deck = MagicMock()
    deck.Slides.Count = 1
    deck.Slides.Item.return_value = slide
    deck.PageSetup.SlideWidth = 960
    deck.PageSetup.SlideHeight = 540
    return deck, shapes


class PowerPointTests(unittest.TestCase):
    def test_valid_example(self):
        sequence = [action(x) for x in EXAMPLE + READBACK]
        self.assertEqual(sequence[-1].op, "read")
        self.assertEqual(sequence[0].op, "page_size")
        names = set()
        for item in sequence:
            if hasattr(item, "name"):
                self.assertNotIn(item.name, names)
                if item.op == "connect":
                    self.assertIn(item.source, names)
                    self.assertIn(item.target, names)
                names.add(item.name)
        self.assertEqual(len(names), 10)

    def test_unsupported_or_invalid_parameters(self):
        table = dict(op="table", slide=1, name="results", x=0, y=0, width=100, height=80)
        link = dict(op="connect", slide=1, name="link", source="a", target="b")
        for raw in [
            {},
            {"op": "macro"},
            {"op": "read", "path": "unexpected"},
            {"op": "read", "slide": 0},
            {"op": "read", "limit": 9999},
            {"op": "add_slide", "background": "FFFFFFF"},
            {"op": "add_slide", "background": "#FOOBAR"},
            dict(link, source_site=1),
            dict(link, target="A"),
            dict(table, rows=[]),
            dict(table, rows=[["x"], ["a", "b"]]),
            dict(table, rows=[["x"]], height=float("nan")),
        ]:
            with self.subTest(raw=raw), self.assertRaises(ValidationError):
                action(raw)

    def test_office_rgb(self):
        self.assertEqual(_rgb("#2867A4"), 0xA46728)
        self.assertEqual(_hex(_rgb("ff0200")), "#FF0200")

    def test_target_validation_precedes_mutation(self):
        deck, shapes = slide_with("Node", "Other")
        shape = dict(op="shape", slide=1, name="node", x=1, y=5, width=110, height=90)
        link = dict(op="connect", slide=1, name="edge", source="Node", target="Other")
        for raw in [
            shape,
            dict(shape, name="big", width=960),
            dict(shape, name="new", slide=2),
            dict(link, target="missing"),
            dict(link, source_site=5, target_site=1),
            {"op": "page_size", "width": 800, "height": 600},
            {"op": "add_slide", "position": 3},
        ]:
            with self.subTest(raw=raw), self.assertRaises(ValueError):
                apply(deck, action(raw))
        shapes.AddShape.assert_not_called()
        shapes.AddConnector.assert_not_called()
        deck.Slides.Add.assert_not_called()

    def test_duplicate_existing_names(self):
        deck, _ = slide_with("Node", "NODE")
        with self.assertRaisesRegex(ValueError, "not unique"):
            apply(deck, action(dict(op="set_text", slide=1, name="Node", text="New")))

    def test_connector_is_bound_to_both_shapes(self):
        deck, shapes = slide_with("Node", "Other")
        obj = shapes.AddConnector.return_value
        obj.Id = 34
        obj.Left, obj.Top, obj.Width, obj.Height = 20, 30, 90, 0
        raw = dict(op="connect", slide=1, name="edge", source="Node", target="Other")
        result = apply(deck, action(raw))
        self.assertEqual(result["name"], "edge")
        obj.ConnectorFormat.BeginConnect.assert_called_once_with(shapes.Item(1), 1)
        obj.ConnectorFormat.EndConnect.assert_called_once_with(shapes.Item(2), 1)
        obj.RerouteConnections.assert_called_once_with()

    def test_empty_deck(self):
        deck, _ = slide_with()
        deck.Slides.Count = 0
        self.assertEqual(apply(deck, action({"op": "read"}))["slides"], [])
        with self.assertRaises(ValueError):
            apply(deck, action({"op": "read", "slide": 1}))


if __name__ == "__main__":
    unittest.main()
