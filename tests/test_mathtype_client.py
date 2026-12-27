"""Offline bridge contract tests. No private plugin or Office installation required."""

from copy import deepcopy
import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from pydantic import TypeAdapter, ValidationError

from office_desktop_mcp import mathtype_client as mathtype
from office_desktop_mcp.word import WordAction


def block(**params):
    data = {"op": "mathtype", "latex": "y=2x", **params}
    return TypeAdapter(WordAction).validate_python(data).model_dump()


class MathTypeTests(unittest.TestCase):
    def test_parameters(self):
        for args in (
            {"latex": "   "},
            {"latex": "\x00"},
            {"marker": " a"},
            {"numbered": False, "references": ["ref"]},
            {"marker": "M", "references": ["M"]},
            {"references": ["R", "R"]},
            {"command": "not-a-tool-parameter"},
        ):
            with self.subTest(args=args), self.assertRaises(ValidationError):
                block(**args)

    def test_block_positions_and_references(self):
        text = {"op": "append_paragraph", "text": "See {ref}"}
        actions = [block(numbered=False), text, block(marker="{eq}", references=["{ref}"]), block()]
        ordinary, blocks, slots = mathtype.plan(actions)
        self.assertEqual(len(ordinary), 3)
        self.assertEqual(ordinary[1], text)
        self.assertEqual(ordinary[0]["text"], blocks[0]["marker"])
        self.assertEqual(ordinary[2]["text"], blocks[2]["marker"])
        self.assertNotEqual(blocks[0]["marker"], blocks[2]["marker"])
        self.assertEqual(blocks[1]["marker"], "{eq}")
        self.assertEqual(blocks[1]["references"], ["{ref}"])
        self.assertEqual(slots[1], 1)
        self.assertFalse(slots[0]["numbered"])
        self.assertEqual(slots[2]["references"], 1)

    def test_duplicate_tokens_and_batch_limit(self):
        with self.assertRaises(ValueError):
            mathtype.plan([block(marker="M"), block(references=["M"])])
        with self.assertRaises(ValueError):
            mathtype.plan([block()] * 25)

    def test_explicit_local_entrypoint(self):
        key = "OFFICE_MCP_MATHTYPE2WORD"
        with TemporaryDirectory() as root, patch.dict(os.environ):
            script = Path(root) / "scripts" / "mcp_server.py"
            script.parent.mkdir()
            script.touch()
            for setting in ("", "mcp_server.py", __file__, str(script.with_name("missing.py"))):
                os.environ[key] = setting
                self.assertFalse(mathtype.configured())
            os.environ[key] = str(script)
            self.assertTrue(mathtype.configured())
            self.assertEqual(mathtype.entrypoint(), script)

    def test_reject_missing_objects_number_fields_references_and_native_data(self):
        before = {
            "counts": {"mathtype": 1, "word_equations": 1, "mathtype_native_numbers": 1},
            "quality": {"objects": 1, "references": 1},
        }
        after = {
            "counts": {"mathtype": 2, "word_equations": 1, "mathtype_native_numbers": 2},
            "quality": {"objects": 2, "references": 2, "native_checked": True},
        }
        report = {"inserted": 1, "numbered": 1, "references_added": 1}
        blocks = [block(marker="{eq}", references=["{ref}"])]
        mathtype.verify(blocks, before, after, report)
        for section in after:
            for key in after[section]:
                broken = deepcopy(after)
                broken[section][key] = 0
                with self.subTest(key=key), self.assertRaises(RuntimeError):
                    mathtype.verify(blocks, before, broken, report)

    def test_renderer_error_keeps_only_recovery_record(self):
        with TemporaryDirectory() as directory:
            dest = Path(directory) / "workspace" / "result.docx"
            staging = dest.parent / ".mathtype2word-failed"
            staging.mkdir(parents=True)
            (staging / "request.json").write_text("private content")
            journal = staging / "request.json.recovery.json"
            journal.write_text("{}")
            recovery = Path(directory) / "recovery"
            recovery.mkdir()
            with (
                patch.object(mathtype, "_render", side_effect=ValueError("interrupted")),
                patch.object(mathtype.tempfile, "mkdtemp", return_value=str(recovery)),
                self.assertRaisesRegex(RuntimeError, "recovery state saved"),
            ):
                mathtype.render(None, None, dest, [])
            self.assertEqual(list(recovery.iterdir()), [recovery / journal.name])
            self.assertFalse(dest.exists())
