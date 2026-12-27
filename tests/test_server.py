import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from pydantic import TypeAdapter

from office_desktop_mcp import excel, powerpoint, word
from office_desktop_mcp.files import check_package, local_path, publish
from office_desktop_mcp.server import office_examples, request


class FilePolicyTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name).resolve()
        env = patch.dict(os.environ, {"OFFICE_MCP_ROOT": str(self.folder)})
        env.start()
        self.addCleanup(env.stop)

    def test_scope(self):
        self.assertEqual(local_path("data.xlsx", ".xlsx"), self.folder / "data.xlsx")
        for name in ["../escape.xlsx", "a.xlsm", "sub/a.xlsx", "//remote/share/x.xlsx", "name:x.xlsx"]:
            with self.subTest(name=name), self.assertRaises(ValueError):
                local_path(name, ".xlsx")

    def test_no_clobber(self):
        src = self.folder / "in.docx"
        src.write_bytes(b"original")
        dst = local_path("out.docx", ".docx")
        publish(src, dst)
        src.write_bytes(b"modified")
        with self.assertRaises(FileExistsError):
            publish(src, dst)
        self.assertEqual(dst.read_bytes(), b"original")
        with self.assertRaises(FileExistsError):
            local_path("out.docx", ".docx")

    def test_macro_and_link_policy(self):
        for name in ["word/vbaProject.bin", "word/activeX/test.xml", "word/_rels/document.xml.rels"]:
            path = self.folder / "test.docx"
            with ZipFile(path, "w") as z:
                z.writestr("[Content_Types].xml", "<Types/>")
                z.writestr("word/document.xml", "<doc/>")
                z.writestr(
                    name, '<Relationships><Relationship TargetMode="External" Type="link"/></Relationships>'
                )
            with self.subTest(name=name), self.assertRaises(ValueError):
                check_package(path, "word")

    def test_examples_and_mutation_policy(self):
        for name, typ, suffix in [
            ("word", word.WordAction, "docx"),
            ("excel", excel.ExcelAction, "xlsx"),
            ("powerpoint", powerpoint.PowerPointAction, "pptx"),
        ]:
            example = office_examples(name)
            adapter = TypeAdapter(list[typ])
            create = adapter.validate_python(example["create"]["actions"])
            read = adapter.validate_python(example["verify"]["actions"])
            source = self.folder / ("input." + suffix)
            source.touch()
            request(name, create, None, "new." + suffix, None)
            request(name, read, str(source), None, None)
            with self.assertRaises(ValueError):
                request(name, create, str(source), None, None)
            with self.assertRaises(ValueError):
                request(name, [], None, None, None)
