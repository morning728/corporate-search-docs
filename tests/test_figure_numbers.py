"""Проверяем реальные DOCX, собранные Pandoc с настройками проекта."""

import os
from pathlib import Path
import shutil
import subprocess
import tempfile
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile


ROOT = Path(__file__).resolve().parents[1]
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def fields(xml):
    stack, values = [], []
    for element in xml.iter():
        if element.tag == W + "fldChar":
            kind = element.get(W + "fldCharType")
            if kind == "begin":
                stack.append(["", "", False])
            elif kind == "separate" and stack:
                stack[-1][2] = True
            elif kind == "end" and stack:
                instruction, value, _ = stack.pop()
                values.append((instruction.strip(), value))
        elif stack and element.tag == W + "instrText":
            stack[-1][0] += element.text or ""
        elif stack and stack[-1][2] and element.tag == W + "t":
            stack[-1][1] += element.text or ""
    return values


class FigureNumberingTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.pandoc = os.environ.get("PANDOC") or shutil.which("pandoc")
        if not cls.pandoc:
            portable = sorted((ROOT / ".tools").glob("pandoc-*/pandoc.exe"))
            if portable:
                cls.pandoc = str(portable[-1])
        if not cls.pandoc:
            raise RuntimeError("Для проверки нужен Pandoc.")

    def convert(self, markdown):
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "figures.docx"
            result = subprocess.run(
                [self.pandoc, "--defaults", str(ROOT / "defaults.yaml"), "--output", str(output)],
                cwd=ROOT, input=markdown, text=True, encoding="utf-8", capture_output=True,
            )
            if result.returncode:
                return result, None
            with ZipFile(output) as package:
                xml = ET.fromstring(package.read("word/document.xml"))
            return result, xml

    @staticmethod
    def figure(identifier, title):
        return f"![{title}](images/search-pipeline.png){{#fig:{identifier}}}\n\n"

    def test_insertion_and_reordering_update_forward_and_backward_references(self):
        cases = [(("alpha",), ["1", "1"]),
                 (("alpha", "beta"), ["1", "2"]),
                 (("beta", "alpha"), ["2", "1"])]
        for order, expected_references in cases:
            with self.subTest(order=order):
                text = "См. [рисунок](#fig:alpha).\n\n"
                text += "".join(self.figure(key, key) for key in order)
                target = "beta" if "beta" in order else "alpha"
                text += f"См. [рисунок](#fig:{target}).\n"
                result, xml = self.convert(text)
                self.assertEqual(result.returncode, 0, result.stderr)
                visible = ["".join(t.text or "" for t in p.iter(W + "t"))
                           for p in xml.iter(W + "p")]
                for number, key in enumerate(order, 1):
                    self.assertIn(f"Рисунок {number} — {key}", visible)
                values = fields(xml)
                self.assertEqual([value for code, value in values if code.startswith("SEQ Figure")],
                                 [str(n) for n in range(1, len(order)+1)])
                self.assertEqual([value for code, value in values if code.startswith("REF FigureNumber_")],
                                 expected_references)
                bookmarks = [e.get(W + "name") for e in xml.iter(W + "bookmarkStart")]
                for number in range(1, len(order)+1):
                    self.assertIn(f"FigureNumber_{number}", bookmarks)

    def test_missing_figure_reference_fails_the_build(self):
        result, _ = self.convert("См. [рисунок](#fig:missing).\n\n" + self.figure("alpha", "Схема"))
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("Не найден рисунок", result.stderr)

    def test_duplicate_figure_identifiers_fail_the_build(self):
        result, _ = self.convert(self.figure("same", "Первая схема") + self.figure("same", "Вторая схема"))
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("Повторяется идентификатор", result.stderr)


if __name__ == "__main__":
    unittest.main()
