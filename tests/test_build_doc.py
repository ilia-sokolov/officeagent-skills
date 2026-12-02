import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


BUILDER = (
    Path(__file__).resolve().parents[1]
    / "start-from-company-template" / "scripts" / "build_doc.py"
)


def add_control(parent, name_type, name, *, block=False):
    control = OxmlElement("w:sdt")
    properties = OxmlElement("w:sdtPr")
    key = OxmlElement(f"w:{name_type}")
    key.set(qn("w:val"), name)
    properties.append(key)
    properties.append(OxmlElement("w:showingPlcHdr"))
    control.append(properties)
    content = OxmlElement("w:sdtContent")
    control.append(content)
    run = OxmlElement("w:r")
    placeholder = OxmlElement("w:t")
    placeholder.text = "Enter owner"
    run.append(placeholder)
    if block:
        paragraph = OxmlElement("w:p")
        content.append(paragraph)
        paragraph.append(run)
        parent.insert_element_before(control, "w:sectPr")
    else:
        content.append(run)
        parent.append(control)


class BuildDocTests(unittest.TestCase):
    def setUp(self):
        workspace = tempfile.TemporaryDirectory()
        self.addCleanup(workspace.cleanup)
        folder = Path(workspace.name)
        self.source = folder / "source.docx"
        self.plan = folder / "plan.json"
        self.output = folder / "output.docx"

    def build(self, document, plan):
        document.save(self.source)
        self.plan.write_text(json.dumps(plan), encoding="utf-8")
        return subprocess.run(
            [sys.executable, str(BUILDER), str(self.source), str(self.plan), str(self.output)],
            capture_output=True,
            text=True,
        )

    def test_fill_repeated_content_controls_by_tag_or_title(self):
        for name_type in ("tag", "alias"):
            with self.subTest(name_type=name_type):
                document = Document()
                add_control(document.add_paragraph()._p, name_type, "owner")
                add_control(document.element.body, name_type, "owner", block=True)
                add_control(document.add_paragraph()._p, name_type, "approver")

                result = self.build(document, {"controls": {"owner": "KYC Operations"}})

                self.assertEqual(result.returncode, 0, result.stderr)
                controls = list(Document(self.output).element.body.iter(qn("w:sdt")))
                values = [
                    "".join(node.text or "" for node in control.iter(qn("w:t")))
                    for control in controls
                ]
                self.assertEqual(values, ["KYC Operations", "KYC Operations", "Enter owner"])
                for control in controls[:2]:
                    self.assertIsNone(control.find(".//" + qn("w:showingPlcHdr")))

    def test_reject_horizontal_and_vertical_merges_without_overwriting_output(self):
        for row, column in ((0, 1), (1, 0)):
            with self.subTest(merged_with=(row, column)):
                document = Document()
                table = document.add_table(rows=2, cols=2)
                table.cell(0, 0).merge(table.cell(row, column))
                self.output.write_bytes(b"existing output")

                result = self.build(document, {
                    "tables": [{"index": 1, "rows": [["Control", "Change"], ["CDD", "Record rationale"]]}],
                })

                self.assertNotEqual(result.returncode, 0)
                self.assertIn("table 1 has merged cells", result.stderr)
                self.assertEqual(self.output.read_bytes(), b"existing output")

    def test_fill_unmerged_table_alongside_untouched_merged_table(self):
        document = Document()
        merged = document.add_table(rows=1, cols=2)
        merged.cell(0, 0).merge(merged.cell(0, 1)).text = "Instructions"
        document.add_table(rows=1, cols=2)
        rows = [["Control", "Change"], ["CDD", "Record rationale"]]

        result = self.build(document, {"tables": [{"index": 2, "rows": rows}]})

        self.assertEqual(result.returncode, 0, result.stderr)
        first, second = Document(self.output).tables
        self.assertEqual(first.cell(0, 0).text, "Instructions")
        self.assertEqual(first.cell(0, 0)._tc.grid_span, 2)
        self.assertEqual([[cell.text for cell in row.cells] for row in second.rows], rows)
