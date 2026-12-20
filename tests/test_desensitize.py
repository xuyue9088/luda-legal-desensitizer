import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "desensitize.py"
SAMPLE = ROOT / "examples" / "sample_contract_synthetic.md"

MINIMAL_CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"""

MINIMAL_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""


def make_synthetic_docx(path: Path, paragraphs: list[str]) -> None:
    body = "".join(
        f"<w:p><w:r><w:t>{p}</w:t></w:r></w:p>" for p in paragraphs
    )
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{body}</w:body></w:document>"
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", MINIMAL_CONTENT_TYPES)
        zf.writestr("_rels/.rels", MINIMAL_RELS)
        zf.writestr("word/document.xml", doc_xml)


def read_docx_xml(path: Path) -> str:
    with zipfile.ZipFile(path, "r") as zf:
        return zf.read("word/document.xml").decode("utf-8")


class TestDesensitizeCLI(unittest.TestCase):
    def test_redact_and_restore_markdown_roundtrip(self):
        with tempfile.TemporaryDirectory() as td:
            td_p = Path(td)
            redacted = td_p / "safe.md"
            map_file = td_p / "mapping.map.json"
            restored = td_p / "restored.md"

            # 1. Redact
            r1 = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPT),
                    "redact",
                    "--input",
                    str(SAMPLE),
                    "--output",
                    str(redacted),
                    "--map",
                    str(map_file),
                ],
                capture_output=True,
                text=True,
                check=True,
            )
            self.assertTrue(redacted.is_file())
            self.assertTrue(map_file.is_file())

            safe_txt = redacted.read_text(encoding="utf-8")
            self.assertNotIn("13800138000", safe_txt)
            self.assertNotIn("320102199001011234", safe_txt)
            self.assertNotIn("南京星辰示例科技有限公司", safe_txt)
            self.assertNotIn("demo@example.com", safe_txt)

            # 2. Restore
            r2 = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPT),
                    "restore",
                    "--input",
                    str(redacted),
                    "--map",
                    str(map_file),
                    "--output",
                    str(restored),
                ],
                capture_output=True,
                text=True,
                check=True,
            )
            self.assertEqual(
                restored.read_text(encoding="utf-8"),
                SAMPLE.read_text(encoding="utf-8"),
            )

    def test_extract_runs_cleanly(self):
        r = subprocess.run(
            [sys.executable, str(SCRIPT), "extract", "--input", str(SAMPLE)],
            capture_output=True,
            text=True,
            check=True,
        )
        self.assertIn("南京星辰示例科技有限公司", r.stdout)

    def test_redact_and_restore_docx_roundtrip(self):
        with tempfile.TemporaryDirectory() as td:
            td_p = Path(td)
            src_docx = td_p / "contract.docx"
            safe_docx = td_p / "safe.docx"
            map_file = td_p / "mapping.map.json"
            restored_docx = td_p / "restored.docx"

            make_synthetic_docx(
                src_docx,
                [
                    "甲方：南京星辰示例科技有限公司，法定代表人：张示例，电话：13800138000。",
                    "身份证号：320102199001011234，电子邮箱：demo@example.com。",
                ],
            )
            subprocess.run(
                [
                    sys.executable,
                    str(SCRIPT),
                    "redact",
                    "--input",
                    str(src_docx),
                    "--output",
                    str(safe_docx),
                    "--map",
                    str(map_file),
                    "--names",
                    "张示例",
                ],
                capture_output=True,
                text=True,
                check=True,
            )
            safe_xml = read_docx_xml(safe_docx)
            self.assertNotIn("南京星辰示例科技有限公司", safe_xml)
            self.assertNotIn("13800138000", safe_xml)
            self.assertNotIn("320102199001011234", safe_xml)
            self.assertNotIn("demo@example.com", safe_xml)

            subprocess.run(
                [
                    sys.executable,
                    str(SCRIPT),
                    "restore",
                    "--input",
                    str(safe_docx),
                    "--map",
                    str(map_file),
                    "--output",
                    str(restored_docx),
                ],
                capture_output=True,
                text=True,
                check=True,
            )
            restored_xml = read_docx_xml(restored_docx)
            self.assertIn("南京星辰示例科技有限公司", restored_xml)
            self.assertIn("13800138000", restored_xml)
            self.assertIn("320102199001011234", restored_xml)
            self.assertIn("demo@example.com", restored_xml)


if __name__ == "__main__":
    unittest.main()
