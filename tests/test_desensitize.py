import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "desensitize.py"
SAMPLE = ROOT / "examples" / "sample_contract_synthetic.md"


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


if __name__ == "__main__":
    unittest.main()
