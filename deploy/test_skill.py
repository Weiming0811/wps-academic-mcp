"""Offline checks for the bundled Skill and its in-place update policy."""
import hashlib
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

import configure

ROOT = Path(__file__).resolve().parents[1]
SKILL = ROOT / "skills" / configure.NAME


class SkillTests(unittest.TestCase):
    def test_routes_and_readback(self):
        text = (SKILL / "SKILL.md").read_text("utf-8")
        for tool in ("wps_word_get_active_document", "wps_word_get_paragraphs",
                     "wps_word_find_replace", "wps_common_save", "wps_convert_to_pdf",
                     "wps_mathtype_native", "wps_mathtype_insert", "wps_endnote_validate",
                     "Origin MCP", "PPTX", "回读", "只读审阅"):
            self.assertIn(tool, text)
        self.assertNotIn("不依赖 MCP 写正文", text)
        self.assertIn("每类修改都要调用对应的写工具", text)
        installer = (ROOT / "deploy/install.ps1").read_text("utf-8-sig")
        self.assertIn("'configure.py'),$destination,$homeDir,$src", installer)

    def test_upgrade_only_known_template(self):
        with tempfile.TemporaryDirectory(dir=ROOT.parent) as d:
            target = Path(d)
            extra = target / "notes.md"
            extra.write_bytes(b"local notes")
            entry = target / "SKILL.md"
            with patch.object(configure, "LEGACY_ENTRY", hashlib.sha256(b"old\n").hexdigest()):
                self.assertFalse(configure.upgrade_skill(SKILL, target))
                entry.write_bytes(b"old\r\n")
                self.assertTrue(configure.upgrade_skill(SKILL, target))
                self.assertEqual(entry.read_bytes(), (SKILL / "SKILL.md").read_bytes())
                self.assertFalse(configure.upgrade_skill(SKILL, target))
                entry.write_bytes(b"user-edited")
                self.assertFalse(configure.upgrade_skill(SKILL, target))
                self.assertEqual(entry.read_bytes(), b"user-edited")
                self.assertEqual(extra.read_bytes(), b"local notes")


if __name__ == "__main__":
    unittest.main()
