import json
from pathlib import Path
import re
import sys
import unittest

REPO_ROOT = Path(__file__).resolve().parents[1]
SCRIPTS_DIR = REPO_ROOT / "skills" / "tum-mail" / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

import tummail  # noqa: E402

ALLOWED_ANTIGRAVITY_PLUGIN_KEYS = {
    "name",
    "displayName",
    "version",
    "description",
    "logo",
    "suggestedPrompts",
    "author",
    "homepage",
    "repository",
    "disabled",
}

FORBIDDEN_PERSONAL_PATTERNS = [
    re.compile(r"[\u4e00-\u9fff]"),  # CJK characters
    re.compile(r"haotian", re.I),
    re.compile(r"\bzha\b", re.I),
    re.compile(r"go67faf", re.I),
    re.compile(r"busam", re.I),
    re.compile(r"kiray", re.I),
    re.compile(r"cvml2", re.I),
    re.compile(r"laptop-troutie", re.I),
    re.compile(r"d:\\\\?troutie", re.I),
    re.compile(r"c:\\\\?users\\\\?troutie", re.I),
    re.compile(r"troutie(?!s)", re.I),
]


class TestPrivacyAndPackaging(unittest.TestCase):
    def test_no_cjk_or_personal_identifiers(self) -> None:
        for p in REPO_ROOT.rglob("*"):
            if not p.is_file():
                continue
            rel = p.relative_to(REPO_ROOT).as_posix()
            if rel.startswith(".git/") or "__pycache__/" in rel:
                continue
            if rel == "tests/test_privacy_and_packaging.py":
                continue
            text = p.read_text(encoding="utf-8", errors="ignore")
            for rx in FORBIDDEN_PERSONAL_PATTERNS:
                m = rx.search(text)
                self.assertIsNone(m, f"Forbidden match {rx.pattern!r} found in {rel}: {m.group(0) if m else ''}")

    def test_no_unwanted_meta_files(self) -> None:
        self.assertFalse((REPO_ROOT / "docs" / "packaging-analysis.md").exists())
        self.assertFalse((REPO_ROOT / "CHANGELOG.md").exists())
        self.assertFalse((REPO_ROOT / "examples").exists())

    def test_manifests_are_valid_json_and_conformant(self) -> None:
        ag_manifest = json.loads((REPO_ROOT / "plugin.json").read_text(encoding="utf-8"))
        self.assertTrue(set(ag_manifest.keys()).issubset(ALLOWED_ANTIGRAVITY_PLUGIN_KEYS))
        self.assertEqual(ag_manifest["name"], "tum-mail")
        self.assertEqual(ag_manifest["version"], tummail.VERSION)
        self.assertTrue((REPO_ROOT / ag_manifest["logo"]).is_file())
        self.assertLessEqual(len(ag_manifest["suggestedPrompts"]), 3)

        cc_manifest = json.loads((REPO_ROOT / ".claude-plugin" / "plugin.json").read_text(encoding="utf-8"))
        self.assertEqual(cc_manifest["name"], "tum-mail")
        self.assertEqual(cc_manifest["version"], tummail.VERSION)

        cc_mkt = json.loads((REPO_ROOT / ".claude-plugin" / "marketplace.json").read_text(encoding="utf-8"))
        self.assertEqual(cc_mkt["plugins"][0]["name"], "tum-mail")
        self.assertEqual(cc_mkt["plugins"][0]["version"], tummail.VERSION)

        gem_manifest = json.loads((REPO_ROOT / "gemini-extension.json").read_text(encoding="utf-8"))
        self.assertEqual(gem_manifest["name"], "tum-mail")
        self.assertEqual(gem_manifest["version"], tummail.VERSION)

    def test_skill_md_frontmatter_and_size(self) -> None:
        skill_text = (REPO_ROOT / "skills" / "tum-mail" / "SKILL.md").read_text(encoding="utf-8")
        lines = skill_text.splitlines()
        self.assertLess(len(lines), 250)
        self.assertEqual(lines[0].strip(), "---")
        self.assertIn("name: tum-mail", skill_text)
        self.assertIn("description:", skill_text)
        self.assertTrue((REPO_ROOT / "skills" / "tum-mail" / "references" / "aqs-and-ews.md").is_file())
        self.assertTrue((REPO_ROOT / "skills" / "tum-mail" / "references" / "setup-and-troubleshooting.md").is_file())


if __name__ == "__main__":
    unittest.main()
