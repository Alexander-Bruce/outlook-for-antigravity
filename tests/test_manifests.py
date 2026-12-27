"""Manifest, policy alignment, and SKILL.md integrity tests."""

from __future__ import annotations

import argparse
import json
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS_DIR = str(ROOT / "skills" / "outlook" / "scripts")
if SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, SCRIPTS_DIR)

from outlook_cli import VERSION  # noqa: E402
from outlook_cli.cli import build_parser  # noqa: E402


class TestManifests(unittest.TestCase):
    def test_plugin_json_valid_and_matches_cli_version(self) -> None:
        data = json.loads((ROOT / "plugin.json").read_text(encoding="utf-8"))
        self.assertEqual(data["name"], "outlook")
        self.assertEqual(data["version"], VERSION)
        self.assertTrue((ROOT / data["logo"]).is_file())
        self.assertLessEqual(len(data.get("suggestedPrompts", [])), 3)

    def test_policy_json_covers_all_mutate_subcommands(self) -> None:
        policy = json.loads((ROOT / "policy.json").read_text(encoding="utf-8"))
        known = set(policy["clis"]["outlook"]["knownCommands"]["mutate"])

        parser = build_parser()
        group_action = next(a for a in parser._actions if isinstance(a, argparse._SubParsersAction))
        mutate_parser = group_action.choices["mutate"]
        mutate_sub = next(a for a in mutate_parser._actions if isinstance(a, argparse._SubParsersAction))
        actual = set(mutate_sub.choices.keys())

        self.assertEqual(actual, known, f"Mismatch between CLI mutate subcommands and policy.json: diff={actual ^ known}")

    def test_sidecar_json_and_skill_frontmatter(self) -> None:
        sidecar = json.loads((ROOT / "sidecars" / "settings" / "sidecar.json").read_text(encoding="utf-8"))
        self.assertTrue(sidecar["has_web_ui"])
        self.assertTrue((ROOT / "sidecars" / "settings" / sidecar["args"][0]).is_file())

        skill_md = (ROOT / "skills" / "outlook" / "SKILL.md").read_text(encoding="utf-8")
        self.assertTrue(skill_md.startswith("---\n"))
        self.assertIn("name: outlook", skill_md)
        self.assertIn("description:", skill_md)


if __name__ == "__main__":
    unittest.main()
