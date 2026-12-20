"""The kit works in any agent harness: these tests keep it that way.

The skills follow the Agent Skills standard (https://agentskills.io/specification), name no harness, use no
harness-specific paths or tools, and find each other only through SKILL_DIR. The installer puts one copy in the
shared folder ~/.agents/skills and links it for Claude Code; the scripts must run from either path.
"""
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SKILLS = os.path.join(REPO, "skills")
NAMES = sorted(d for d in os.listdir(SKILLS) if os.path.isfile(os.path.join(SKILLS, d, "SKILL.md")))
SPEC_FIELDS = {"name", "description", "license", "compatibility", "metadata", "allowed-tools"}
HARNESS_WORDS = re.compile(r"\b(claude|codex|opencode|gemini|cursor|copilot|windsurf|anthropic|openai)\b", re.I)
# harness folders and someone's own home; OS folders such as ~/Library/Fonts or ~/Documents are fine
HOME_PATHS = re.compile(r"\.agents[/\\]|/Users/[A-Za-z]|/home/[a-z]|[A-Z]:[/\\]+Users[/\\]+[A-Za-z]")


def frontmatter(path):
    with open(path, encoding="utf-8") as f:
        text = f.read()
    m = re.match(r"---\n(.*?)\n---\n", text, re.S)
    assert m, "%s: no frontmatter" % path
    fields = dict(re.findall(r"^([A-Za-z_-]+):\s*(.*)$", m.group(1), re.M))
    return fields, text


class SpecTest(unittest.TestCase):
    def test_frontmatter_follows_the_standard(self):
        self.assertTrue(NAMES)
        for name in NAMES:
            path = os.path.join(SKILLS, name, "SKILL.md")
            fields, text = frontmatter(path)
            with self.subTest(skill=name):
                self.assertLessEqual(set(fields), SPEC_FIELDS, "fields outside the standard")
                self.assertEqual(fields["name"], name, "name must match the folder")
                self.assertRegex(fields["name"], r"^[a-z0-9]+(-[a-z0-9]+)*$")
                self.assertLessEqual(len(fields["name"]), 64)
                self.assertTrue(1 <= len(fields["description"]) <= 1024)
                self.assertTrue(1 <= len(fields.get("compatibility", "x")) <= 500)
                self.assertLess(text.count("\n"), 500, "keep SKILL.md under 500 lines")

    def test_no_harness_names_or_home_paths_in_skills(self):
        for root, _, files in os.walk(SKILLS):
            for f in files:
                if not f.endswith((".md", ".py", ".json", ".txt")):
                    continue
                path = os.path.join(root, f)
                with open(path, encoding="utf-8") as fh:
                    lines = fh.readlines()
                for i, line in enumerate(lines, 1):
                    with self.subTest(file=os.path.relpath(path, REPO), line=i):
                        self.assertNotRegex(line, HARNESS_WORDS)
                        self.assertNotRegex(line, HOME_PATHS)

    def test_subagents_do_not_pin_a_model(self):
        folder = os.path.join(REPO, "adapters", "claude")
        for f in os.listdir(folder):
            fields, _ = frontmatter(os.path.join(folder, f))
            self.assertIn(fields.get("model", "inherit"), ("inherit",), f)


class PluginManifestTest(unittest.TestCase):
    def test_plugin_and_marketplace_agree(self):
        import json
        folder = os.path.join(REPO, ".claude-plugin")
        with open(os.path.join(folder, "plugin.json"), encoding="utf-8") as f:
            plugin = json.load(f)
        with open(os.path.join(folder, "marketplace.json"), encoding="utf-8") as f:
            entry = [p for p in json.load(f)["plugins"] if p["name"] == plugin["name"]][0]
        self.assertEqual(entry["version"], plugin["version"], "bump both versions together")
        for path in plugin["commands"] + plugin["agents"]:
            self.assertTrue(os.path.isfile(os.path.join(REPO, path)), path)


@unittest.skipIf(os.name == "nt" or not shutil.which("bash"), "install.sh needs bash")
class InstallTest(unittest.TestCase):
    def test_install_into_a_clean_home_and_run_from_both_folders(self):
        home = tempfile.mkdtemp()
        try:
            env = dict(os.environ, HOME=home, PYTHON=os.path.join(home, "no-python"))  # skip pip here
            r = subprocess.run(["bash", os.path.join(REPO, "install.sh")], env=env, capture_output=True, text=True, encoding="utf-8")
            self.assertEqual(r.returncode, 0, r.stderr)
            for name in NAMES:
                shared = os.path.join(home, ".agents", "skills", name)
                linked = os.path.join(home, ".claude", "skills", name)
                self.assertTrue(os.path.isfile(os.path.join(shared, "SKILL.md")), name)
                self.assertEqual(os.path.realpath(linked), os.path.realpath(shared), name)
            out = os.path.join(home, "out")
            os.mkdir(out)
            for folder in (".agents", ".claude"):
                skill_dir = os.path.join(home, folder, "skills", "project-plan")  # SKILL_DIR as a harness sees it
                pm = os.path.join(skill_dir, "..", "pm-kit", "scripts", "pm.py")
                example = os.path.join(skill_dir, "..", "pm-kit", "examples", "plan.json")
                r = subprocess.run([sys.executable, pm, "plan", "build", example, "-o",
                                    os.path.join(out, "Plan-%s.xlsx" % folder.strip("."))],
                                   env=dict(os.environ, PM_KIT_NO_RECALC="1"), capture_output=True, text=True, encoding="utf-8")
                with self.subTest(folder=folder):
                    self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
                    self.assertIn("errors 0", r.stdout.strip().splitlines()[-1])
        finally:
            shutil.rmtree(home, ignore_errors=True)


if __name__ == "__main__":
    unittest.main()
