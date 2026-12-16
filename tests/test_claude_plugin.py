from __future__ import annotations

import json
import re
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import sync_claude_plugin as plugin_sync  # noqa: E402

PLUGIN = ROOT / "plugins" / "officeagent"
IMAGES = {".png", ".jpg", ".jpeg", ".gif", ".webp"}


def manifest() -> dict:
    return json.loads((PLUGIN / ".claude-plugin" / "plugin.json").read_text(encoding="utf-8"))


def server() -> dict:
    return json.loads((PLUGIN / ".mcp.json").read_text(encoding="utf-8"))["mcpServers"]["officeagent"]


class PluginContentTests(unittest.TestCase):
    def test_the_plugin_carries_the_repository_skills_licence_and_icon_unchanged(self) -> None:
        self.assertEqual([], plugin_sync.problems(),
                         "run python scripts/sync_claude_plugin.py after changing a skill")

    def test_the_readme_says_what_it_runs_and_sends_in_enough_words(self) -> None:
        readme = (PLUGIN / "README.md").read_text(encoding="utf-8")
        prose = re.sub(r"```.*?```", "", readme, flags=re.DOTALL)
        self.assertGreaterEqual(len(prose.split()), 40)
        for section in ("## What it runs and what data it sends", "## Privacy Policy", "## Requirements"):
            self.assertIn(section, readme)
        self.assertIn(f"version {plugin_sync.pinned_version()}", readme)


class SkillsOnlyDirectoryTests(unittest.TestCase):
    def test_setup_examples_are_detected_even_in_prose_and_code_blocks(self) -> None:
        with TemporaryDirectory() as tmp, patch.object(plugin_sync, "SKILLS_PLUGIN", Path(tmp)):
            readme = Path(tmp) / "README.md"
            for example in ("Do not install packages", "```\ndotnet restore\n```", "NuGet.Config",
                            "npm", "$TOKEN", ".mcp.json", "officeagent --help", "SessionStart"):
                with self.subTest(example=example):
                    readme.write_text(example, encoding="utf-8")
                    self.assertTrue(plugin_sync.text_problems(readme))

    def test_link_exceptions_do_not_extend_to_skills_or_manifest_prose(self) -> None:
        with TemporaryDirectory() as tmp, patch.object(plugin_sync, "SKILLS_PLUGIN", Path(tmp)):
            root = Path(tmp)
            url = "https://example.org/docs"
            readme = root / "README.md"
            readme.write_text(f"[Guide]({url})", encoding="utf-8")
            self.assertEqual([], plugin_sync.text_problems(readme))
            skill = root / "skills" / "example" / "SKILL.md"
            skill.parent.mkdir(parents=True)
            skill.write_text(f"[Guide]({url})", encoding="utf-8")
            self.assertTrue(plugin_sync.text_problems(skill))
            manifest_file = root / ".claude-plugin" / "plugin.json"
            manifest_file.parent.mkdir()
            fields = {"homepage": url, "author": {"url": url}, "description": url, "keywords": ["npm"]}
            manifest_file.write_text(json.dumps(fields), encoding="utf-8")
            errors = plugin_sync.text_problems(manifest_file)
            self.assertEqual(2, len(errors))
            self.assertIn("description", errors[0])
            self.assertIn("keywords", errors[1])

    def test_sync_keeps_directory_guidance_and_excludes_developer_recipes(self) -> None:
        with TemporaryDirectory() as tmp, patch.object(plugin_sync, "SKILLS_PLUGIN", Path(tmp)):
            integration = Path(tmp) / "skills" / "officeagent-integration"
            integration.mkdir(parents=True)
            skill = integration / "SKILL.md"
            skill.write_bytes(b"Directory guidance")
            plugin_sync.sync_skills_plugin()
            self.assertEqual(b"Directory guidance", skill.read_bytes())
            self.assertFalse((integration / "references").exists())
            review = Path("skills/word-document-review/SKILL.md")
            self.assertTrue((Path(tmp) / review).is_file())
            self.assertEqual([], plugin_sync.text_problems(Path(tmp) / review))
            self.assertTrue((PLUGIN / "skills/officeagent-integration/references/recipes.md").is_file())


class PluginDirectoryRuleTests(unittest.TestCase):
    """The automated checks Anthropic's directory runs, as its pre-submission checklist states them."""

    def test_the_name_is_a_distinctive_kebab_case_identifier(self) -> None:
        name = manifest()["name"]
        self.assertRegex(name, r"^[a-z0-9](?:[a-z0-9-]{0,62}[a-z0-9])?$")
        self.assertNotIn(name, {"claude", "anthropic", "official", "plugin", "mcp", "test"})
        for field in ("description", "author", "version", "license"):
            self.assertIn(field, manifest())

    def test_files_stay_within_what_the_directory_inspects(self) -> None:
        files = [path for path in PLUGIN.rglob("*") if path.is_file()]
        self.assertLessEqual(len(files), 512)
        for path in files:
            relative = path.relative_to(PLUGIN).as_posix()
            self.assertFalse(path.is_symlink(), relative)
            self.assertNotIn(path.name, {".DS_Store", "Thumbs.db", "desktop.ini"}, relative)
            self.assertRegex(relative, r"^[A-Za-z0-9._/-]+$")
            if path.suffix.lower() in IMAGES:
                continue
            self.assertLess(path.stat().st_size, 256 * 1024, relative)
            path.read_text(encoding="utf-8")  # text only: any other binary is held for review
        self.assertFalse((PLUGIN / "bin").exists(), "a top-level bin/ stops claude.ai and Cowork installing it")

    def test_the_server_runs_from_a_lock_pinned_to_the_manifest_version(self) -> None:
        # The directory holds a bare uvx or npx launcher for review; it wants a lock file beside
        # the manifest that declares the server, with exact versions, sources and hashes.
        entry = server()
        self.assertEqual("uv", entry["command"])
        self.assertEqual(plugin_sync.LAUNCHER, entry["args"])
        self.assertEqual(manifest()["version"], plugin_sync.pinned_version())
        self.assertEqual(manifest()["version"], plugin_sync.locked_version())
        self.assertFalse(any(name in {".npmrc", "uv.toml", "pip.conf"} for name in
                             (path.name for path in PLUGIN.rglob("*"))), "no custom package source")

    def test_the_lock_takes_every_wheel_from_pypi_by_hash(self) -> None:
        lock = (PLUGIN / "uv.lock").read_text(encoding="utf-8")
        self.assertNotIn("[[tool.uv.index]]", (PLUGIN / "pyproject.toml").read_text(encoding="utf-8"))
        sources = re.findall(r'source = \{ registry = "([^"]+)" \}', lock)
        self.assertEqual(["https://pypi.org/simple"], sources)
        wheels = re.findall(r'\{ url = "([^"]+)", hash = "sha256:([0-9a-f]{64})"', lock)
        version = plugin_sync.pinned_version()
        # One wheel for each platform the README promises.
        self.assertEqual(
            {"macosx_15_0_arm64", "macosx_15_0_x86_64", "manylinux_2_27_aarch64", "manylinux_2_27_x86_64",
             "win_amd64", "win_arm64"},
            {url.rsplit("/", 1)[-1].removeprefix(f"officeagent_mcp-{version}-py3-none-").removesuffix(".whl")
             for url, _ in wheels})
        for url, _ in wheels:
            self.assertTrue(url.startswith("https://files.pythonhosted.org/"), url)

    def test_every_option_the_server_reads_is_declared_with_a_default(self) -> None:
        options = manifest().get("userConfig", {})
        used = set(re.findall(r"\$\{user_config\.([A-Za-z_][A-Za-z0-9_]*)\}", json.dumps(server())))
        self.assertEqual(set(options), used)
        for key, option in options.items():
            # Cowork skips a server whose options have no default, because it does not prompt.
            self.assertIn("default", option, key)
            self.assertIs(option["default"], False, f"{key} must stay off until the user turns it on")

    def test_environment_names_bind_to_server_options(self) -> None:
        source = (ROOT / "src" / "OfficeAgent.Mcp" / "OfficeAgentMcpOptions.cs").read_text(encoding="utf-8")
        for name in server()["env"]:
            for part in (part for part in name.split("__")[1:] if not part.isdigit()):
                self.assertRegex(source, rf"\bpublic [^\n]+ {part} \{{ get; set; \}}", name)

    def test_the_server_reaches_only_the_project_folder(self) -> None:
        env = server()["env"]
        # Claude Code starts the server in the project folder. The directory's validator refuses
        # a path built from any variable but ${CLAUDE_PLUGIN_ROOT}, so the root is ".".
        self.assertEqual(".", env["OfficeAgent__FileSystemConnections__0__RootPath"])
        self.assertNotIn("CLAUDE_PROJECT_DIR", json.dumps(server()))
        self.assertEqual({".docx", ".pptx", ".xlsx"},
                         {value for name, value in env.items() if "AllowedExtensions" in name})


if __name__ == "__main__":
    unittest.main()
