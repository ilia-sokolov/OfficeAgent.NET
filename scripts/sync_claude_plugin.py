#!/usr/bin/env python3
"""Keep the Claude plugins in plugins/ in step with the repository.

The plugin folder is what Anthropic's directory installs, so it carries its own copies of the
agent skills, the licence and the icon. This script copies them from their sources, which stay
the single place to edit them, and checks that the server version the plugin pins in
pyproject.toml, the version uv.lock resolved and the manifest's version all agree. Run it after
changing a skill:

    python scripts/sync_claude_plugin.py          # copy, then check
    python scripts/sync_claude_plugin.py --check  # check only; exit 1 on any drift
"""
from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PLUGIN = ROOT / "plugins" / "officeagent"
COPIES = [
    (ROOT / "LICENSE", PLUGIN / "LICENSE"),
    (ROOT / "icon.png", PLUGIN / "icon.png"),
]


def skill_files() -> list[tuple[Path, Path]]:
    pairs = []
    for source in sorted((ROOT / "skills").rglob("*")):
        if source.is_file():
            pairs.append((source, PLUGIN / "skills" / source.relative_to(ROOT / "skills")))
    return pairs


# .mcp.json starts the server from the locked launcher project beside it, never from a bare
# package name: the directory holds a launcher with no lock file for review.
LAUNCHER = ["run", "--project", "${CLAUDE_PLUGIN_ROOT}", "--locked", "--isolated", "officeagent-mcp", "--stdio"]


def pinned_version() -> str:
    """The exact officeagent-mcp version pyproject.toml depends on."""
    pyproject = (PLUGIN / "pyproject.toml").read_text(encoding="utf-8")
    match = re.search(r'"officeagent-mcp==([^"\s]+)"', pyproject)
    if not match:
        raise SystemExit("plugins/officeagent/pyproject.toml must pin officeagent-mcp to an exact version")
    return match.group(1)


def locked_version() -> str | None:
    """The officeagent-mcp version uv.lock resolved, or None when it has none."""
    lock = (PLUGIN / "uv.lock").read_text(encoding="utf-8")
    match = re.search(r'\[\[package\]\]\r?\nname = "officeagent-mcp"\r?\nversion = "([^"]+)"', lock)
    return match.group(1) if match else None


# plugins/officeagent-skills is the skills-only variant for Anthropic's directory, which accepts
# local MCP servers and code files only from Verified organizations. It carries Markdown, JSON
# and the icon, and nothing that runs: the officeagent-setup skill and the README are written by
# hand there, and everything else is generated from the same sources as the plugin above.
SKILLS_PLUGIN = ROOT / "plugins" / "officeagent-skills"
SKILLS_PLUGIN_HANDWRITTEN = {
    SKILLS_PLUGIN / ".claude-plugin" / "plugin.json",
    SKILLS_PLUGIN / "README.md",
    SKILLS_PLUGIN / "skills" / "officeagent-setup" / "SKILL.md",
}
ALLOWED_SUFFIXES = {".md", ".json", ".png"}
INTEGRATION = ROOT / "skills" / "officeagent-integration"
RECIPE_LINK = ("Copy [IntegrationRecipes.csproj](../assets/IntegrationRecipes.csproj) and "
               "[Program.cs](../assets/Program.cs) into an empty directory, then run:")
RECIPE_LINK_MARKDOWN = ("Copy `IntegrationRecipes.csproj` and `Program.cs` from "
                        "[recipe-project](recipe-project.md) into an empty directory, then run:")


def release_version() -> str:
    props = (ROOT / "Directory.Build.props").read_text(encoding="utf-8")
    match = re.search(r"<Version>([^<]+)</Version>", props)
    if not match:
        raise SystemExit("Directory.Build.props has no <Version>")
    return match.group(1)


def recipe_project() -> str:
    """The integration recipes' project and program as one Markdown page."""
    csproj = (INTEGRATION / "assets" / "IntegrationRecipes.csproj").read_text(encoding="utf-8").rstrip()
    program = (INTEGRATION / "assets" / "Program.cs").read_text(encoding="utf-8").rstrip()
    return ("# Recipe project\n\n"
            "Save these two files in an empty directory under the names shown, then follow "
            "[recipes](recipes.md).\n\n"
            f"## IntegrationRecipes.csproj\n\n```xml\n{csproj}\n```\n\n"
            f"## Program.cs\n\n```csharp\n{program}\n```\n")


def skills_plugin_generated() -> dict[Path, bytes]:
    """Every generated file of the skills-only plugin, with its expected content."""
    files = {
        SKILLS_PLUGIN / "LICENSE.md": (ROOT / "LICENSE").read_bytes(),
        SKILLS_PLUGIN / "icon.png": (ROOT / "icon.png").read_bytes(),
    }
    for source in sorted((ROOT / "skills").rglob("*")):
        relative = source.relative_to(ROOT / "skills")
        if not source.is_file() or relative.parts[1] in ("assets", "agents"):
            continue
        content = source.read_bytes()
        if source == INTEGRATION / "references" / "recipes.md":
            text = content.decode("utf-8")
            if RECIPE_LINK not in text:
                raise SystemExit("skills/officeagent-integration/references/recipes.md changed its link "
                                 "to the recipe assets; update RECIPE_LINK in this script")
            content = text.replace(RECIPE_LINK, RECIPE_LINK_MARKDOWN).encode("utf-8")
        files[SKILLS_PLUGIN / "skills" / relative] = content
    files[SKILLS_PLUGIN / "skills" / "officeagent-integration" / "references" / "recipe-project.md"] = \
        recipe_project().encode("utf-8")
    return files


def skills_plugin_problems() -> list[str]:
    found = []
    generated = skills_plugin_generated()
    for target, content in generated.items():
        if not target.is_file() or target.read_bytes() != content:
            found.append(f"{target.relative_to(ROOT)} is not in step with its source")
    for path in sorted(SKILLS_PLUGIN.rglob("*")):
        if not path.is_file():
            continue
        name = path.relative_to(ROOT)
        if path not in generated and path not in SKILLS_PLUGIN_HANDWRITTEN:
            found.append(f"{name} is neither generated nor a known hand-written file")
        if path.suffix.lower() not in ALLOWED_SUFFIXES:
            found.append(f"{name} is not Markdown, JSON or PNG, which the directory refuses")
    for forbidden in (".mcp.json", "hooks"):
        if (SKILLS_PLUGIN / forbidden).exists():
            found.append(f"{SKILLS_PLUGIN.relative_to(ROOT)}/{forbidden} must not exist: the plugin runs nothing")
    version = release_version()
    manifest = json.loads((SKILLS_PLUGIN / ".claude-plugin" / "plugin.json").read_text(encoding="utf-8"))
    if manifest["version"] != version:
        found.append(f"officeagent-skills plugin.json version {manifest['version']} != release {version}")
    if "mcpServers" in manifest or "hooks" in manifest:
        found.append("officeagent-skills plugin.json must declare no MCP servers or hooks")
    for hand in (SKILLS_PLUGIN / "README.md", SKILLS_PLUGIN / "skills" / "officeagent-setup" / "SKILL.md"):
        pins = set(re.findall(r"officeagent-mcp==([0-9][^\s`\"']*)", hand.read_text(encoding="utf-8")))
        if pins != {version}:
            found.append(f"{hand.relative_to(ROOT)} pins officeagent-mcp {sorted(pins)}, not {version}")
    return found


def sync_skills_plugin() -> None:
    target_skills = SKILLS_PLUGIN / "skills"
    for path in sorted(target_skills.rglob("*"), reverse=True):
        if path.is_file() and path not in SKILLS_PLUGIN_HANDWRITTEN:
            path.unlink()
        elif path.is_dir() and not any(path.iterdir()):
            path.rmdir()
    for target, content in skills_plugin_generated().items():
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(content)


def problems() -> list[str]:
    found = skills_plugin_problems()
    for source, target in COPIES + skill_files():
        if not target.is_file() or target.read_bytes() != source.read_bytes():
            found.append(f"{target.relative_to(ROOT)} differs from {source.relative_to(ROOT)}")
    expected = {target for _, target in skill_files()}
    for extra in sorted((PLUGIN / "skills").rglob("*")):
        if extra.is_file() and extra not in expected:
            found.append(f"{extra.relative_to(ROOT)} has no source in skills/")
    manifest = json.loads((PLUGIN / ".claude-plugin" / "plugin.json").read_text(encoding="utf-8"))
    if manifest["version"] != pinned_version():
        found.append(f"plugin.json version {manifest['version']} != pinned officeagent-mcp {pinned_version()}")
    if locked_version() != pinned_version():
        found.append(f"uv.lock has officeagent-mcp {locked_version()}, not {pinned_version()}; "
                     "run uv lock in plugins/officeagent")
    server = json.loads((PLUGIN / ".mcp.json").read_text(encoding="utf-8"))["mcpServers"]["officeagent"]
    if server["command"] != "uv" or server["args"] != LAUNCHER:
        found.append(f".mcp.json must start the server with uv {' '.join(LAUNCHER)}")
    return found


def sync() -> None:
    target_skills = PLUGIN / "skills"
    if target_skills.exists():
        shutil.rmtree(target_skills)
    for source, target in COPIES + skill_files():
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(source, target)
    sync_skills_plugin()


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--check", action="store_true", help="report drift without copying")
    args = parser.parse_args()
    if not args.check:
        sync()
    found = problems()
    for problem in found:
        print(f"ERROR: {problem}", file=sys.stderr)
    if not found:
        print(f"Claude plugins are in step with the repository (officeagent: officeagent-mcp=={pinned_version()}, "
              f"officeagent-skills: {release_version()}).")
    return 1 if found else 0


if __name__ == "__main__":
    sys.exit(main())
