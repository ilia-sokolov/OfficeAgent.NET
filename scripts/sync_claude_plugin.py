#!/usr/bin/env python3
"""Keep the Claude plugins in plugins/ in step with the repository.

The plugin folder is what Anthropic's directory installs, so it carries its own copies of the
agent skills, the licence and the icon. The directory variant has two hand-written skills and
shares the Word review workflow. For the full plugin, check that the server version pinned in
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


# The directory submission is instructions only. Keep the application recipes and
# setup guides in the full plugin. Only the Word review workflow is shared.
SKILLS_PLUGIN = ROOT / "plugins" / "officeagent-skills"
SKILLS_PLUGIN_HANDWRITTEN = {
    SKILLS_PLUGIN / ".claude-plugin" / "plugin.json",
    SKILLS_PLUGIN / "README.md",
    SKILLS_PLUGIN / "skills" / "officeagent-integration" / "SKILL.md",
    SKILLS_PLUGIN / "skills" / "officeagent-requirements" / "SKILL.md",
}
ALLOWED_SUFFIXES = {".md", ".json", ".png"}

# Catch common examples from directory feedback, including setup instructions in
# negated prose, code fences and the README. This is not the remote policy engine.
COMMAND_TEXT = re.compile(
    r"\b(?:install(?:ation|ed|ing|s)?|npm|npx|pnpm|yarn|pip3?|uvx?|nuget|dotnet|curl|wget|bash|"
    r"powershell|mcpServers|SessionStart|allowedTools|user_config|officeagent-mcp)\b|"
    r"\bmcp\s+add\b|--[a-z]|\$\{?[a-z_]|(?:\.mcp|settings(?:\.local)?|credentials)\.json\b|"
    r"\b(?:CLAUDE\.md|package\.json|window\.top)\b|&#(?:\d+|x[\da-f]+);", re.I)
ADDRESS_TEXT = re.compile(r"(?:https?|ftp)://|www\.|\b[\w-]+\.(?:com|org|net|io|dev|md|app)\b", re.I)
LINK_FIELDS = {"homepage", "repository", "documentationUrl", "supportUrl", "privacyPolicyUrl"}


def text_problems(path: Path) -> list[str]:
    """Report likely directory problems, allowing web addresses in documented link fields."""
    name = path.relative_to(SKILLS_PLUGIN)
    found = []

    def check(location: str, text: str, allow_address: bool = False) -> None:
        match = COMMAND_TEXT.search(text)
        if not match and not allow_address:
            match = ADDRESS_TEXT.search(text)
        if match:
            found.append(f"{name}:{location} contains {match.group(0)!r} in directory plugin text")

    if name.as_posix() == ".claude-plugin/plugin.json":
        manifest = json.loads(path.read_text(encoding="utf-8"))
        for key, value in manifest.items():
            if key == "author" and isinstance(value, dict):
                for field, item in value.items():
                    check(f"author.{field}", str(item), field == "url")
            else:
                check(key, f"{key} {value}", key in LINK_FIELDS and isinstance(value, str))
    else:
        for number, line in enumerate(path.read_text(encoding="utf-8").splitlines(), 1):
            check(str(number), line, name.as_posix() in {"README.md", "LICENSE.md"})
    return found


def release_version() -> str:
    props = (ROOT / "Directory.Build.props").read_text(encoding="utf-8")
    match = re.search(r"<Version>([^<]+)</Version>", props)
    if not match:
        raise SystemExit("Directory.Build.props has no <Version>")
    return match.group(1)


def skills_plugin_generated() -> dict[Path, bytes]:
    """Share the review workflow without sending readers to external setup guides."""
    review = Path("skills/word-document-review/SKILL.md")
    content = (ROOT / review).read_bytes()
    local = [line for line in content.splitlines() if line.startswith(b"For an authorised local DOCX ")]
    if len(local) != 1:
        raise SystemExit(f"Review the local DOCX guidance in {review} before syncing the directory plugin")
    guidance = (b"For an authorised local DOCX, use the available OfficeAgent Python library or CLI "
                b"when the user requests that workflow. For Python, use the docx-tracked-changes "
                b"skill if available. Preserve prior reviews, preview the proposed changes, "
                b"respect approval requirements and verify the saved copy.")
    return {
        SKILLS_PLUGIN / "LICENSE.md": (ROOT / "LICENSE").read_bytes(),
        SKILLS_PLUGIN / "icon.png": (ROOT / "icon.png").read_bytes(),
        SKILLS_PLUGIN / review: content.replace(local[0], guidance),
    }


def skills_plugin_problems() -> list[str]:
    found = []
    for required in sorted(SKILLS_PLUGIN_HANDWRITTEN):
        if not required.is_file():
            found.append(f"Missing {required.relative_to(ROOT)}")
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
        if path.suffix.lower() in {".md", ".json"}:
            found.extend(text_problems(path))
    for forbidden in (".mcp.json", "hooks"):
        if (SKILLS_PLUGIN / forbidden).exists():
            found.append(f"{SKILLS_PLUGIN.relative_to(ROOT)}/{forbidden} must not exist: the plugin runs nothing")
    version = release_version()
    manifest_path = SKILLS_PLUGIN / ".claude-plugin" / "plugin.json"
    if not manifest_path.is_file():
        return found
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    if manifest["version"] != version:
        found.append(f"officeagent-skills plugin.json version {manifest['version']} != release {version}")
    if "mcpServers" in manifest or "hooks" in manifest:
        found.append("officeagent-skills plugin.json must declare no MCP servers or hooks")
    return found


def sync_skills_plugin() -> None:
    # Leave unknown files for the checker to report instead of deleting local edits.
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
