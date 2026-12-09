#!/usr/bin/env python3
"""Validate the Microsoft 365 and certification packages against the schemas they declare.

Checks deploy/certification, deploy/m365 and samples/M365ContractReviewer: each app manifest,
declarative agent and plugin against its own $schema, and the agent connector's static tool list
against the shape Microsoft 365 reads (a tools/list result). Agents Toolkit placeholders such as
${{OFFICEAGENT_MCP_URL}} are filled with stand-in values first, as provisioning would fill them.

    python scripts/validate_m365_packages.py
"""
from __future__ import annotations

import json
import re
import sys
from pathlib import Path
from urllib.request import urlopen

import jsonschema

ROOT = Path(__file__).resolve().parent.parent
PACKAGES = (
    ROOT / "deploy" / "certification",
    ROOT / "deploy" / "m365" / "appPackage",
    ROOT / "samples" / "M365ContractReviewer" / "appPackage",
)
PLACEHOLDER = re.compile(r"\$\{\{([A-Z0-9_]+)\}\}")
STAND_INS = {
    "TEAMS_APP_ID": "00000000-0000-0000-0000-000000000001",
    "OFFICEAGENT_MCP_URL": "https://officeagent.example.com/",
}
# Microsoft 365 declarative agents accept at most this many characters of instructions.
MAXIMUM_INSTRUCTIONS = 8000

_schemas: dict[str, dict] = {}


def schema(url: str) -> dict:
    if url not in _schemas:
        with urlopen(url, timeout=30) as response:
            _schemas[url] = json.load(response)
    return _schemas[url]


def load(path: Path) -> dict:
    text = PLACEHOLDER.sub(lambda match: STAND_INS.get(match.group(1), "placeholder"), path.read_text(encoding="utf-8"))
    return json.loads(text)


def validate(path: Path, document: dict) -> None:
    url = document.get("$schema")
    if not url:
        raise SystemExit(f"{path.relative_to(ROOT)} declares no $schema")
    declared = schema(url)
    validator = jsonschema.validators.validator_for(declared)(declared)
    errors = sorted(validator.iter_errors(document), key=lambda error: list(error.path))
    if errors:
        for error in errors:
            print(f"{path.relative_to(ROOT)}: {'/'.join(map(str, error.path)) or '(root)'}: {error.message}", file=sys.stderr)
        raise SystemExit(1)
    print(f"{path.relative_to(ROOT)} matches {url}")


def check_tool_list(path: Path) -> None:
    tools = json.loads(path.read_text(encoding="utf-8")).get("tools")
    if not isinstance(tools, list) or not tools:
        raise SystemExit(f"{path.relative_to(ROOT)} has no tools array")
    for tool in tools:
        name = tool.get("name")
        if not isinstance(name, str) or not name:
            raise SystemExit(f"{path.relative_to(ROOT)}: a tool has no name")
        if not isinstance(tool.get("description"), str) or not tool["description"]:
            raise SystemExit(f"{path.relative_to(ROOT)}: {name} has no description")
        if not isinstance(tool.get("inputSchema"), dict) or tool["inputSchema"].get("type") != "object":
            raise SystemExit(f"{path.relative_to(ROOT)}: {name} has no object inputSchema")
    print(f"{path.relative_to(ROOT)} lists {len(tools)} tools")


def check_package(folder: Path) -> None:
    manifest_path = folder / "manifest.json"
    manifest = load(manifest_path)
    validate(manifest_path, manifest)

    for connector in manifest.get("agentConnectors", []):
        description = connector.get("toolSource", {}).get("remoteMcpServer", {}).get("mcpToolDescription")
        if description:
            check_tool_list(folder / description["file"])

    for agent in manifest.get("copilotAgents", {}).get("declarativeAgents", []):
        agent_path = folder / agent["file"]
        declarative = load(agent_path)
        instructions = declarative.get("instructions", "")
        reference = re.fullmatch(r"\$\[file\('([^']+)'\)\]", instructions)
        if reference:
            declarative["instructions"] = (folder / reference.group(1)).read_text(encoding="utf-8")
        if len(declarative["instructions"]) > MAXIMUM_INSTRUCTIONS:
            raise SystemExit(f"{agent_path.relative_to(ROOT)}: instructions exceed {MAXIMUM_INSTRUCTIONS} characters")
        validate(agent_path, declarative)
        for action in declarative.get("actions", []):
            plugin_path = folder / action["file"]
            validate(plugin_path, load(plugin_path))


def main() -> int:
    for folder in PACKAGES:
        check_package(folder)
    print("Microsoft 365 packages are valid.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
