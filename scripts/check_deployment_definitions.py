#!/usr/bin/env python3
"""Checks that the deployment definitions name the version this commit builds.

- `param image` in deploy/azure/main.bicep pins ghcr.io/ilia-sokolov/officeagent-mcp at the
  `<Version>` of Directory.Build.props, and `param rendererImage` the renderer image at the same;
- `info.version` of both Copilot Studio connector definitions is that version;
- deploy/azure/azuredeploy.json, which the Deploy to Azure button reads, is what
  `az bicep build` makes from main.bicep, apart from the generator's own metadata.

    python scripts/check_deployment_definitions.py [--skip-bicep]

`--skip-bicep` leaves out the last check where the Azure CLI is not installed.
"""
from __future__ import annotations

import argparse
import json
import re
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
BICEP = ROOT / "deploy" / "azure" / "main.bicep"
TEMPLATE = ROOT / "deploy" / "azure" / "azuredeploy.json"
CONNECTORS = [
    ROOT / "deploy" / "copilot-studio" / "officeagent-oauth.swagger.yaml",
    ROOT / "deploy" / "copilot-studio" / "officeagent-apikey.swagger.yaml",
]
IMAGE = "ghcr.io/ilia-sokolov/officeagent-mcp"
RENDERER_IMAGE = "ghcr.io/ilia-sokolov/officeagent-renderer"


def product_version() -> str:
    match = re.search(r"<Version>([^<]+)</Version>", (ROOT / "Directory.Build.props").read_text(encoding="utf-8"))
    if not match:
        raise SystemExit("Directory.Build.props has no <Version>")
    return match.group(1).strip()


def image_version(bicep: str, parameter: str = "image", image: str = IMAGE) -> str | None:
    match = re.search(r"^param " + parameter + r" string = '" + re.escape(image) + r":([^']+)'", bicep, re.MULTILINE)
    return match.group(1) if match else None


def connector_version(swagger: str) -> str | None:
    """`version` directly under the top-level `info:` block."""
    in_info = False
    for line in swagger.splitlines():
        if re.match(r"^info:\s*$", line):
            in_info = True
            continue
        if in_info and line and not line[0].isspace():
            break
        match = re.match(r"^\s+version:\s*['\"]?([^'\"\s]+)", line) if in_info else None
        if match:
            return match.group(1)
    return None


def without_generator(template: dict) -> dict:
    """The template without what only says which Bicep build made it."""
    copy = json.loads(json.dumps(template))
    metadata = copy.get("metadata")
    if isinstance(metadata, dict):
        metadata.pop("_generator", None)
        if not metadata:
            copy.pop("metadata")
    return copy


def built_template() -> dict:
    az = shutil.which("az")
    if az is None:
        raise SystemExit("The Azure CLI (az) is needed to build main.bicep; pass --skip-bicep to leave this check out")
    result = subprocess.run(
        [az, "bicep", "build", "--file", str(BICEP), "--stdout"],
        capture_output=True, text=True, check=False)
    if result.returncode != 0:
        raise SystemExit("az bicep build failed:\n" + result.stderr)
    return json.loads(result.stdout)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--skip-bicep", action="store_true", help="do not rebuild main.bicep")
    args = parser.parse_args(argv)

    version = product_version()
    problems: list[str] = []

    bicep = BICEP.read_text(encoding="utf-8")
    pinned = image_version(bicep)
    if pinned != version:
        problems.append(f"main.bicep pins the image at {pinned!r}; expected {version!r} (Directory.Build.props)")
    renderer = image_version(bicep, "rendererImage", RENDERER_IMAGE)
    if renderer != version:
        problems.append(f"main.bicep pins the renderer image at {renderer!r}; expected {version!r} (Directory.Build.props)")

    for connector in CONNECTORS:
        found = connector_version(connector.read_text(encoding="utf-8"))
        if found != version:
            problems.append(f"{connector.name} has info.version {found!r}; expected {version!r}")

    if not args.skip_bicep:
        committed = without_generator(json.loads(TEMPLATE.read_text(encoding="utf-8")))
        if without_generator(built_template()) != committed:
            problems.append(
                "azuredeploy.json is not what main.bicep builds. Run: "
                "az bicep build --file deploy/azure/main.bicep --outfile deploy/azure/azuredeploy.json")

    for problem in problems:
        print(problem, file=sys.stderr)
    if not problems:
        print(f"Deployment definitions name {version}" + ("" if args.skip_bicep else " and azuredeploy.json is current"))
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
