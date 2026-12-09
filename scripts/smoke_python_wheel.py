#!/usr/bin/env python3
"""Install this machine's officeagent-mcp wheels into a fresh virtual environment and use them.

pip resolves the launcher's pinned officeagent-engine dependency from the built wheels, with no
network. The server is started through the installed `officeagent-mcp` command, so the
launcher, the executable bit and argument passing are all exercised, with no .NET on the path.
It then runs the same document workflow and stdin-EOF check as the standalone smoke test, the
HTTP transport the command starts with no arguments, the library bridge and the command line.

    python scripts/smoke_python_wheel.py --wheels dist --version 1.2.0
"""
from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
import tempfile
import venv
from pathlib import Path

from package_wheels import ENGINE_MODULE, MODULE, PLATFORM_TAGS, python_version
from smoke_packaged_artifacts import (
    SmokeError,
    StdioServer,
    host_runtime,
    verify_cli,
    verify_document_workflow,
    verify_http_health,
    verify_stdin_eof_exit,
)


def without_dotnet(env: dict[str, str]) -> dict[str, str]:
    env = dict(env)
    for name in ("DOTNET_ROOT", "DOTNET_ROOT_X64", "DOTNET_ROOT_ARM64", "DOTNET_HOST_PATH"):
        env.pop(name, None)
    env["PATH"] = os.pathsep.join(
        entry for entry in env.get("PATH", "").split(os.pathsep)
        if entry and not (Path(entry) / ("dotnet.exe" if os.name == "nt" else "dotnet")).exists()
    )
    return env


def smoke(wheels: Path, release_version: str) -> None:
    rid = host_runtime()
    version = python_version(release_version)
    engine = wheels / f"{ENGINE_MODULE}-{version}-py3-none-{PLATFORM_TAGS[rid]}.whl"
    if not engine.is_file():
        raise SmokeError(f"no engine wheel for this machine ({rid}): {engine.name}")
    launcher = wheels / f"{MODULE}-{version}-py3-none-any.whl"
    if not launcher.is_file():
        raise SmokeError(f"no launcher wheel: {launcher.name}")

    # Windows can hold the just-exited executable open for a moment, so cleanup may lag.
    with tempfile.TemporaryDirectory(prefix="officeagent-wheel-smoke-", ignore_cleanup_errors=True) as temporary:
        root = Path(temporary)
        environment = root / "venv"
        venv.EnvBuilder(with_pip=True).create(environment)
        scripts = environment / ("Scripts" if os.name == "nt" else "bin")
        python = scripts / ("python.exe" if os.name == "nt" else "python")
        # The launcher by name, so pip has to resolve its pinned engine from the wheels folder.
        install = subprocess.run(
            [str(python), "-m", "pip", "install", "--no-index", "--find-links", str(wheels),
             "--disable-pip-version-check", f"officeagent-mcp=={version}"],
            capture_output=True, text=True, check=False)
        if install.returncode:
            raise SmokeError(f"pip could not install officeagent-mcp {version}:\n{install.stderr[-2000:]}")
        print(f"install=passed launcher={launcher.name} engine={engine.name}")

        command_path = scripts / ("officeagent-mcp.exe" if os.name == "nt" else "officeagent-mcp")
        if not command_path.is_file():
            raise SmokeError(f"installing the wheel created no {command_path.name} command")
        bundled = subprocess.run(
            [str(python), "-c",
             f"import {MODULE}, {ENGINE_MODULE}, os; p = {MODULE}.executable(); "
             f"print(p.is_file(), os.access(p, os.X_OK), p == {ENGINE_MODULE}.executable(), "
             f"{MODULE}.__version__, {ENGINE_MODULE}.__version__)"],
            capture_output=True, text=True, check=False).stdout.split()
        if bundled[:3] != ["True", "True", "True"]:
            raise SmokeError(f"the installed engine executable is missing, not executable or not shared: {bundled}")
        if bundled[3:] != [version, version]:
            raise SmokeError(f"the launcher and engine report versions {bundled[3:]}, expected {version}")

        env = without_dotnet(os.environ)
        command = [str(command_path), "--stdio"]
        workdir = root / "empty"
        workdir.mkdir()
        with StdioServer(command, workdir, env) as server:
            verify_document_workflow(server, release_version)
        verify_stdin_eof_exit(command, workdir, env)
        # With no arguments the command starts the HTTP server, as it always has.
        verify_http_health(command_path, workdir, env, release_version)
        verify_bridge(command_path, workdir, env, release_version)
        verify_cli(command_path, workdir, env)
    print("wheel-smoke=passed")


def verify_bridge(command_path: Path, workdir: Path, env: dict[str, str], release_version: str) -> None:
    """The library bridge answers hello with the engine version and its contract."""
    request = json.dumps({"jsonrpc": "2.0", "id": 1, "method": "hello", "params": {"client": "smoke"}}) + "\n"
    finished = subprocess.run(
        [str(command_path), "--bridge"], input=request, capture_output=True, text=True,
        cwd=workdir, env=env, timeout=120, check=False)
    lines = [line for line in finished.stdout.splitlines() if line.strip()]
    if finished.returncode or len(lines) != 1:
        raise SmokeError(f"the bridge exited {finished.returncode} with {lines!r}: {finished.stderr[-800:]}")
    result = json.loads(lines[0]).get("result") or {}
    if not result.get("contractVersion") or not result.get("contractSha256"):
        raise SmokeError(f"the bridge's hello names no contract: {result!r}")
    if result.get("engineVersion") != release_version:
        raise SmokeError(f"the bridge reports engine {result.get('engineVersion')!r}, expected {release_version!r}")
    print(f"bridge=passed contract={result['contractVersion']}")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--wheels", type=Path, required=True)
    parser.add_argument("--version", required=True, help="release version, for example 1.2.0")
    args = parser.parse_args()
    try:
        smoke(args.wheels, args.version)
    except SmokeError as error:
        print(f"ERROR: {error}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
