#!/usr/bin/env python3
"""
Measure the text an MCP client sends a model because of OfficeAgent, for each server setup.

Two costs repeat on every model request of a session: the server's instructions and its tool
definitions. A third arrives once per tool call: the tool results. This script starts the
server once per setup over stdio, records the first two from `initialize` and `tools/list`,
then runs one fixed workflow on the sample documents (open the Word, PowerPoint and Excel
samples, find a word, preview and apply one change) and records the size of every result.

Every number is a count of characters in the JSON the server returns, so it is deterministic
for a given build. Token counts depend on the model's tokenizer; the report shows characters
and, as a rough guide only, characters divided by four.

    python scripts/measure_agent_context.py --server src/OfficeAgent.Mcp/bin/Release/net10.0/OfficeAgent.Mcp.exe
    python scripts/measure_agent_context.py --server "dotnet path/to/OfficeAgent.Mcp.dll" --json out.json

A model request in an agent loop carries the instructions and tool definitions again each time,
so a ten-call session pays them ten times; see docs/benchmarks.md.
"""
from __future__ import annotations

import argparse
import json
import os
import shlex
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SAMPLES = ROOT / "samples" / "documents"

SETUPS = [
    ("1.4 (Full profile, full guidance, standard results)",
     {"OfficeAgent__ToolProfile": "Full", "OfficeAgent__Guidance": "Full", "OfficeAgent__ResponseFormat": "Standard"}),
    ("Full profile, 1.5 defaults", {"OfficeAgent__ToolProfile": "Full"}),
    ("Full profile, compact results", {"OfficeAgent__ToolProfile": "Full", "OfficeAgent__ResponseFormat": "Compact"}),
    ("Edit profile", {"OfficeAgent__ToolProfile": "Edit"}),
]


class Server:
    def __init__(self, command: list[str], documents: Path, extra: dict[str, str]):
        env = dict(os.environ)
        env["OfficeAgent__FileSystemConnections__0__ConnectionId"] = "documents"
        env["OfficeAgent__FileSystemConnections__0__RootPath"] = str(documents)
        for index, extension in enumerate((".docx", ".pptx", ".xlsx")):
            env[f"OfficeAgent__FileSystemConnections__0__AllowedExtensions__{index}"] = extension
        env.update(extra)
        self.process = subprocess.Popen(
            [*command, "--stdio"], stdin=subprocess.PIPE, stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL, text=True, encoding="utf-8", env=env)
        self.next_id = 0
        self.initialized = self.call("initialize", {
            "protocolVersion": "2025-06-18", "capabilities": {},
            "clientInfo": {"name": "measure-agent-context", "version": "1"}})
        self.send({"jsonrpc": "2.0", "method": "notifications/initialized"})
        self.tools = {tool["name"]: tool for tool in self.call("tools/list")["tools"]}

    def send(self, message: dict) -> None:
        assert self.process.stdin is not None
        self.process.stdin.write(json.dumps(message) + "\n")
        self.process.stdin.flush()

    def call(self, method: str, params: dict | None = None) -> dict:
        self.next_id += 1
        self.send({"jsonrpc": "2.0", "id": self.next_id, "method": method, "params": params or {}})
        assert self.process.stdout is not None
        while True:
            line = self.process.stdout.readline()
            if not line:
                raise SystemExit(f"The server exited during {method}")
            message = json.loads(line)
            if message.get("id") == self.next_id:
                if "error" in message:
                    raise SystemExit(f"{method} failed: {message['error']}")
                return message["result"]

    def tool(self, name: str, **arguments) -> str:
        """Calls a tool with its schema defaults filled in and returns the text it returned."""
        schema = self.tools[name]["inputSchema"].get("properties", {})
        full = {key: value["default"] for key, value in schema.items() if "default" in value}
        full.update(arguments)
        result = self.call("tools/call", {"name": name, "arguments": full})
        return "".join(block.get("text", "") for block in result.get("content", []))

    def close(self) -> None:
        self.process.kill()
        self.process.wait()


def parsed(text: str) -> dict:
    value = json.loads(text)
    return json.loads(value) if isinstance(value, str) else value


def workflow(server: Server) -> list[tuple[str, int]]:
    sizes: list[tuple[str, int]] = []
    opened = {}
    for source in ("services-agreement.docx", "quarterly-review.pptx", "pricing-model.xlsx"):
        text = server.tool("open_document", connectionId="documents", source=source)
        opened[source] = parsed(text)
        if "documentId" not in opened[source]:
            raise SystemExit(f"open_document {source} failed: {text[:300]}")
        sizes.append((f"open_document {source}", len(text)))

    contract = opened["services-agreement.docx"]
    document_id = contract["documentId"]
    paragraph = next(p for p in contract["paragraphs"] if len(p.get("text", "")) > 40)
    word = paragraph["text"].split()[0]
    sizes.append(("find_in_document", len(server.tool(
        "find_in_document", connectionId="documents", documentId=document_id, pattern=word))))

    plan = json.dumps({"operations": [{
        "op": "changeText",
        "target": {"paraId": paragraph["paraId"], "expect": paragraph["text"]},
        "with": paragraph["text"].rstrip(".") + ", as amended.",
        "mode": "Tracked"}]})
    sizes.append(("preview_plan", len(server.tool(
        "preview_plan", connectionId="documents", documentId=document_id, planJson=plan))))
    sizes.append(("apply_plan", len(server.tool(
        "apply_plan", connectionId="documents", documentId=document_id, planJson=plan,
        saveMode="NewDocument", newName="measured.docx"))))
    return sizes


def measure(command: list[str], label: str, extra: dict[str, str]) -> dict:
    with tempfile.TemporaryDirectory(prefix="officeagent-context-") as folder:
        documents = Path(folder)
        for sample in SAMPLES.glob("*.*"):
            shutil.copy(sample, documents / sample.name)
        server = Server(command, documents, extra)
        try:
            instructions = len(server.initialized.get("instructions") or "")
            definitions = len(json.dumps(list(server.tools.values())))
            results = workflow(server)
        finally:
            server.close()
    return {
        "setup": label,
        "settings": extra,
        "tools": len(server.tools),
        "instructionsCharacters": instructions,
        "toolDefinitionsCharacters": definitions,
        "perRequestCharacters": instructions + definitions,
        "results": [{"call": call, "characters": size} for call, size in results],
        "resultCharacters": sum(size for _, size in results),
    }


def table(rows: list[dict]) -> str:
    lines = [
        "| Setup | Tools | Instructions | Tool definitions | Every request | Workflow results | Ten-request session |",
        "| --- | ---: | ---: | ---: | ---: | ---: | ---: |",
    ]
    for row in rows:
        session = row["perRequestCharacters"] * 10 + row["resultCharacters"]
        lines.append(
            f"| {row['setup']} | {row['tools']} | {row['instructionsCharacters']:,} | "
            f"{row['toolDefinitionsCharacters']:,} | {row['perRequestCharacters']:,} "
            f"(~{row['perRequestCharacters'] // 4:,} tokens) | {row['resultCharacters']:,} | "
            f"{session:,} (~{session // 4:,} tokens) |")
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.strip().splitlines()[0])
    parser.add_argument("--server", required=True, help="command that starts OfficeAgent.Mcp")
    parser.add_argument("--json", type=Path, help="also write the measurements here")
    args = parser.parse_args(argv)
    command = shlex.split(args.server, posix=os.name != "nt")
    if Path(command[0]).exists():
        command[0] = str(Path(command[0]).resolve())
    rows = [measure(command, label, extra) for label, extra in SETUPS]
    print(table(rows))
    if args.json:
        args.json.write_text(json.dumps(rows, indent=2) + "\n", encoding="utf-8")
    return 0


if __name__ == "__main__":
    sys.exit(main())
