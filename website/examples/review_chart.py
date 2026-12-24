"""Preview the sample chart over MCP. Use --review for an interactive, in-place save."""
import argparse
import base64
import json
import os
from pathlib import Path
import subprocess


def request(method, **params):
    global sequence
    sequence += 1
    message = {"jsonrpc": "2.0", "method": method, "params": params}
    if not method.startswith("notifications/"):
        message["id"] = sequence
    print(json.dumps(message), file=server.stdin, flush=True)
    if "id" in message:
        for line in server.stdout:
            reply = json.loads(line)
            if reply.get("id") == sequence:
                if "error" in reply:
                    raise RuntimeError(reply["error"])
                return reply["result"]
        raise RuntimeError("Server stopped. Check storage before retrying a write.")


def call(name, *, image=None, **arguments):
    result = request("tools/call", name=name, arguments=arguments)
    content = result["content"]
    text = next(block["text"] for block in content if block["type"] == "text")
    if result.get("isError"):
        raise RuntimeError(text)
    if image:
        png, = [base64.b64decode(b["data"]) for b in content if b["type"] == "image"]
        if not png.startswith(b"\x89PNG\r\n\x1a\n"):
            raise ValueError("Expected one PNG")
        with Path(image).open("xb") as file:
            file.write(png)
        print("Review", image)
    data = json.loads(text)
    return json.loads(data) if isinstance(data, str) else data


def run(args):
    request("initialize", protocolVersion="2024-11-05", capabilities={},
            clientInfo={"name": "review-chart", "version": "1"})
    request("notifications/initialized")
    tools = {t["name"] for t in request("tools/list")["tools"]}
    if args.render and not {"render_document", "render_preview"} <= tools:
        raise RuntimeError("Configure a rendering backend on the full profile")
    item = call("register_document", connectionId=args.connection, source=args.source)
    ref = dict(connectionId=args.connection, documentId=item["documentId"])
    view = dict(fidelity="content", paragraphOffset=0, paragraphLimit=200,
                sheetId=0, range="", maximumCells=1000)
    original = call("inspect_document", **ref, **view)
    charts = [n["path"] for n in original["nodes"] if n["kind"] == "chart"]
    if charts != ["chart#258/3"]:
        raise ValueError("Use only a copy of the quarterly review sample")
    plan = json.dumps({"snapshot": {"eTag": original["snapshot"]}, "operations": [{
        "op": "setChartData", "target": {"kind": "chart", "path": charts[0]},
        "categories": ["Q1", "Q2", "Q3", "Q4"], "series": [
            {"name": "Revenue", "values": [41, 44.5, 47, 52.5]},
            {"name": "Target", "values": [40, 45, 50, 52]}]}]})
    preview = call("preview_plan", **ref, planJson=plan)
    if not preview["isValid"] or len(preview.get("changes", [])) != 1:
        raise ValueError(preview.get("errors", "Unexpected change count"))
    print(args.connection, args.source, plan, preview["changes"], sep="\n")
    if args.render:
        call("render_document", **ref, pages="3", image="before.png")
        call("render_preview", **ref, planJson=plan, pages="3", image="after.png")
    if not args.review or input("Replace this sample in place? Type APPLY: ") != "APPLY":
        print("Preview only. No document saved.")
        return
    check = call("preview_plan", **ref, planJson=plan)
    if not check["isValid"] or check["receipt"]["inputSha256"] != preview["receipt"]["inputSha256"]:
        raise ValueError("Source changed. Inspect it again.")
    saved = call("apply_plan", **ref, planJson=plan, saveMode="Replace", newName="")
    if saved.get("writeOutcome") != "committed" or not saved.get("committed"):
        raise RuntimeError(("Check storage before retrying", saved.get("writeOutcome"),
                            saved.get("possibleOutput"), saved.get("errors")))
    target = dict(connectionId=saved["outputConnectionId"], documentId=saved["outputDocumentId"])
    reread = call("inspect_document", **target, **view)
    if not any(n.get("path") == charts[0] for n in reread["nodes"]):
        raise ValueError("Saved chart missing")
    verify = call("preview_plan", **target, planJson='{"operations":[]}')
    if verify["receipt"]["inputSha256"] != saved["receipt"]["outputSha256"]:
        raise ValueError("Saved bytes differ. Inspect the current version.")
    print("Verified saved bytes", target, saved.get("outputVersion"))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--connection", default="demo")
    parser.add_argument("--source", default="quarterly-review.pptx")
    parser.add_argument("--render", action="store_true")
    parser.add_argument("--review", action="store_true")
    args = parser.parse_args()
    env = os.environ.copy()
    if args.connection == "demo":
        prefix = "OfficeAgent__FileSystemConnections__0__"
        env.update({prefix + "ConnectionId": "demo", prefix + "RootPath": str(Path.cwd()),
                    prefix + "AllowedExtensions__0": ".pptx", prefix + "DefaultChangeMode": "Direct"})
    sequence = 0
    with subprocess.Popen(["officeagent-mcp", "--stdio"], stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                          text=True, encoding="utf-8", env=env) as server:
        try:
            run(args)
        finally:
            server.stdin.close()
