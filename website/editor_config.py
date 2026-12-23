"""Generate the installation link and both project files from one session configuration."""
import json
from urllib.parse import quote


def editor_settings(version):
    config = {
        "command": "uvx",
        "args": [f"officeagent-mcp=={version}", "--stdio"],
        "env": {
            "OfficeAgent__EphemeralConnectionId": "session",
            "OfficeAgent__RequirePlanSnapshot": "true",
            "OfficeAgent__ReviewApp": "false",
        },
    }
    vscode = {"type": "stdio", **config}
    install = json.dumps({"name": "officeagent", **vscode}, separators=(",", ":"))
    uri = "vscode:mcp/install?" + quote(install, safe="")
    return {
        "vscode_install": "https://vscode.dev/redirect?url=" + quote(uri, safe=""),
        "vscode_config": json.dumps({"servers": {"officeagent": vscode}}, indent=2),
        "cursor_config": json.dumps({"mcpServers": {"officeagent": config}}, indent=2),
    }
