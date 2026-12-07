---
name: officeagent-setup
description: Connect the OfficeAgent MCP server so Claude can edit existing Word, PowerPoint and Excel files. Use when the user wants to edit, review, redline or fill a .docx, .pptx or .xlsx file and no OfficeAgent tools such as list_connections or apply_plan are available, or when the user asks to install, connect or configure OfficeAgent. Do not use when the OfficeAgent tools are already available.
---

# Connecting the OfficeAgent server

The other skills in this plugin work through the OfficeAgent MCP server. This plugin does not
start the server itself: the user adds it once, and Claude Code starts it in later sessions.
OfficeAgent is open source (MIT) at https://github.com/ilia-sokolov/OfficeAgent.NET. It runs on
the user's computer, reads and writes only the folder it is given, and sends nothing anywhere.

## 1. Check whether it is already connected

If tools named `list_connections`, `inspect_document` and `apply_plan` are available, the
server is connected. Call `list_connections` and continue with the user's task instead of this
skill.

## 2. Agree the setup with the user

Explain in one or two sentences what will be installed, then ask:

- **Which folder** OfficeAgent may read and edit. Use an absolute path to a directory that
  exists. The project folder is a good default. Never choose the whole home directory or a
  system folder.
- **Which file types**: Word only (the default), or Word, PowerPoint and Excel.

Run commands only after the user agrees.

## 3. Check for uv

The server ships on PyPI as `officeagent-mcp`, a self-contained executable that needs neither
.NET nor Microsoft Office. It runs with [uv](https://docs.astral.sh/uv/).

Run `uvx --version`. If uv is missing, point the user to
https://docs.astral.sh/uv/getting-started/installation/ and wait until it is installed.

## 4. Add the server

Use this exact version, so every setup runs the same server. Replace the folder path.

macOS and Linux:

```bash
claude mcp add \
  --env OfficeAgent__FileSystemConnections__0__ConnectionId=documents \
  --env OfficeAgent__FileSystemConnections__0__RootPath=/absolute/path/to/documents \
  --transport stdio \
  officeagent -- uvx officeagent-mcp==1.3.2 --stdio
```

Windows PowerShell:

```powershell
claude mcp add `
  --env OfficeAgent__FileSystemConnections__0__ConnectionId=documents `
  --env "OfficeAgent__FileSystemConnections__0__RootPath=C:\path\to\documents" `
  --transport stdio `
  officeagent -- uvx officeagent-mcp==1.3.2 --stdio
```

For Word, PowerPoint and Excel on the same folder, add these before `--transport`:

```text
--env OfficeAgent__FileSystemConnections__0__AllowedExtensions__0=.docx
--env OfficeAgent__FileSystemConnections__0__AllowedExtensions__1=.pptx
--env OfficeAgent__FileSystemConnections__0__AllowedExtensions__2=.xlsx
--env OfficeAgent__FileSystemConnections__0__DefaultChangeMode=Direct
```

A PowerPoint deck refuses tracked changes, so a folder that serves `.pptx` needs `Direct` as
its default. Word edits there are then direct unless a plan step sends `"mode": "Tracked"`,
which is what the word-document-review skill does for review edits.

To let Claude create new documents as well as edit existing ones, also add
`--env OfficeAgent__AllowCreation=true`.

## 5. Load it and check

Claude Code starts MCP servers when a session starts. Ask the user to restart the session, or
to open `/mcp` and reconnect `officeagent`. Then call `list_connections`: it should return one
connection, `documents`, rooted at the chosen folder. `list_documents` on it shows the files.

## If it does not start

- `claude mcp list` shows officeagent as failed: `RootPath` must be an absolute path to a
  directory that exists.
- The first `uvx` run downloads the package, which can take a minute. Retry once before
  changing anything.
- To change the folder later, run `claude mcp remove officeagent` and add it again.

Every setting is documented at
https://github.com/ilia-sokolov/OfficeAgent.NET/blob/main/docs/mcp-server.md, and other
clients at https://github.com/ilia-sokolov/OfficeAgent.NET/blob/main/docs/deployment.md.
