# OfficeAgent Skills

Skills for editing existing Word, PowerPoint and Excel files with
[OfficeAgent](https://github.com/ilia-sokolov/OfficeAgent.NET), an open-source MCP server that
works on the real `.docx`, `.pptx` and `.xlsx` package rather than rewriting the file. Claude
finds the text it wants to change, previews a typed edit plan, and OfficeAgent applies it all or
nothing. Word edits can be written as real tracked changes, so you accept or reject them in Word,
and everything the edit did not touch stays as it was.

This plugin contains skills only. It does not run anything on your computer by itself.

## What's included

- **`officeagent-setup`** walks Claude through connecting the OfficeAgent MCP server, with your
  agreement: which folder it may use, which file types, and the exact command to add it.
- **`word-document-review`** teaches Claude to review a Word document the way a person does:
  read the open comments first, redline with tracked changes, and resolve review state on
  request.
- **`officeagent-integration`**, for developers who want to use OfficeAgent.NET from their own
  .NET code or agent framework, with verified recipes.

## Use it

Ask Claude about a document, for example:

- "Set up OfficeAgent for the documents in this project."
- "Replace Acme Corp with Globex Inc. in contract.docx as tracked changes."
- "Read the open comments in the proposal and address each one."

If the OfficeAgent server is not connected yet, Claude offers to set it up first.

## Requirements

The server is the `officeagent-mcp` package from PyPI, run with
[uv](https://docs.astral.sh/uv/). It is a self-contained executable: neither .NET nor Microsoft
Office is needed. It runs on Windows (x64, Arm64), macOS 15 or later, and Linux with glibc 2.27
or later. In claude.ai chat the skills load, but the server needs Claude Code or another client
that runs local MCP servers.

## What the server runs and what data it sends

- `uvx officeagent-mcp==1.3.2` downloads that exact version from PyPI once and runs it on your
  computer.
- It reads and writes documents only inside the folder you give it, and keeps a small index at
  `.officeagent/index.json` there.
- It sends nothing anywhere. It has no telemetry, analytics or update checks.
- The document text and change previews it returns go to Claude, as part of your conversation.

## Privacy Policy

OfficeAgent collects no data and contacts no third party. The full policy is at
https://github.com/ilia-sokolov/OfficeAgent.NET/blob/main/PRIVACY.md.

## Support and source

- Source, documentation and releases: https://github.com/ilia-sokolov/OfficeAgent.NET
- Issues: https://github.com/ilia-sokolov/OfficeAgent.NET/issues

MIT licensed; see LICENSE.md.
