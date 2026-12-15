# OfficeAgent Skills by Ilia Sokolov

Skills for editing existing Word, PowerPoint and Excel files with
[OfficeAgent](https://github.com/ilia-sokolov/OfficeAgent.NET), an open-source MCP server that
works on the real `.docx`, `.pptx` and `.xlsx` package rather than rewriting the file. Claude
finds the text it wants to change, previews a typed edit plan, and OfficeAgent applies it all or
nothing. Word edits can be written as real tracked changes, so you accept or reject them in Word,
and everything the edit did not touch stays as it was.

This plugin contains skills only. It does not include the OfficeAgent server and runs nothing on
your computer.

## What's included

- **`word-document-review`** teaches Claude to review a Word document the way a person does:
  read the open comments first, redline with tracked changes, and resolve review state on
  request.
- **`officeagent-integration`** helps developers choose between Python, CLI, .NET and MCP.
- **`officeagent-requirements`** checks which routes are available when MCP tools are missing.

## Requirements

The server workflow uses the OfficeAgent MCP server from the **OfficeAgent** plugin (`officeagent`). For authorised local files, a host with [OfficeAgent for Python](https://ilia-sokolov.github.io/officeagent-python/agents/) or the CLI already available can edit without that server. These dependencies are separate from this plugin.

## Use it

With the OfficeAgent tools available, ask Claude about a document, for example:

- "Replace Acme Corp with Globex Inc. in contract.docx as tracked changes."
- "Read the open comments in the proposal and address each one."
- "Show me how to fill a Word template from my .NET service."

## What it runs and what data it sends

- This plugin runs no commands, starts no servers and contacts no service. It contains
  instructions for Claude only.
- When the OfficeAgent server is available, the document text and change previews it returns
  go to Claude as part of your conversation, as with any tool.

## Privacy Policy

OfficeAgent collects no data and contacts no third party. The full policy is at
https://github.com/ilia-sokolov/OfficeAgent.NET/blob/main/PRIVACY.md.

## Support and source

- Source, documentation and releases: https://github.com/ilia-sokolov/OfficeAgent.NET
- Issues: https://github.com/ilia-sokolov/OfficeAgent.NET/issues

MIT licensed; see LICENSE.md.
