# OfficeAgent Skills by Ilia Sokolov

Use these skills to review a Word agreement, fill a template, update an Excel workbook or
refresh a PowerPoint chart. Claude can help plan the work and check the result. Editing a
file requires an available OfficeAgent interface with access to that file.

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

Try these prompts with a document you can access.

- "Replace Acme Corp with Globex Inc. in contract.docx as tracked changes."
- "Read the open comments in the proposal and address each one."
- "Show me how to fill a Word template from my .NET service."
- "In Python, change the discount in the pricing workbook and check the stored formula."
- "Update the quarterly chart in the presentation and verify its data."

## What it runs and what data it sends

- This plugin runs no commands, starts no servers and contacts no service. It contains
  instructions for Claude only.
- When the OfficeAgent server is available, the document text and change previews it returns
  go to Claude as part of your conversation, as with any tool.

## Privacy Policy

OfficeAgent collects no data and contacts no third party. Read the
[privacy policy](https://github.com/ilia-sokolov/OfficeAgent.NET/blob/main/PRIVACY.md).

## Support and source

- [Documentation and examples](https://ilia-sokolov.github.io/OfficeAgent.NET/)
- [Source and releases](https://github.com/ilia-sokolov/OfficeAgent.NET)
- [Report an issue](https://github.com/ilia-sokolov/OfficeAgent.NET/issues)

The MIT license applies.
