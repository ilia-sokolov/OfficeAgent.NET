---
name: officeagent-requirements
description: Explain what the OfficeAgent skills need when the OfficeAgent tools are missing. Use when the user asks to edit, review, redline or fill a .docx, .pptx or .xlsx file with OfficeAgent, or asks how to get OfficeAgent working, and tools such as list_connections or apply_plan are not available. Do not use when the OfficeAgent tools are already available.
---

# When the OfficeAgent tools are missing

This plugin provides instructions only. Check which interface can access the requested file.

- For an MCP request, a session attachment or a managed document ID, use the configured OfficeAgent tools. Check the tools the host exposes and call `list_connections` when available. If the required tools are missing, explain that the **OfficeAgent** plugin (`officeagent`) supplies the MCP server. Never copy a managed document elsewhere to bypass a missing connection.
- For an authorised local file with Python and `officeagent` already available, follow the [Python agent guide](https://ilia-sokolov.github.io/officeagent-python/agents/). The library can edit DOCX, PPTX and XLSX files without an MCP server. If only the local CLI is available, check `officeagent --help` for the operation.
- For a developer choosing a dependency, use `officeagent-integration`.

Do not install packages, run setup commands or change MCP configuration from this skill. If no suitable route is available, offer to draft replacement text or plan a template fill. Distinguish proposed changes from a saved and verified file.
