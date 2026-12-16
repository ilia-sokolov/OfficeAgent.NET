---
name: officeagent-requirements
description: Explain what the OfficeAgent skills need when the OfficeAgent tools are missing. Use when the user asks to edit, review, redline or fill a .docx, .pptx or .xlsx file with OfficeAgent, or asks how to get OfficeAgent working, and tools such as list_connections or apply_plan are not available. Do not use when the OfficeAgent tools are already available.
---

# When the OfficeAgent tools are missing

This plugin provides instructions only. Check which interface can access the requested file.

- For an MCP request, a session attachment or a managed document ID, use the configured OfficeAgent tools. Check the tools the host exposes and call `list_connections` when available. If the required tools are missing, explain that the **OfficeAgent** plugin (`officeagent`) supplies the MCP server. Never copy a managed document elsewhere to bypass a missing connection.
- For an authorised local file, an available OfficeAgent Python library or CLI may support the edit directly. Check that the host allows local access and that the interface supports the operation. Use `officeagent-integration` to choose the workflow.

Leave setup and access changes to the user. When no suitable route is available, explain what is missing and offer draft wording or a template plan. Only report an edit as complete after verifying the saved file.
