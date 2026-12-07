---
name: officeagent-requirements
description: Explain what the OfficeAgent skills need when the OfficeAgent tools are missing. Use when the user asks to edit, review, redline or fill a .docx, .pptx or .xlsx file with OfficeAgent, or asks how to get OfficeAgent working, and tools such as list_connections or apply_plan are not available. Do not use when the OfficeAgent tools are already available.
---

# When the OfficeAgent tools are missing

The `word-document-review` skill, and the document workflows in `officeagent-integration`,
work through the OfficeAgent MCP server. This plugin contains skills only: it does not include
or start that server. The server comes with the **OfficeAgent** plugin (`officeagent`),
published by the same OfficeAgent.NET project.

## 1. Check the tools

If tools named `list_connections`, `inspect_document` and `apply_plan` are available, the server
is connected. Call `list_connections` and continue with the user's task instead of this skill.

## 2. If they are missing, say so plainly

Tell the user, in one or two sentences, that editing their files this way needs the OfficeAgent
server, which comes with the OfficeAgent plugin, and that they can ask again once its tools
appear. Do not install packages, run setup commands or change MCP configuration yourself.

## 3. Help without the server, honestly

Until the tools are available you can still:

- read text the user pastes, and point out what to change and why;
- draft the exact replacement wording, clause by clause, for the user to apply in Word with
  Track Changes on;
- plan a deck or template fill as a list of slides, shapes or fields and their new content.

Do not produce a rewritten copy of the file and present it as the original with its formatting,
comments and revisions kept. Only the OfficeAgent tools edit the real package that way.
