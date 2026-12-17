# Use OfficeAgent in VS Code or Cursor

Try a Word review without granting access to a folder. The configuration below starts OfficeAgent MCP {{version}} with [uvx](https://docs.astral.sh/uv/getting-started/installation/) on the machine running the editor tools. The first run downloads the server. It uses standard input and output and needs no running Office application.

## VS Code with Copilot

[Review in VS Code]({{vscode_install}}){ .md-button .md-button--primary }

Review the command and settings in the editor before installing. If the link is blocked, add the following entry to the `servers` object in `.vscode/mcp.json`. Merge it with any existing entries. This example shows a complete new file.

```json
{{vscode_config}}
```

Open the command palette, run **MCP: List Servers**, then start **officeagent**. In Chat, check the available tools.

## Cursor

In your project, merge the `officeagent` entry below into `mcpServers` in `.cursor/mcp.json`. Review the command before enabling it in Cursor's MCP settings. Start a new Agent conversation and check that OfficeAgent tools appear.

```json
{{cursor_config}}
```

## Verify the connection

Ask the agent to call `list_connections`. Expect a **session** connection with DOCX, PPTX and XLSX support. If other connections appear, inspect the host configuration before sharing a document. If the editor cannot find `uvx`, check the executable path in the environment where the editor runs its tools.

Download the [sample agreement](examples/services-agreement.docx) and try this prompt in a client that can import file bytes.

> Import the sample agreement into the OfficeAgent session. Show me the existing comment and revision. Preview a tracked change from thirty days to forty-five days. Leave the interest rate and liability question intact. Wait for my approval.

On approval, check the preview still matches the document, apply it in the session and export the edited bytes to a new file. Reopen the copy to verify both revisions and the question. Session data expires when the server stops. The editor and model may receive document contents and tool output. Use fictional data for the first run.

If the client cannot transfer the file reliably, use the [dedicated folder example](agents.md#connect-an-mcp-client) with just the sample file. Keep approval for write tools enabled in the host. For coding agents that can run local Python, [choose a task skill](https://ilia-sokolov.github.io/officeagent-python/skills/).

## Calculate Excel formulas

For this session, calculation is off by default. To calculate supported formulas, set `OfficeAgent__EphemeralCalculateFormulas` to `"true"` in the server's `env` and restart. For a folder connection use its `CalculateFormulas` option. Check `calculatesFormulas` in the connection and the calculation report for errors and skipped cells before reporting totals.

The [optional .NET evaluator](excel.md#formula-calculation) handles a subset of Excel functions. The [Python API](https://ilia-sokolov.github.io/officeagent-python/excel/) writes formulas and requests recalculation. Use Excel for a complete recalculation before relying on unverified results.

[VS Code installation links](https://code.visualstudio.com/api/extension-guides/ai/mcp) · [Cursor MCP configuration](https://cursor.com/docs/context/mcp)
