---
name: officeagent-integration
description: Choose and wire OfficeAgent for AI agents or applications editing Word, PowerPoint and Excel files. Use for Python, CLI, .NET or MCP integration, managed storage, Excel formula calculation and page rendering. For document edits use the matching task workflow.
---

# Choose an OfficeAgent integration

Respect the requested language, file location and host permissions. Use the narrowest interface that can access the authorised document and perform the operation.

## Route the request

- **Existing local files in Python.** Use the `officeagent` package from [PyPI](https://pypi.org/project/officeagent/) with Python 3.10+. Follow the [Python coding guide](https://ilia-sokolov.github.io/officeagent-python/agents/) for Python setup and verification. Skip the .NET setup below. Python has independent package versions and needs no MCP server.
- **Shell automation.** For a local file and a supported command, check `officeagent --help` and follow the [CLI guide](https://ilia-sokolov.github.io/OfficeAgent.NET/cli/). Preview before writing a copy.
- **MCP or managed storage.** Use the configured tools for provider IDs, session attachments or an explicit MCP request. Keep credentials and access controls in the host. For a Word review through those tools use `word-document-review`. For server wiring see [optional interfaces](#optional-agent-interfaces).
- **C# or Microsoft Agent Framework.** Continue below with the direct .NET client. Add the tool adapter when the application needs model calls.
- **Fresh Excel totals.** In .NET register `OfficeAgent.Excel.Calculation`. For MCP check `calculatesFormulas` on the connection. In Python check for `formulaCalculation` and `book.calculate()`. Verify the report covers the formulas and has no errors before using totals. Recalculate in Excel when coverage is incomplete.
- **Visual review.** If the host offers `render_document` or `render_preview`, use them to inspect current or proposed pages respectively. Otherwise, for page images use [OfficeAgent.Rendering](https://ilia-sokolov.github.io/OfficeAgent.NET/rendering/) in a .NET host with LibreOffice and either PDFium or Poppler. A successful plan preview alone cannot confirm layout.

For Python, use the matching task skill when installed, or open its guide directly.

| Task | Skill | Guide |
| --- | --- | --- |
| Redline a DOCX | `docx-tracked-changes` | [Word review](https://ilia-sokolov.github.io/officeagent-python/word-tracked-changes/) |
| Populate a Word template | `docx-template-fill` | [Word fields and rows](https://ilia-sokolov.github.io/officeagent-python/word-templates/) |
| Update spreadsheet inputs or formulas | `xlsx-cell-edit` | [Excel](https://ilia-sokolov.github.io/officeagent-python/excel/) |
| Update a slide or chart in a deck | `pptx-template-edit` | [PowerPoint](https://ilia-sokolov.github.io/officeagent-python/powerpoint/) |

## Build a .NET integration

For low-level OOXML operations outside the documented plan operations, use the Open XML SDK directly. When combining the SDK and OfficeAgent, follow the tested copy, edit, reinspect workflow in the versioned [SDK interoperability guide](https://github.com/ilia-sokolov/OfficeAgent.NET/blob/v1.5.0/docs/sdk-interoperability.md) and recipe 4 of [recipes](references/recipes.md).

Read the versioned [selection guide](https://github.com/ilia-sokolov/OfficeAgent.NET/blob/v1.5.0/docs/choose-officeagent.md) before choosing packages. Keep all OfficeAgent NuGet packages on the same version.

### Build in this order

1. Choose only the format modules the application needs. Direct Word work normally needs `OfficeAgent.Core` and `OfficeAgent.Word`.
2. Choose a bounded input model. Use `StreamHandle` when the caller owns bytes, or configure a provider when the workflow needs stable document ids and saved outputs.
3. Inspect and find before authoring a plan. Carry the inspection snapshot into the plan when covered-content drift must be detected.
4. Preview the complete plan and handle every error before commit. Never treat preview as a future-write guarantee.
5. Commit, retrieve the canonical output, and assert document semantics. Structural schema checks do not replace native Office or visual review.
6. Add the optional interface only after the direct workflow passes:
   - `OfficeAgent.AgentFramework` exposes `AIFunction` tools over the same client.
   - `OfficeAgent.Mcp` hosts the same engine over stdio or streamable HTTP.

The host owns credentials, authorization, storage roots, resource ceilings, and final file delivery. A skill installation does not install NuGet packages, the .NET runtime, or the MCP server.

## Run the verified recipes

Read [recipes](references/recipes.md). Its installed assets execute:

- a tracked Word replacement plus an unsupported-operation refusal;
- scalar and repeating-table template population;
- a comparison that applies only when coverage is complete;
- an Open XML SDK copy, edit, reinspect workflow plus a refused stale commit.

Do not apply a comparison when `IsComplete` is false or `Plan` is null. On `stale-snapshot`, inspect again and rebuild the plan. On `expect-mismatch`, find the anchor again. On `unsupported-operation`, change the requested operation or format rather than retrying unchanged input. Never reuse an anchor, snapshot, or approved preview across an SDK edit, and never present an SDK edit as carrying an OfficeAgent receipt. There is no supported path that replaces a registered document with externally edited bytes through OfficeAgent; write the SDK output as a separate document and register it.

## Optional agent interfaces

Read [interface configuration](references/interfaces.md) for minimal package and host wiring. Keep the provider and direct `OfficeAgentClient` workflow testable independently of model calls.

For Microsoft Agent Framework, follow the versioned [agent integration guide](https://github.com/ilia-sokolov/OfficeAgent.NET/blob/v1.5.0/docs/agent-integration.md). Expose registration or creation tools only when the host explicitly grants those capabilities.

For MCP, install and configure `OfficeAgent.Mcp` separately using the versioned [MCP guide](https://github.com/ilia-sokolov/OfficeAgent.NET/blob/v1.5.0/docs/mcp-server.md). Confirm the server appears in the client's tool list before relying on it. The skill archive alone cannot prove that runtime connection.

For supported installation and removal of this skill, use the versioned [skill installation guide](https://github.com/ilia-sokolov/OfficeAgent.NET/blob/v1.5.0/docs/skill-installation.md).
