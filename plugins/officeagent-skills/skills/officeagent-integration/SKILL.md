---
name: officeagent-integration
description: Help developers choose an OfficeAgent workflow for existing Word, Excel and PowerPoint files in Python, the CLI, .NET, MCP or Microsoft Agent Framework. Use for integration design, document access and verification.
---

# Choose an OfficeAgent workflow

Start with the user's requested interface and where the file lives. A local library cannot
grant access to a managed document.

- **Managed file, session attachment or explicit MCP request.** Use the host's OfficeAgent
  tools and document IDs. The separate OfficeAgent plugin supplies the MCP server. Check
  that the required connection is available. For Word review use `word-document-review`.
- **Authorised local file in Python.** The `officeagent` library works directly on existing
  documents without an MCP server. Use the table below to plan the edit.
- **Local CLI.** Check that the available interface supports the requested operation and
  preview. If a capability is missing, explain the gap before suggesting a different route.
- **C# application.** Start with the direct client. Keep model calls separate from document
  access and validation.

## Plan a Python edit

Use the matching Python skill when available. These skills are separate from this plugin.

| Task | Python skill | Inspect and verify |
| --- | --- | --- |
| Redline a Word agreement | `docx-tracked-changes` | Find the intended occurrence. Check the revision author and text alongside earlier comments and revisions. |
| Fill a Word template | `docx-template-fill` | Inspect field tags and repeating rows. Preview the whole batch and use its token with the unchanged inputs. Check row counts and remaining placeholders. |
| Update Excel inputs or formulas | `xlsx-cell-edit` | Check sheet names and cell addresses. Verify stored formulas and recalculate in Excel before reporting totals. |
| Update a slide or chart | `pptx-template-edit` | Identify the shape and chart from the deck. Verify the series, categories, embedded data and slide layout. |

## Design a .NET integration

Use Core and the Word, Excel or PowerPoint modules the application needs. Keep their versions
aligned. Python releases have their own version numbers. Use `StreamHandle` for caller-owned
bytes or a bounded provider for stable document IDs and saved versions.

Keep the direct client testable on its own. For Microsoft Agent Framework, expose
`OfficeAgentTools` only with the capabilities the host grants. Registration and creation
need separate permission. The host controls access and storage.

## Verify the result

Inspect the current file before planning edits. For comparisons, require a complete result
and a plan. Preview all changes and resolve every error before saving. Respect any approval
step. If the file changes, inspect it again, rebuild the plan and renew approval.

Save a separate copy when requested. Reopen the result and verify the requested changes
before reporting success. Check visual layout in Office when it matters.
