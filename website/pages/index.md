---
hide:
  - toc
---

# Edit Office documents where they live.

**Built for AI agents.** Edit existing Word, PowerPoint and Excel files with OfficeAgent’s open-source Python and .NET libraries or its MCP server.

Redline a contract in SharePoint, refresh a chart in a PowerPoint deck on Google Drive or update a workbook in iManage Work. Preview each change before saving it back to the source. Work locally or use a [configured connection](document-providers.md) in .NET or MCP.

## Try a sample and check the result

<div class="grid cards" markdown>

-   **[Word · Redline a contract](dotnet.md)**

    Change 30 days to 45. Check that the earlier interest revision and liability comment survive.

    [Original DOCX](examples/services-agreement.docx) · [Reviewed DOCX](examples/reviewed.docx)

-   **[PowerPoint · Refresh a chart](https://ilia-sokolov.github.io/officeagent-python/recipes/powerpoint-chart/)**

    Add Q4 revenue of 52.5 against a target of 52. Inspect slide 3 and the embedded data.

    [Original PPTX](examples/quarterly-review.pptx) · [Review the slide](visual-review.md)

-   **[Excel · Recalculate a forecast](https://ilia-sokolov.github.io/officeagent-python/recipes/excel-calculation/)**

    Change consulting days and the discount. Verify the saved total moves from 18,870 to 21,438.

    [Original XLSX](https://ilia-sokolov.github.io/officeagent-python/samples/pricing-model.xlsx) · [Calculated XLSX](https://ilia-sokolov.github.io/officeagent-python/outputs/calculated.xlsx)

</div>

[Render slides before saving](visual-review.md){ .md-button .md-button--primary }
[Edit on managed storage](managed-edit.md){ .md-button }

<div class="grid cards" markdown>

-   **[Build with C#](dotnet.md)**

    Run a complete example using two NuGet packages.

-   **[Connect an agent](agents.md)**

    Set up MCP, try compact results and review edits before saving.

-   **[Write Python ↗](https://ilia-sokolov.github.io/officeagent-python/)**

    Install with pip. Find scripts, notebooks and the Python API.

</div>

[Install Claude Code or Codex workflows](agents.md#install-for-claude-code-or-codex) · [Run seven Python and C# examples](https://github.com/ilia-sokolov/officeagent-examples)

## Choose by task

| Task | Python | .NET | MCP |
| --- | --- | --- | --- |
| Edit existing DOCX, PPTX and XLSX files | Yes | Yes | Yes |
| Track Word changes and keep comments | Yes | Yes | Yes |
| Refresh an editable PowerPoint chart | Yes | Yes | Yes |
| Calculate supported Excel formulas | `book.calculate()` | `OfficeAgent.Excel.Calculation` | `CalculateFormulas` on the connection |
| Preview changes before saving | `preview()` | Dry run | `preview_plan` on Full or Edit |
| Inspect page or slide images | Use MCP or .NET | `OfficeAgent.Rendering` | Configured render tools |
| Edit in SharePoint, Google Drive or iManage Work | Use MCP or .NET | Document provider | Configured connection |
| Save to the original local file | `save()` | Replace | Replace on a folder connection |

For Python calculation use `officeagent` 0.2+ with `officeagent-engine` 1.5+ and check `officeagent doctor --json`. Review skipped formulas and errors before using totals. Rendering needs a backend. Check exact layout in Office. Managed files require an authorised connection.

## Check the result before sharing it

| Task | Where to start | What to verify |
| --- | --- | --- |
| Preview an edit | [Python](https://ilia-sokolov.github.io/officeagent-python/), [.NET](dotnet.md) or [MCP](agents.md) | Confirm the exact paragraph, cell or chart and review the proposed change. |
| Calculate a forecast | [.NET evaluator](excel.md#formula-calculation), [MCP settings](editors.md#calculate-excel-formulas) or [Python 0.2+](https://ilia-sokolov.github.io/officeagent-python/recipes/excel-calculation/) with a calculation-enabled engine | Check common formulas such as `ROUND` and `VLOOKUP`. Review skipped cells and errors before using totals. |
| Render a file | [MCP render tools](rendering.md#render-tools-for-agents) or [OfficeAgent.Rendering](rendering.md) for .NET | Compare the original with the proposed pages before saving. Check table breaks and clipped text. Exact layout can differ in Office. |
| Review a change in Microsoft 365 Copilot | [Review before saving](mcp-server.md#review-before-it-is-saved) | Choose which edits to apply. The server checks that the original is unchanged. |

## See a contract review in Word

A customer asks for 45 days to pay. The document already contains a proposed interest rate change and a question about liability. Our C# example changes the payment term and adds a comment. Open the copy in Word to accept or reject the new edit separately.

[![Word shows the payment change in red, the earlier interest rate change in blue and both reviewers’ comments.](examples/payment.png)](examples/reviewed.docx)

[Download reviewed DOCX](examples/reviewed.docx){ .md-button .md-button--primary }
[Original DOCX](examples/services-agreement.docx){ .md-button }
[Run the example](dotnet.md)

## Find your next step

[Set up VS Code](editors.md#vs-code-with-copilot){ .md-button }
[Set up Cursor](editors.md#cursor){ .md-button }
[Enable calculation in MCP](editors.md#calculate-excel-formulas)

- [Choose a task](recipes.md) for Word templates, PowerPoint layouts, Excel formulas and report updates.
- [Compare OfficeAgent with the Open XML SDK](choose-officeagent.md#officeagentnet-or-the-open-xml-sdk-directly) before choosing a library.
- [Check what was tested in Office](native-compatibility.md) and [what survives a Word edit](word-preservation-evidence.md).
- [Deploy a server](deployment.md) or [connect document storage](document-providers.md).

This hub covers **OfficeAgent.NET {{version}}**. [Other versions](versions.md) · [C# API](csharp-api.md) · [Agent index](llms.txt)
