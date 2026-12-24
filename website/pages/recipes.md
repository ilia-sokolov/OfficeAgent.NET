# Examples by task

Start with the included files and check the result before using your own documents. The C# projects below use the [{{version}} source tree](https://github.com/ilia-sokolov/OfficeAgent.NET/tree/v{{version}}/samples). Python examples open in the separate Python documentation.

| Task | Start with | What to check |
| --- | --- | --- |
| Update a PowerPoint chart and inspect the proposed slide | [Render the Q4 chart](visual-review.md) | Compare the Q4 bars, category labels and legend. |
| Save an approved edit in place | [Run the storage example](managed-edit.md) | Verify the output ID and receipt against a fresh read. |
| Calculate Excel formulas | [C# evaluator](excel.md#formula-calculation) · [MCP configuration](editors.md#calculate-excel-formulas) · [Python recalculation](https://ilia-sokolov.github.io/officeagent-python/recipes/excel-calculation/) | Inspect errors and skipped formulas before using totals. |
| Render pages or slides | [MCP preview](rendering.md#render-tools-for-agents) · [.NET rendering](rendering.md) · [PageCounter sample](https://github.com/ilia-sokolov/OfficeAgent.NET/tree/v{{version}}/samples/PageCounter) | Inspect PNG pages for overflow. Use the target Office application for exact layout. |
| Redline a contract | [C# script](dotnet.md) · [Agent prompt](agents.md) · [Python](https://ilia-sokolov.github.io/officeagent-python/word-tracked-changes/) | The earlier revision and comment remain available for review. |
| Accept or reject proposed text | [Pending revisions](pending-revisions.md) · [Python](https://ilia-sokolov.github.io/officeagent-python/recipes/revisions/) | Inspect which revisions are supported before deciding. |
| Compare Word drafts | [C# project](https://github.com/ilia-sokolov/OfficeAgent.NET/tree/v{{version}}/samples/DocumentComparison) · [Comparison guide](document-workflows.md#compare-two-word-documents) | Review differences and the documented comparison limits. |
| Produce quotes from a template | [C# project](https://github.com/ilia-sokolov/OfficeAgent.NET/tree/v{{version}}/samples/TemplateBatch) · [Python](https://ilia-sokolov.github.io/officeagent-python/word-templates/) | Preflight the data and inspect repeating rows in one output first. |
| Update a presentation | [C# project](https://github.com/ilia-sokolov/OfficeAgent.NET/tree/v{{version}}/samples/PowerPointReviewEdits) · [Python](https://ilia-sokolov.github.io/officeagent-python/powerpoint/) | Review slide layouts and [PowerPoint limits](powerpoint.md#known-gaps). |
| Change a pricing model | [C# project](https://github.com/ilia-sokolov/OfficeAgent.NET/tree/v{{version}}/samples/ExcelInputUpdate) · [Python](https://ilia-sokolov.github.io/officeagent-python/excel/) | Verify the formulas and [recalculate before using totals](excel.md#formula-calculation). |
| Refresh a report | [Workbook to Word or PowerPoint](report-refresh.md) | Check the workbook values first. External data sources need a separate refresh. |

## Before using your own files

- Use a copy of a representative document. Check [format support](choose-officeagent.md#use-officeagentnet-when) for the exact operation. Password-encrypted files and encrypted sensitivity labels require a different workflow.
- For SharePoint and other shared storage, [configure the provider](document-providers.md) and [plan for a failed or uncertain write](recovery.md).
- A successful preview checks the plan. Use the calculation report for totals and page images for visual checks. Confirm exact layout in the target application. [See the native Office test results](native-compatibility.md).
