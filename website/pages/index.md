---
hide:
  - toc
---

# Edit Word, PowerPoint and Excel files

Use OfficeAgent to propose a change in a contract, fill a company template or update a chart in a deck. Preview the changes, then save an editable copy. The core engine runs locally without Office installed.

<div class="grid cards" markdown>

-   **[Build with C#](dotnet.md)**

    Run a complete example using two NuGet packages.

-   **[Connect an agent](agents.md)**

    Try the CLI or set up an MCP client with a review step.

-   **[Write Python ↗](https://ilia-sokolov.github.io/officeagent-python/)**

    Install with pip. Find scripts, notebooks and the Python API.

</div>

[Install Claude Code or Codex workflows](agents.md#install-for-claude-code-or-codex) · [Run seven Python and C# examples](https://github.com/ilia-sokolov/officeagent-examples)

## See a contract review in Word

A customer asks for 45 days to pay. The document already contains a proposed interest rate change and a question about liability. Our C# example changes the payment term and adds a comment. Open the copy in Word to accept or reject the new edit separately.

[![Word shows the payment change in red, the earlier interest rate change in blue and both reviewers’ comments.](examples/payment.png)](examples/reviewed.docx)

[Download reviewed DOCX](examples/reviewed.docx){ .md-button .md-button--primary }
[Original DOCX](examples/services-agreement.docx){ .md-button }
[Run the example](dotnet.md)

## Find your next step

[Set up VS Code](editors.md#vs-code-with-copilot){ .md-button }
[Set up Cursor](editors.md#cursor){ .md-button }
[Calculate Excel formulas](editors.md#calculate-excel-formulas)

- [Choose a task](recipes.md) for Word templates, PowerPoint layouts, Excel formulas and report updates.
- [Compare OfficeAgent with the Open XML SDK](choose-officeagent.md#officeagentnet-or-the-open-xml-sdk-directly) before choosing a library.
- [Check what was tested in Office](native-compatibility.md) and [what survives a Word edit](word-preservation-evidence.md).
- [Deploy a server](deployment.md) or [connect document storage](document-providers.md).

This hub covers **OfficeAgent.NET {{version}}**. [Other versions](versions.md) · [C# API](csharp-api.md) · [Agent index](llms.txt)
