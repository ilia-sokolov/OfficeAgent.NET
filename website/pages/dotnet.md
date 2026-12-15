# Make a Word redline in C#

Use the .NET 10 SDK and a new folder. Download [Review.cs](examples/Review.cs) and [services-agreement.docx](examples/services-agreement.docx) into it. The script pulls [OfficeAgent.Core](https://www.nuget.org/packages/OfficeAgent.Core/{{version}}) and [OfficeAgent.Word](https://www.nuget.org/packages/OfficeAgent.Word/{{version}}) from NuGet on first run. No model or server is involved.

```sh
dotnet run --file Review.cs
```

You should see the two proposed operations and the output filename.

```text
changeText: thirty days -> forty-five days
comment:  -> Can we agree on 45 days?
Saved reviewed.docx
```

Open `reviewed.docx` in Word with **Review → All Markup**. Check clause 3 for the proposed 45 days and the earlier interest rate change. The question on clause 4 should still be there. [Compare with the example result](examples/reviewed.docx).

## How the edit works

The code reads the file once and requires exactly one match for each phrase. Both edits use anchors from that same document. The preview checks the plan. This example commits automatically if validation passes. For a human approval step, pause after showing the preview and before calling `CommitAsync`.

```csharp
{{review}}
```

**Try a failure.** Run it again in the same folder. The final write refuses to overwrite an existing `reviewed.docx`. Move the first result before running it again. Changing the search text to an absent phrase stops the script before it creates any output.

## Use it in an application

- [Integrate the library](getting-started.md) and [choose the format modules](choose-officeagent.md#choose-the-integration-level). Keep package versions aligned.
- [Browse the C# API](csharp-api.md) or [see how anchors and snapshots work](document-plans.md).
- For shared files, [use a provider](document-providers.md) to check versions at save time. This example edits an in-memory copy and never writes to the original path.
- For a model-driven application, [expose tools through Microsoft.Extensions.AI](agent-integration.md).
