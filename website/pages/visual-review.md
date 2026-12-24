# Render a PowerPoint slide before saving

Compare slide 3 of a quarterly review with a proposed update. The original chart ends at Q3. The proposal adds Q4 revenue of 52.5 against a target of 52. Check the axis, labels and legend while the original deck is unchanged.

{{slide_images}}

## Run it on a trusted sample

Download [review_chart.py](examples/review_chart.py) and [quarterly-review.pptx](examples/quarterly-review.pptx) into a new folder. Use a fresh Python 3.10+ environment, the full MCP profile and LibreOffice with `soffice` on PATH. The script is a small MCP client. The Python library’s `preview()` checks the edit plan separately.

```sh
python -m pip install officeagent-mcp=={{version}}
officeagent-mcp --install-pdfium
```

Run in that folder on macOS or Linux.

```sh
OfficeAgent__Rendering__Backend=Local python review_chart.py --render
```

In Windows PowerShell use these commands.

```powershell
$env:OfficeAgent__Rendering__Backend = "Local"
python review_chart.py --render
```

Open `before.png` and `after.png`. Each shows slide 3. Use a fresh folder for another run because the script refuses to replace images. It does not save the deck by default. For documents you do not trust, use an approved [sandbox or remote renderer](rendering.md#render-tools-for-agents).

## What the agent calls

1. Register the deck, inspect it and find its chart path. Include the inspected snapshot in the plan.
2. Call `preview_plan`. Check the target and proposed series. The example uses `setChartData` to update the existing chart.
3. Call `render_document` with `pages="3"`. Pass the same connection and document IDs plus the serialized plan to `render_preview` with `pages="3"`. Each call returns an image and a report. To locate affected pages across a larger deck, request `pages="changed"` on the preview and check for omitted pages.
4. Inspect the images. After [saving an approved update](managed-edit.md), use **Edit Data** in PowerPoint to verify both series. Check exact layout in the target application.

If the tools are absent, check the rendering backend and profile. Full and Edit can expose them. Copilot uses its own review view. The [Python chart recipe](https://ilia-sokolov.github.io/officeagent-python/recipes/powerpoint-chart/) also works without a renderer.
