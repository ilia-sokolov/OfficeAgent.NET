# Visual rendering

OfficeAgent's normal preview is structural: it validates a plan and reports the changes it would
make without writing the package. It remains available with no renderer installed. Applications
that also need page images can add the optional `OfficeAgent.Rendering` package and call the
`IDocumentRenderer` boundary from `OfficeAgent.Abstractions`.

```csharp
IDocumentRenderer renderer = new LibreOfficeDocumentRenderer();
await using var input = File.OpenRead("proposal.docx");

var result = await renderer.RenderAsync(input, new RenderOptions
{
    FileName = "proposal.docx",
    Timeout = TimeSpan.FromSeconds(45),
    MaximumInputBytes = 25 * 1024 * 1024,
    MaximumWorkingSetBytes = 512L * 1024 * 1024,
    MaximumPages = 100,
    MaximumOutputBytes = 50L * 1024 * 1024
});
```

`LibreOfficeDocumentRenderer` accepts `.docx`, `.pptx`, and `.xlsx`. It runs LibreOffice in a
new temporary profile to produce PDF, then turns the PDF into ordered PNG page images with the
`Rasterizer` you choose:

| `Rasterizer` | What runs | Install |
| --- | --- | --- |
| `Pdftoppm` (the default, as in 1.4) | Poppler's `pdftoppm`, a child process | Poppler, GPL licensed; set `PdfToPpmExecutable` when it is not on `PATH` |
| `Pdfium` | PDFium, BSD licensed, built without JavaScript or XFA, in the calling process | Nothing: the PDFium NuGet packages this one references bring it for Windows, Linux and macOS on x64 and arm64. The MCP server leaves it out; see [below](#pdfium-for-the-local-backend) |

Either way configure `LibreOfficeExecutable` when `soffice` is not on `PATH`. PDFium parses the
PDF inside your process. The PDF is LibreOffice's output, but it can carry images and graphics
taken from the document, so for documents you do not trust render in the renderer image instead
(below), where PDFium runs inside the container.

`FirstPage` and `LastPage` render part of a document; a slide is a page, and a workbook prints
sheet by sheet. `MaximumPages` limits the pages rendered, not the pages the document has. With
`Pdfium`, the result's `DocumentPageCount` says how many pages the whole document has.

Before any backend process starts, the renderer checks that the file really is the macro-free
OOXML package its extension declares: a zip whose `[Content_Types].xml` names the Word,
PowerPoint or Excel main part, with no macro-enabled part and no VBA project. Anything else fails
with `renderer-failed`. The check matters because LibreOffice chooses an import filter from the
content, not the name, so without it a `.docx` name would hand arbitrary bytes, such as plain
text, RTF or an OpenDocument file with macros, to one of its parsers.

The implementation copies a bounded input into a unique temporary directory, redirects and
drains process output through fixed-size buffers without retaining it, samples each renderer
process's working set, and watches elapsed time, page count, and output bytes. The single timeout
covers conversion, rasterization, and redirected-output draining. A limit violation stops the
tracked renderer process tree and returns a stable failure code with no partial pages.
Cancellation also stops the tracked process tree. Temporary input and output are deleted after
the result when the operating system releases them.

The working-set check is a process-level guard. For documents from untrusted callers, run the
renderer inside an OS boundary that applies hard aggregate CPU, memory, filesystem, and process
limits to LibreOffice and all descendants. `SandboxedDocumentRenderer` is a tested one: it runs
the [renderer image](../deploy/renderer/README.md), published with each release as
`ghcr.io/ilia-sokolov/officeagent-renderer:<version>`, in a fresh Linux container per render,
with no network, a read-only root, no capabilities, and kernel-enforced memory and process
limits, each proved by an automated test. Where the host has no container engine,
`RemoteDocumentRenderer` sends documents to the same image running as a service
(`--serve`) over https with a key; that container serves many renders, so the README says when
each fits.
The in-process monitor cannot guarantee that an already-detached descendant is terminated or
included in the working-set sample. Keep renderer
workers away from service credentials and network access. Do not log renderer stdout, stderr,
input bytes, or rendered pages; they may contain document content or sensitive paths.

The renderer reports `renderer-unavailable`, `renderer-failed`, `renderer-output-missing`,
`input-limit-exceeded`, `render-timeout`, `memory-limit-exceeded`, `page-limit-exceeded`,
`output-limit-exceeded`, or `invalid-render-options`. The first implementation returns page
images. Visual overflow detection requires a chosen renderer and a representative document
corpus and is not inferred from these images yet.

Registering an `IDocumentRenderer` in the service collection before `AddOfficeAgent()` makes
`describe_capabilities` report `renderingAvailable: true`. The flag means a renderer is
registered, not that its backend is healthy; a missing backend is reported per render as
`renderer-unavailable`.

## Reading the result

`RenderAsync` does not throw when a renderer is missing or a limit is hit. It returns a
`RenderResult` that is either a success carrying pages or a failure carrying a code. The two
states cannot be mixed, and a failed result carries no pages.

Because a page count drives decisions such as "refuse anything over four pages", reading pages
from a failed render is a mistake that must not read as an empty document. `Pages` and
`PageCount` therefore throw `RenderFailedException`, carrying the failure code, unless rendering
succeeded:

```csharp
var result = await renderer.RenderAsync(input, options);

// Fails closed: on a container with no LibreOffice installed this throws
// RenderFailedException("renderer-unavailable"), it does not report zero pages.
if (result.PageCount > 4) return Reject("The contract exceeds four pages.");
```

`PageCount` counts the pages rendered. When you render a range, compare `DocumentPageCount`
instead.

To branch on the failure instead of catching it, check `Succeeded`, call `EnsureSucceeded()`, or
use `TryGetPages`:

```csharp
if (!result.TryGetPages(out var pages))
{
    logger.LogError("Rendering failed: {Code}", result.FailureCode);
    return Reject("The page count could not be established.");   // never admit on failure
}
```

A page count is the pagination of whichever renderer produced it. LibreOffice and Word can
disagree on documents containing tables, unembedded fonts, unresolved fields, or pending
revisions, so pin the renderer version and the container's font set, and report the count
alongside the renderer that produced it rather than as an absolute property of the file.
Resolve revisions before measuring: an unaccepted insertion changes text length and therefore
pagination.

## Render tools for agents

`OfficeAgentToolsOptions.Renderer` adds two tools to the full and Edit profiles (the Copilot
profile has none):

- `render_document(connectionId, documentId, pages)` returns a JSON summary and one PNG image per
  page: one page (`"3"`) or a range (`"2-4"`).
- `render_preview(connectionId, documentId, planJson, pages)` applies a plan in memory, saves
  nothing, and renders the edited document. With `pages` `"changed"`, the default, it renders the
  document before and after and returns the pages that look different, so an agent can see text
  overflowing a placeholder or a table breaking across a page before it applies the plan. An
  invalid plan returns the same errors as `preview_plan`.

A call returns at most `MaximumRenderedPages` images (3 by default, 10 at most) at `RenderDpi`
(96 by default). An image costs a model far more than the text of the same page, so the tool
descriptions tell it to render only what it needs to look at. In the MCP server, set
`OfficeAgent:Rendering:Backend` to `Local`, `Sandbox` or `Remote`; see
[the MCP server settings](mcp-server.md#settings).

## PDFium for the Local backend

The MCP server does not carry PDFium. The `Sandbox` and `Remote` backends do not need it, because
the renderer image has its own. For `Local`, install LibreOffice, then run this once as the user
who runs the server:

```bash
officeagent-mcp --install-pdfium
```

With `uvx`, that is `uvx officeagent-mcp --install-pdfium`. The command downloads the PDFium build
for this machine, about 4 MB, from the
[pdfium-binaries release](https://github.com/bblanchon/pdfium-binaries/releases/tag/chromium/8206)
on GitHub. It installs nothing unless both the download and the library inside have the SHA-256
this release expects. The library goes in the user's local application data folder, under
`OfficeAgent/pdfium`, and is checked again when the server loads it. There are builds for Windows,
Linux with glibc and macOS, on x64 and arm64. The server never downloads PDFium by itself; until it
is installed, a render returns `renderer-unavailable` with this command.

On a machine without internet access, or on Alpine, copy a PDFium library there and set
`OfficeAgent:Rendering:PdfiumPath` to the file. The server loads that file as it is, without
checking it. When a new release of OfficeAgent pins another PDFium version, run the command
again.
