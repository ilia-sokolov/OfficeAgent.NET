# Renderer image

The image that renders Word, PowerPoint and Excel pages for documents you do not trust,
published with each release as `ghcr.io/ilia-sokolov/officeagent-renderer:<version>`. LibreOffice
writes a PDF and PDFium turns it into PNG pages. It runs two ways:

- **One container per render** (`SandboxedDocumentRenderer` in `OfficeAgent.Rendering`, the MCP
  server's `Sandbox` backend). The document goes in on stdin and the page images come out on
  stdout, so the container needs no network and no host mount, and is removed after the render.
  This is the isolation the checklist below proves.
- **As a service** (`--serve`, `RemoteDocumentRenderer`, the MCP server's `Remote` backend), for
  a host with no container engine, such as an Azure container app. It renders each request in a
  fresh LibreOffice profile, but the container lives across requests; see
  [residual risks](#residual-risks).

Rendering stays optional: structural preview works without it. Register either renderer as the
`IDocumentRenderer` and discovery reports `renderingAvailable: true`.

## What it contains

| Path | Purpose |
| --- | --- |
| `Dockerfile` | The image. Base image pinned by digest, every package pinned by version |
| `officeagent-hardening.xcd` | LibreOffice registry layer, finalized so no profile can override it |
| `worker/` | The in-container worker: bounded stdin request, `LibreOfficeDocumentRenderer` with PDFium, JSON result on stdout; or the same over HTTP with `--serve` |
| `test/officeagent-permissive.xcd` | Test only: the control image for the hardening tests. Never deploy it |

## Build

```bash
dotnet publish deploy/renderer/worker -c Release -o deploy/renderer/worker/bin/publish
docker build --target hardened -t officeagent-renderer:reference deploy/renderer
```

The worker publishes self-contained for `linux-x64`: it carries its own .NET 10 runtime, so the
image needs no .NET runtime image. Microsoft publishes no .NET 10 image on Debian 12, whose
LibreOffice and Poppler builds the image pins. The bundled runtime is the one that ships with
the SDK doing the publish, so runtime security fixes reach the image only when you rebuild it
with a current .NET 10 SDK.

Or pull the published image, pinned by digest:

```bash
docker pull ghcr.io/ilia-sokolov/officeagent-renderer:1.5.0
```

## As a service

```bash
docker run -d -p 8080:8080 -e OFFICEAGENT_RENDERER_KEY=<a key of 32 characters or more> \
  ghcr.io/ilia-sokolov/officeagent-renderer:1.5.0 --serve
```

`POST /render` takes the stdin protocol as its body with `Authorization: Bearer <key>` and
returns the same JSON; `GET /healthz` answers `ok`. A replica renders one document at a time
(`OFFICEAGENT_RENDERER_CONCURRENCY` raises it) and answers 429 when busy. The service keeps to
its own ceilings whatever the caller asks: 2 minutes, 100 MiB in, 200 pages, 100 MiB out, 36 to
300 DPI. Run it on an internal address only, as the Azure template does.

The pins make the build fail rather than drift when Debian supersedes a security update. When
that happens, update the pins, rebuild, and rerun the reference tests as a recorded change.

## Deployment checklist

Each line is enforced by the container arguments in `SandboxedDocumentRenderer.RunArguments`,
and proved by the named test in [`tests/OfficeAgent.RenderSandbox.Tests`](../../tests/OfficeAgent.RenderSandbox.Tests).
Every protection was also removed one at a time to confirm that its test then fails.

| Boundary | How | Proved by |
| --- | --- | --- |
| No network | `--network none` | `Network_is_denied`, with a control that connects on the default network |
| Read-only root, one bounded scratch directory | `--read-only`, `--tmpfs /tmp:size=…` | `Only_the_scratch_directory_is_writable` (mount checked `ro`), `Scratch_space_is_bounded` |
| No host path shared | input on stdin, no `-v` | `No_host_path_is_mounted` |
| Unprivileged | `--user 10001:10001`, `--cap-drop ALL`, `no-new-privileges` | `The_worker_runs_unprivileged` (effective and bounding capabilities empty) |
| Process limit | `--pids-limit` | `The_process_limit_holds`, with a control that fits |
| Memory limit, swap included | `--memory`, `--memory-swap` | `The_memory_limit_is_enforced_by_the_kernel`, with a control that fits |
| CPU quota | `--cpus` | argument only; not measured |
| Time limit and cleanup | host deadline, `docker kill`, `--rm` | `A_timed_out_render_leaves_no_container_behind` |
| Input, page and output bounds | enforced on the host and in the worker | `An_oversized_input_…`, `The_page_limit_holds_…`, `The_output_limit_holds` |
| Only the declared OOXML package reaches LibreOffice | `LibreOfficeDocumentRenderer` checks `[Content_Types].xml` and refuses macros | `Content_that_is_not_the_declared_package_…`, `Bytes_that_are_not_a_document_…` |
| No macro runs, no local file is linked in | finalized `.xcd` layer | `A_document_event_macro_does_not_run`, `A_linked_local_file_…` (see residual risks) |
| Failures carry no document content | stable codes; stderr drained and discarded | `Failure_messages_carry_no_document_content` |

Also set by the deployer and not proved here: run the host's container engine with its own
hardening (a rootless engine or user namespaces, and the default seccomp and AppArmor or
SELinux profiles), keep the renderer host away from service credentials, and never log renderer
output.

## Residual risks

- **Format confusion is closed only at the package check.** LibreOffice picks an import filter
  from content, not the file name. Any bytes it receives are parsed by whichever of its filters
  matches, which is why the renderer refuses anything that is not the declared macro-free OOXML
  package before the backend starts.
- **The registry hardening is not proven effective on this backend.** Macro security and
  "never update links" are set and finalized. On LibreOffice 7.4.7, though, headless
  conversion neither ran a document-event macro nor followed a linked section even in the
  permissive control. So the tests prove the property, that nothing ran and nothing was
  included, but cannot prove the settings are the reason. Treat them as defense in depth.
- **The container is the boundary, not a guarantee against a kernel or engine escape.** It
  protects the host as far as the container runtime does.
- **The service shares one container across requests.** With `--serve`, every document runs in
  a fresh LibreOffice profile and scratch directory, but a document that compromised LibreOffice
  could stay in the container and see the documents rendered after it. The checklist above
  applies to one container per render. Use the service for documents from your own
  organization, keep it on an internal address with no outbound network, and restart replicas
  regularly; use one container per render for documents from outside.
- **Pagination is LibreOffice's**, and can differ from Word's; see [rendering](../../docs/rendering.md).

## Portability

Proved on Linux containers only: Docker Desktop's Linux engine on Windows, and GitHub's
`ubuntu-latest` runners. Windows containers, macOS without a Linux VM, other runtimes such as
Podman or containerd, and other architectures such as arm64 have not been verified and are not
claimed.

## Provenance

| Component | Version | Licence |
| --- | --- | --- |
| `debian:bookworm-slim` | `sha256:3783cc01769c7b2b1b83a5c5ad96c815348e28ed7da68e2e3687004faa906251` (Debian 12.15) | Debian packages under their own licences |
| .NET runtime, bundled with the worker | The runtime of the SDK that publishes it (10.0.5 with SDK 10.0.201) | MIT |
| LibreOffice (`libreoffice-*-nogui`) | `4:7.4.7-1+deb12u14`, reporting `LibreOffice 7.4.7.2` | MPL-2.0, Apache-2.0 |
| PDFium (`bblanchon.PDFium.Linux` NuGet package, in the worker) | `161.0.8206`, built without V8 or XFA | BSD-3-Clause (PDFium), Apache-2.0 (the build) |
| `fonts-dejavu-core` | `2.37-6` | Bitstream Vera, GPL-2+ |
| `fonts-liberation2` | `2.1.5-1` | SIL OFL 1.1, GPL-2+ |
| `fontconfig` | `2.14.1-4` | permissive (Keith Packard notice) |

Licences were read from `/usr/share/doc/*/copyright` in the built image.

The Debian packages in the published image are unmodified builds from Debian, whose sources
Debian publishes for each pinned version. The image adds the worker, which is MIT licensed, and
PDFium. [`THIRD-PARTY-NOTICES.txt`](THIRD-PARTY-NOTICES.txt), in the image at
`/opt/officeagent/THIRD-PARTY-NOTICES.txt`, has the licences of PDFium and the libraries compiled
into it. When you change the PDFium version, take the new texts from the `licenses` folder of the
matching [pdfium-binaries release](https://github.com/bblanchon/pdfium-binaries/releases) and
update the pinned downloads in `src/OfficeAgent.Mcp/PdfiumLibrary.cs`; a test fails until the
versions agree.
