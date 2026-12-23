# Changelog

Notable changes per release. The body of each version section is also the text used for the
corresponding GitHub release.

## 1.5.0 - 2026-12-24

### Added

- **Half the text with every request.** The MCP server now sends short instructions and a short
  `preview_plan`, and a new `get_guide` tool returns the rest by topic: `word`, `powerpoint`,
  `excel`, `operations` (the JSON of every operation) and `plan`. An agent reads the PowerPoint
  rules only when it edits a deck. Instructions and tool definitions fall from about 59,500 to
  about 31,000 characters for the default tools. The guides are also published as
  `officeagent://guide/{topic}` resources. Set `Guidance=Full` for the 1.4 text. In the library,
  set `OfficeAgentToolsOptions.Guidance` to `OnDemand` and use
  `OfficeAgentTools.CorePromptGuidance`; `OfficeAgentTools.Guide(topic)` returns a guide.
- **Compact results.** `ResponseFormat=Compact` writes the same results in fewer tokens: each
  result is encoded once rather than as a JSON string holding JSON, quotes and non-ASCII text
  are written as themselves rather than as `\uXXXX`, null values and empty lists are left out,
  a read leaves out the outline beside the paragraphs it repeats, and in the full profile a
  result leaves out the `summary` beside the `changes` it repeats. Reading the sample contract
  is 37% smaller, and 62% smaller in Russian. It is the default for the Copilot profile and the
  new Edit profile; the full profile keeps `Standard`, the 1.4 bytes, until 2.0.
- **An Edit tool profile.** `ToolProfile=Edit` publishes the seven plan tools an agent needs to
  open, read and edit documents (`get_guide`, `list_documents`, `open_document`,
  `find_in_document`, `preview_plan`, `apply_plan`, `edit_document`) with short instructions and
  compact results: about 17,300 characters with each request instead of 59,500. The Azure
  template accepts `toolProfile` `Edit`. In the library, `OfficeAgentToolProfile.Edit` with
  `OfficeAgentTools.EditPromptGuidance`.
- **See the pages.** `render_document` returns pages of a Word, PowerPoint or Excel document as
  PNG images, and `render_preview` applies a plan in memory, saves nothing, and returns the pages
  that look different, so an agent can see an overflowing placeholder or a table broken across a
  page before it applies the plan. Set `OfficeAgent:Rendering:Backend` to `Local` (LibreOffice on
  this machine, with PDFium), `Sandbox` (a fresh locked-down container per render) or `Remote` (the renderer
  service). The full and Edit profiles publish them; a call returns at most 3 pages at 96 DPI by
  default. In the library, `OfficeAgentToolsOptions.Renderer`, `RenderDpi` and
  `MaximumRenderedPages`, and `OfficeAgentClient.ApplyWithoutSavingAsync`.
- **A published renderer image.** `ghcr.io/ilia-sokolov/officeagent-renderer` is released with
  each version: LibreOffice and PDFium, with no Poppler, so it can be published. It runs one
  container per render, as before, or as a service with `--serve` and a key. The Azure
  template's new `rendering` parameter deploys it as an internal container app beside the server.
- **PDFium for the Local backend, installed on request.** The MCP server does not carry PDFium, so
  its downloads stay small. `officeagent-mcp --install-pdfium` downloads the build for this
  machine (about 4 MB), checks its SHA-256 and installs it for the current user. For a machine
  without internet access, set `Rendering:PdfiumPath` to a copy. The server never downloads it by
  itself.
- **PDFium in the library.** `LibreOfficeRendererOptions.Rasterizer` chooses `Pdfium` (BSD
  licensed, from the NuGet packages `OfficeAgent.Rendering` references, for Windows, Linux and
  macOS on x64 and arm64) or `Pdftoppm`, which stays the default. `RenderOptions.FirstPage` and `LastPage` render part of a document, and
  `RenderResult.DocumentPageCount` says how many pages it has.
- **The sandboxed renderer is part of the package.** `SandboxedDocumentRenderer` and
  `SandboxLimits` moved from the deployment reference into `OfficeAgent.Rendering`, in the
  `OfficeAgent.Rendering` namespace, and default to the published image. `RemoteDocumentRenderer`
  sends documents to the renderer service.
- **Review before saving in Microsoft 365 Copilot.** With `ToolProfile=Copilot`, the new
  `ReviewBeforeSave` setting makes `revise_document` and `update_workbook` preview instead of
  saving. Microsoft 365 Copilot shows their result in the review view with Apply and Discard, and
  only Apply saves, through `apply_reviewed_plan`, if the document is unchanged since the
  preview. The result carries a `review` block with the plan as previewed, its targets bound and
  the document's snapshot added. Off by default; it needs `ReviewApp`, and any other profile stops
  the server at startup. In the library, set `OfficeAgentToolsOptions.ReviewBeforeSave`.
- **The review shows each change in the document, and the person chooses.** For
  `revise_document` the view shows the heading, the paragraph with the old text struck through
  and the new text underlined, the paragraphs around it and the comment; for `update_workbook`,
  each cell in a small grid with its row and column labels, its old and new value and the
  difference. Each change has a Keep switch, its replacement text, comment or value is edited in
  place, and Apply saves only the kept changes ("Apply 2 of 3"). A strip shows where each change
  sits in the document; the changes show as markup, final or original text; the keyboard moves,
  keeps, edits and applies; and after Apply the view lists what was saved and left out. The server validates the chosen plan in full and still saves it
  only if the document is unchanged since the preview, and the view tells the model what was left
  out or edited. The `review` block carries the changes as `items`.
- **A retried Copilot save is not applied twice.** `revise_document` and `update_workbook`
  recognise the same request from the same user on the same source within 15 minutes of a save,
  while the document is still as that save left it, and answer with the first result and
  `alreadySaved: true`. A comment is no longer added twice, and a retried replacement no longer
  reports its text as not found. Several instances share the record through the new
  `RecentSaves:StoreUri`, which the Azure template sets when `maxReplicas` is above 1. In the
  library, `OfficeAgentTools.RecentSaves` takes a shared `IRecentSaveStore`.
- **Excel calculation on the library bridge.** `officeagent-mcp --bridge --contract=0.2` adds a
  `calculate` operation: it applies a plan in memory, updates the saved values of the supported
  formulas and reports each formula's outcome, before a separate `save`. Plain `--bridge` keeps
  the 0.1 contract and its hash. See [library bridge](docs/library-bridge.md).

### Fixed

- **A render no longer fails when LibreOffice deletes a temporary file.** The output-size check
  measured LibreOffice's own temporary files while it ran. When one was deleted at that moment,
  the render threw, and the renderer container exited with code 139. About 1 render in 100
  failed under load, in every release since 1.0.
- **A refused save in the review view no longer says it is saving.** The header kept `Saving…`
  after the document had changed and nothing was saved; it now says `Not saved`.
- **A text that is not found is reported without naming a tool.** The message told Copilot to
  check `inspect_document`, which its profile does not have.
- **The review view keeps its buttons in sight.** It reports its height whenever it changes, so a
  host that narrows the frame no longer cuts off Apply and Discard.
- **`revise_document` can replace a text and comment on it in one change.** A change with both
  `replaceWith` and `comment` was refused with `anchor-not-found`, because the comment looked for
  the new text before it existed. The comment now anchors on the text being replaced.
- **The Azure template's default deployment can save Copilot edits.** It set
  `RequirePlanSnapshot=true` with the Copilot profile, under which `revise_document` and
  `update_workbook` were refused with a message naming `inspect_document`, a tool that profile
  does not have. The template now sets it only with `toolProfile` `Full`, and adds
  `reviewBeforeSave`. Under `RequirePlanSnapshot`, the two tools now say that the server needs
  `ReviewBeforeSave` or the setting off, and save nothing.

## 1.4.1 - 2026-12-15

### Security

- **System.Text.Json 10.0.16 for the netstandard2.0 builds.** `OfficeAgent.AgentFramework` and
  `OfficeAgent.AzureBlob` brought in System.Text.Json 10.0.13 and 10.0.9 through
  Microsoft.Extensions.AI and Azure.Core, both affected by two .NET denial of service
  vulnerabilities, [CVE-2026-128145](https://github.com/advisories/GHSA-jhxf-6qff-p2jg) and
  [CVE-2026-136570](https://github.com/advisories/GHSA-mr7c-36pq-2g89). Both packages now
  reference 10.0.16 directly. On net10.0 the runtime's own copy is used, so the fix there is a
  .NET 10.0.16 runtime.
- **The container runs on .NET 10.0.16.** The 1.4.0 image was built on .NET 10.0.15; the SDK and
  ASP.NET base images are now pinned to their 10.0.16 builds. The standalone executables and the
  `officeagent-engine` wheels of 1.4.0 already bundle the 10.0.16 runtime.

### Fixed

- **A table, picture or text box added to a slide no longer covers the slide's title.**
  `insertTable`, `insertImage` and `insertShape` without `yPx` place the new shape below what
  is already on the slide, but counted only shapes that state their own position. A slide made
  from a layout such as Title Only holds its title with no position of its own, so the slide
  looked empty and a new table landed on the title. Placeholders now count at the position
  they take from the layout or the master, and a text box also goes below tables and charts.
- **SharePoint says what to do when it refuses access.** A 401 now says the sign-in may have
  expired and to sign in again, or, for a connection that signs in as an app, to ask an
  administrator to renew its credentials. A 403 says whether reading or changing the file was
  refused and to ask the site or library owner for access. Thanks to
  [@flaviomartil](https://github.com/flaviomartil) ([#134](https://github.com/ilia-sokolov/OfficeAgent.NET/pull/134)).

## 1.4.0 - 2026-12-09

### Added

- **A library bridge for other languages.** `officeagent-mcp --bridge` runs the engine behind a
  JSON-RPC line protocol on stdin and stdout, with operations shaped for a program rather than a
  model: open, inspect, find, preview, apply and save a document, refresh, compare, template
  batches and merge. Saving refuses a file changed since it was opened (`version-conflict`) and
  an existing destination unless `overwrite` is set, writes through a temporary file, and sends
  a `writing` notification first so a client can tell whether an interrupted save committed. A
  template batch is all or nothing: if any item is invalid, no file is written. The operations
  and their schemas are generated into `docs/library-contract.json`, versioned on its own from
  0.1.0 and checked in CI like the other baselines. See [library bridge](docs/library-bridge.md).
- **A command line.** `officeagent-mcp cli` (and `officeagent` from the Python package) edits local
  files from a terminal, a script or an agent's shell: `inspect`, `find`, `replace`, `comment`,
  `fill`, `apply`, `preview`, `refresh`, `compare`, `create`, `list`, `templates` and `ops`. Writing needs
  `-o` or `--in-place`, `--dry-run` writes nothing, `--json` prints one JSON object, and the exit
  code says what happened: 0 done, 1 refused, 2 usage, 3 unreadable, 4 failed, 5 outcome unknown.
  A template saved under a document extension is saved as a document. See [command line](docs/cli.md).
- **`officeagent-engine` on PyPI.** The self-contained executable moves into its own platform
  wheels. `officeagent-mcp` becomes a pure-Python launcher that pins the same engine version, so
  `pip install officeagent-mcp` and `uvx officeagent-mcp` work as before, and the `officeagent`
  Python library depends on the same engine package.
- **A link to every saved document.** `DocumentReference.WebUrl` and `DocumentListEntry.WebUrl`
  carry the browser link SharePoint reports. Tool results return it as `webUrl` on registered,
  opened, listed and template entries, on a receipt's output document, and as `outputWebUrl`
  beside `outputDocumentId`, so an agent can hand the user a link to the result. Other providers
  leave it null.
- **Teams file links register.** A link copied from a file in Teams is unwrapped to the
  SharePoint address it carries. A Teams link that names no file is refused with a message that
  says which link to paste instead.
- **A SharePoint output folder.** `OutputFolder` on a SharePoint connection
  (`SharePointConnections[n]:OutputFolder` on the server) sends new copies there, named
  `Contract (edited).docx`, then `Contract (edited 2).docx`, rather than `Contract.v2.docx`
  beside the source. A connection without a creation folder creates new documents there too.
- **Saving content you hold as a new document.** `OfficeAgentClient.CreateFromContentAsync`
  stores bytes such as a chat attachment in a connection, with the checks a template gets: size
  limits, no encrypted or macro-enabled files, and a template saved as a document.
- **A Copilot tool profile.** `ToolProfile=Copilot` on the MCP server (`OfficeAgentToolsOptions.Profile`
  in code) publishes ten job-shaped tools for Copilot Studio and Microsoft 365 Copilot:
  `list_documents`, `find_templates`, `read_document`, `revise_document`, `review_document`,
  `update_workbook`, `fill_template`, `build_deck`, `save_attachment` and `list_connections`.
  Their arguments are flat, their descriptions are under 1,000 characters, the instructions are
  under 2 KB, and each result carries a Markdown summary and the document's link. A test checks
  the schemas for `$ref`, `anyOf`, nesting and description length. The full profile is unchanged.
- **Set up for Copilot Studio in one command.** `deploy/azure/setup.ps1` and `setup.sh` create the
  Entra API app (v2 tokens, `access_as_user`, delegated Graph permissions) and the app Copilot
  Studio signs in with, grant admin consent or print the link for an administrator, deploy the
  template with the API secret passed straight in, and print the values for Copilot Studio's MCP
  wizard. `-DryRun` prints every command and changes nothing. See [Azure](deploy/azure/README.md).
- **Azure template parameters for what makers set.** `toolProfile`, `outputFolder` (turns on
  creation), `templatesFolder` (adds a read-only `templates` connection), `allowedExtensions`,
  `extraAudiences` and `graphBaseUrl`, replacing hand-edited environment variables. New outputs
  give the wizard's authorization URL, token URL and scopes.
- **Ready-made agents.** Instructions, tools and starter prompts for a Copilot Studio agent that
  makes documents and decks from templates and one that redlines contracts
  ([agents](deploy/copilot-studio/agents/)), and a Microsoft 365 Copilot agent package covering
  Word, PowerPoint and Excel ([m365](deploy/m365/)).
- **A listing package.** A Microsoft 365 app manifest (schema 1.30) with an agent connector for
  the hosted server, its static tool list, an introduction, and the Agent 365 registration steps
  ([certification](deploy/certification/)). A test keeps the tool list equal to what the server
  publishes, and `scripts/validate_m365_packages.py` checks every package against its schemas.
- **Sign-in and consent failures say so.** Two codes join the catalogue: `sign-in-required` (the
  user's token is missing, expired or needs another step) and `consent-required` (an
  administrator has not granted the app's permission). On-Behalf-Of reports them instead of
  `internal-error`, and a save that fails this way is reported as not written rather than
  `outcome-unknown`. `ProviderErrorCode` gains `SignInRequired` and `ConsentRequired`.
- **No secret with a managed identity.** `OnBehalfOfOptions` and `AppOnlyOptions` take a
  `ClientAssertionProvider` in place of `ClientSecret`, sent as a `client_assertion`. On the MCP
  server, `ManagedIdentityClientId` on a SharePoint connection (a client id or `system`) gets the
  assertion from a managed identity trusted by a federated credential on the app registration;
  `FederatedTokenAudience` changes its audience for a sovereign cloud.
- **More than one server instance.** `StatelessHttp` serves HTTP without MCP sessions, and
  `RegistrationStoreUri` on a SharePoint connection keeps registrations in an Azure Blob Storage
  container every instance shares.
- **Receipts kept outside the chat.** `Receipts:StoreUri` copies every committed receipt to an
  Azure Blob Storage container, one blob each, written once. A failed copy is logged and does not
  undo the save.
- **Connection access by Entra group.** `AccessRules` names the groups or app roles that may read,
  and those that may also write, each connection, checked against the user Container Apps or App
  Service authentication validated (`TrustEasyAuthPrincipal`). Once any rule is set, a connection
  without one is closed.
- **Sensitivity labels on documents made from templates.** `RequireSensitivityLabel` (server) and
  `OfficeAgentTools.RequireSensitivityLabel` refuse a template without a Microsoft Purview label
  with the new code `sensitivity-label-required`. Creating from a template reports the label the
  new document carries as `sensitivityLabel`.
- **A trace span per tool call.** With `APPLICATIONINSIGHTS_CONNECTION_STRING` set, the MCP server
  sends one span per tool call to Azure Monitor: tool, connection id, outcome, error code and the
  signed-in user's object id. No other arguments, and no names, text or content.
- **A Markdown summary in every edit result.** `summary` says what a preview would change, what
  was saved, or why nothing was saved, listing at most 20 changes or problems, ready to show a
  person.
- **Review before it is saved (MCP Apps).** On hosts that support MCP Apps, `preview_plan`'s
  result opens `ui://officeagent/review`, a page listing the changes with Apply and Discard.
  Apply calls the new `apply_reviewed_plan`, which saves only if the document still has the bytes
  the preview read and otherwise refuses with `stale-snapshot`. The tool is marked for the view
  only. `ReviewApp: false` turns it off. In code, `OfficeAgentTools.ApplyReviewedPlan` and
  `SaveDocumentOptions.ExpectedInputSha256` give the same check.
- **Azure template options for an organization.** `credentialType` `ManagedIdentity` (no secret),
  `keyVaultSecretUri`, `maxReplicas` up to 10, `keepReceipts` with a time-based retention policy,
  `applicationInsights`, `infrastructureSubnetId` and `internalOnly`, `accessRules`,
  `requireSensitivityLabel` and `federatedTokenAudience`. The template now creates a user-assigned
  managed identity. The setup scripts take the same choices and add the federated credential.
  New pages: a [security review](deploy/azure/security-review.md), [sizing and cost](deploy/azure/sizing.md)
  and [API Management in front](deploy/azure/apim.md).
- **Checks for the deployment and Microsoft 365 packages in CI.** The build now fails when
  `azuredeploy.json` is not what `main.bicep` builds, when the container image or the Copilot
  Studio connector versions differ from the product version, or when a Microsoft 365 app
  manifest, declarative agent or plugin does not match its schema. [Conformance checks](docs/conformance.md)
  lists every external format and the check that holds it.

### Changed

- **The Azure template publishes the Copilot profile by default.** `toolProfile` defaults to
  `Copilot`, the profile made for Copilot Studio and Microsoft 365 Copilot, which this template
  serves. Deploy with `toolProfile=Full` to keep every tool.
- **Document names and error messages stay out of logs above Debug.** Creating a document logs
  its item id, not its name, at Information, and a plan that stops mid-way logs its error code
  at Warning, with the message, which can quote document text, at Debug.
- **`apiClientSecret` is optional in the Azure template**, since `keyVaultSecretUri` or
  `credentialType` `ManagedIdentity` can take its place.

### Fixed

- **An MCP session's documents are freed when the session ends.** On an HTTP server the session
  connection keeps each session's documents apart, but those of a finished session stayed in
  memory and counted toward `EphemeralMaximumTotalBytes` until the server restarted. They are now
  removed when the client deletes the session or the transport expires it. Over stdio nothing
  changes. `MemoryDocumentProvider.RemovePartition` is the new public member that drops one
  partition.
- **A damaged attribute value is refused the same way in a long-running host.** A workbook or
  deck whose `sheetId`, slide id or shape id is not a number is refused as an unreadable
  package. Once a process had been running for a while, the runtime's optimized code made the
  check that recognises this damage stop at a `System.Xml` frame, and the raw
  `FormatException` reached the caller instead of `OpenXmlPackageRejectedException`. The check
  now looks past `System.Xml` as it already did past the core library.

## 1.3.2 - 2026-11-26

### Fixed

- **A duplicated slide gets its own chart.** `duplicateSlide` related the copy to every part of
  the source slide except its notes, so a copy of a chart slide pointed at the same
  `ppt/charts/chartN.xml`. Desktop PowerPoint refused the deck ("PowerPoint could not open the
  file"), and `setChartData` on one copy changed every slide that shared the chart. The copy now
  gets its own chart part with its own embedded workbook and style and colour parts, under the
  same relationship ids. SmartArt, embedded objects, ActiveX controls, tags and comments are
  copied the same way. Layouts, images and media stay shared, as PowerPoint shares them.
  Comments on the copy name the copy and its new creation id. Video, audio and hyperlink
  relationships, which the copy used to drop, are kept. A template whose chart slide is
  duplicated twice now opens in PowerPoint with three independent charts.
- **A plan sent as an object is read, not refused with an unexplained error.** Agents sometimes
  send `planJson` as the plan object or operations array itself rather than as a string. The
  argument binder threw before the tool ran, and an MCP client saw only "An error occurred
  invoking 'create_document'." Every tool's string parameters now take an object or array as its
  JSON text, so the plan is parsed and validated as usual. A value of the wrong shape gets the
  tool's own diagnostic. The schemas still declare a string.

## 1.3.1 - 2026-11-23

### Security

- **The container image no longer adds a folder connection of its own.** The image's
  `appsettings.json` defined a writable filesystem connection, `documents`, at `./documents`.
  .NET merges configuration lists by position, so a deployment that added only a SharePoint
  connection through the environment, as the Azure template does, also offered that
  container-local folder to every signed-in user. The image now defines no connection; a
  `docker run` that wants a folder sets `OfficeAgent__FileSystemConnections__0__*`, as the
  documentation always showed. To check a running 1.3.0 deployment, call `list_connections`
  ([#84](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/84)).
- **The session connection keeps each MCP session's documents apart over HTTP.** One server
  process serves every caller, and a session connection was one store any caller could reach by
  id. Each document now belongs to the MCP session that imported or created it; another session
  cannot open, export, list or remove it, or tell that its name is taken. Over stdio nothing
  changes. `MemoryDocumentProviderOptions.Partition` is the direct API equivalent, and a host
  that embeds the toolset in its own ASP.NET application registers `AddHttpContextAccessor()`
  ([#85](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/85)).

### Fixed

- **Copilot Studio keeps users signed in.** The OAuth connector definition now requests
  `offline_access`, so Copilot Studio gets a refresh token instead of asking users to sign in
  again every hour ([#86](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/86)).
- **The Copilot Studio wizard guidance names Manual OAuth.** The deployment guide said the
  wizard's dynamic client registration works with an Entra-protected server. Entra has no
  registration endpoint, so the guide now gives the Manual OAuth values
  ([#87](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/87)).
- **`edit_documents` is not offered where it would always be refused.** A server with
  `RequirePlanSnapshot`, as the Azure template sets, refused every `edit_documents` call yet
  still listed the tool. It is now left out there, the server's instructions no longer describe
  it, and the guidance says to edit each document with `edit_document` ([#88](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/88)).
- **The PyPI package names its MCP Registry server,** so the registry can list it beside the
  NuGet tool, the bundles and the image
  ([#89](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/89)).

## 1.3.0 - 2026-11-11

### Added

- **Refresh a report or deck from a workbook.** `refresh_document` updates a Word report or
  PowerPoint deck from an Excel workbook in one call: numbers in the text, tables and charts,
  each through an `xl:` marker naming a workbook range that the document keeps, so the next
  month is the same call. Values take the cell as Excel displays it, number format applied;
  tables are filled cell by cell and grow or shrink by rows; charts take new data and keep their
  colours and layout. A refresh is all or nothing: one unreadable binding writes nothing and is
  named. `OfficeAgentClient.PlanDataRefresh` does the same from C#. See
  [report refresh](docs/report-refresh.md).
- **Three data verbs.** `fillTable` replaces a Word or PowerPoint table's cells and keeps their
  formatting; `setChartData` replaces the data of any PowerPoint chart, including one made in
  PowerPoint, and keeps its type, colours and layout; `bindData` writes the `xl:` marker that
  links a Word text span or table, or a PowerPoint shape, table or chart, to a range.
- **Create a document from a company template.** `create_document` takes `templateSource` and
  `templateConnectionId`, and `OfficeAgentClient.CreateFromTemplateAsync` does the same from C#:
  the new document starts as a copy of the template, the plan is applied, and the template is
  only read. A `.dotx`, `.potx` or `.xltx` becomes a normal `.docx`, `.pptx` or `.xlsx` that
  Office opens as a document; a macro-enabled template is refused with `macro-enabled-document`.
  `discover_template`, `preview_template_batch` and `populate_template_batch` accept `.dotx`
  and `.potx` templates the same way, and refuse an output named in another format with
  `output-format-mismatch`.
- **Replace a picture and keep the template's look.** `replaceImage` puts a new image into an
  existing Word or PowerPoint picture, including a filled picture placeholder, and keeps its
  position, frame, effects, z-order, hyperlink and alt text. `fit` `cover` crops the image to
  fill the frame and `contain` shows all of it inside the frame. An SVG picture's vector image
  is dropped, and the old image is removed only when nothing else uses it. In Word a tracked
  replacement accepts to the new image and rejects to the old one.
- **Cells as Excel shows them.** Excel inspection reports each cell's `formattedValue`, with its
  number format applied, and the workbook's `definedNames`. Inspected nodes report the `name`
  an author gave them: a PowerPoint shape's Selection Pane name or a Word table's alt-text
  title. Number formats are read with the MIT-licensed ExcelNumberFormat package, which
  `OfficeAgent.Excel` now depends on.
- **Find documents and templates.** `list_documents` lists a connection's documents, by folder,
  name, extension and page, without registering anything, and each entry's `source` is what
  `open_document` and `edit_document` accept. `find_templates` searches every connection with a
  template location and ranks the matches by name, then organization, workgroup, personal and
  connection templates; a connection that fails is reported beside the results. Both arrive with
  `AllowRegistration`. The filesystem, session and SharePoint providers list through the new
  `IDocumentListingProvider`; a filesystem listing never follows a link out of its root, and a
  SharePoint listing walks folders through Graph within documented bounds. `list_connections`
  now reports `listable`, `templatesFolder`, `templateLocation` and `readOnly`. See
  [list documents and templates](docs/document-providers.md#list-documents-and-templates).
- **Templates folders and read-only connections.** Filesystem and SharePoint connections take a
  `TemplatesFolder` and a `TemplateLocation` (`Connection`, `Personal`, `Workgroup` or
  `Organization`). Every connection except the session one can be `ReadOnly`: it refuses every
  save and creation with `access-denied` before anything reaches the storage, whatever its
  identity could write, so a shared templates library is never changed through it. Templates go
  on a read-only connection beside a writable one, and `create_document` with
  `templateConnectionId` reads from the first and files on the second. A read-only filesystem
  connection also refuses removing a registration and keeps its registrations in memory; the
  SharePoint, iManage, Google Drive, Box, Azure Blob and Amazon S3 connections keep theirs in the
  host's store as usual. A read-only connection that also names a creation folder is refused at
  construction, and stops the MCP server at startup. See
  [read-only connections](docs/document-providers.md#read-only-connections).
- **Office's own template folders.** With `OfficeTemplates:Enabled`, the MCP server adds the
  personal and workgroup template folders Word, PowerPoint and Excel use, read from the Office
  registry values on Windows or the Office group container on macOS, as read-only connections.
  Missing folders are skipped. Microsoft's online templates and the SharePoint organization
  assets library are not discovered. See
  [Office template locations](docs/mcp-server.md#office-template-locations).

- **Translate a paragraph and keep its formatting.** Inspection now gives each Word or
  PowerPoint paragraph whose words differ in formatting a `markedText`, such as
  `Payment is due within <1>30 days</1> of invoice.`, and `changeText` takes the rewrite as
  `withMarked`: each tagged phrase keeps its bold, italic, colour or link formatting wherever the
  translation puts it, and untagged text takes the paragraph's usual formatting. `expect` must
  be the whole paragraph. Under `Tracked` the rewrite is one deletion and one insertion. A Word
  paragraph whose text crosses a hyperlink, content control or pending revision is refused, as
  `changeText` already refused spans that cross one, and so is a paragraph holding a tab, line
  break, field, note reference or picture, which a rewrite would drop or move. See
  [translation and bulk edits](docs/translation-and-bulk-edits.md#translate-a-document).
- **One plan across many documents.** `edit_documents` applies a plan to up to 100 documents
  named by source. Each is edited and saved on its own, so one failure leaves the others saved,
  and each returns its own `edit_document` result and receipt under a summary of committed,
  unchanged and failed documents. `preview: true` checks every document and writes nothing. It
  is published with the other source-addressed tools under `AllowRegistration`, is marked
  destructive, and is refused on a server with `RequirePlanSnapshot`. See
  [edit many documents at once](docs/translation-and-bulk-edits.md#edit-many-documents-at-once).
- **Listing in every cloud connection.** The Google Drive, Box, Azure Blob, Amazon S3 and
  iManage providers implement `IDocumentListingProvider` with each service's own listing call.
  Azure Blob and S3 list under the prefix; the others list under the creation folder. Pages are
  bounded, continuation tokens are encrypted and bound to their query, and every entry's source
  registers as it is. Macro-enabled files and extensions outside `AllowedExtensions` are never
  listed. See [listing the cloud connections](docs/document-providers.md#listing-the-cloud-connections).
- **Templates folders for cloud connections.** `TemplatesFolder` and `TemplateLocation` on the
  same five providers, and the `TemplatesFolder` and `TemplateLocation` keys of their MCP
  connection lists, name a templates folder that `IConnectionTemplateSource` reports and a
  templates listing reads. A malformed folder, or a location without a folder, stops the server
  at startup.
- **Every match, or the exact one.** A `find` target in `edit_document`, `edit_documents` and
  `edit_document_content` takes `"match": "all"`, which repeats the operation for every
  occurrence, in headers, footers and notes too, and skips it where there is none, plus
  `"caseSensitive": true` and `"wholeWord": true`. A plan whose every `"match": "all"` target
  matched nothing is refused with `anchor-not-found` and saves nothing.
- **Redlines that mark only the changed words.** A tracked `changeText` takes
  `"granularity": "Minimal"`, which keeps the words `expect` and `with` share at the start and
  end and marks only the rest. "thirty days" to "forty-five days" marks ~~thirty~~ forty-five,
  and "the cap" to "125% of the cap" is a pure insertion. Words are separated by whitespace and
  compared exactly. When the words to delete carry different formatting, the edit marks the
  whole span as before and its change carries a new `warning`. The preview's `before` and
  `after` show what is marked. `Span`, today's behaviour, stays the default in 1.x and `Minimal`
  becomes it in 2.0. `DefaultChangeGranularity` sets it per connection, beside
  `DefaultChangeMode`, in .NET and in the MCP server's settings. See
  [mark only the words that change](docs/document-plans.md#mark-only-the-words-that-change)
  ([#28](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/28)).

- **Every MCP tool says what it does to your files.** Each tool now carries MCP annotations: a
  title clients display, and explicit read-only, destructive, idempotent and open-world hints.
  Clients use them to tell tools that only read from tools that write, and some approve
  read-only tools without asking. `apply_plan`, `edit_document`, `edit_documents` and
  `refresh_document` are the only destructive tools, because they save over a document in place;
  the tools that create documents refuse to overwrite one, and `remove_document` never deletes a
  file. No tool is open-world. The annotations are recorded in the
  [wire contract](docs/wire-contract.md#tools).
- **A privacy policy.** [PRIVACY.md](PRIVACY.md) states what OfficeAgent does with documents
  and data: it collects nothing, contacts no third party except the storage service of a
  connection a host configures (Microsoft Graph for SharePoint, iManage Work, Google Drive, Box,
  Azure Blob Storage or Amazon S3), and stores only the id index in a connection's folder. The
  README has a summary, and the Claude Desktop bundles link the policy from their manifests.
- **Install from PyPI with no .NET.** `uvx officeagent-mcp --stdio` runs the MCP server, and
  `pip install officeagent-mcp` installs it as a command. Each platform wheel carries the
  release's self-contained executable, taken from the attested release archive rather than
  rebuilt, for Windows, macOS 15 or later and glibc Linux on x64 and Arm64. On Windows the
  launcher ends the server when it ends, even if a client kills it without closing the
  connection. Installed this way, the executable carries no download mark, so SmartScreen and
  Gatekeeper do not prompt; Windows 11's Smart App Control can still block it where it is turned
  on. See [the MCP server guide](docs/mcp-server.md#install-and-run).
- **A Claude plugin.** `plugins/officeagent` packages the MCP server together with the
  `word-document-review` and `officeagent-integration` skills. The server starts with
  `uv run --locked` from a lock file that takes the release's `officeagent-mcp` wheels from PyPI
  by hash. It reaches only the project folder; creating documents and calculating formulas stay
  off until the user turns them on. It passes `claude plugin validate` and is installed from
  this repository; it is not listed in Claude's plugin directory. See
  [the MCP server guide](docs/mcp-server.md#claude-code-plugin).
- **Slides on a template's own layouts.** `insertSlide` now takes the name of any layout the deck
  defines, as PowerPoint shows it, such as `"layout": "Two Column With Logo"`, besides the five
  built-in names. A slide on a named layout gets every placeholder the layout has, under the
  layout's own shape names, as PowerPoint's New Slide makes it, so the ones the title and body do
  not fill can be filled next. Inspection lists the deck's `layouts`, each with its master and
  its placeholders. A name two masters share is refused until written as `master/layout`, and
  an unknown name is refused with the deck's own layout names. See
  [PowerPoint support](docs/powerpoint.md#generating-a-deck).
- **Word styles by the name Word shows.** `styleId` on `insert`, `format` and notes, and
  `defineStyle`'s `basedOn` and `next`, take the name in Word's style gallery, such as
  `"Heading 2"` or a template's `"Body Text Blue"`, as well as the style id. See
  [document plans](docs/document-plans.md#styles-by-name).
- **Listed as an MCP server on NuGet.** `OfficeAgent.Mcp` now carries the `McpServer` package
  type and an embedded `.mcp/server.json`, so NuGet.org lists it among MCP servers and can give
  clients a ready-made configuration.
- **`llms.txt`.** A short guide for agents at the repository root says what OfficeAgent is good
  and poor at, and links the documentation as plain Markdown.
- **Sensitivity labels are reported and kept.** Inspection lists a document's Microsoft Purview
  label as a `sensitivityLabel` node, with its id, its name when recorded, and how it was
  applied, from the `MSIP_Label_*` properties or `docMetadata/LabelInfo.xml`. No operation can
  change a label, and saving keeps it. See
  [sensitivity labels](docs/document-providers.md#sensitivity-labels-and-protected-files).
- **Encrypted files are named as encrypted.** A file protected by a sensitivity label or a
  password is refused with the new `encrypted-document` code when it is opened, in every format,
  instead of being reported as a corrupt package. `EncryptedDocumentException` is the direct API
  equivalent. OfficeAgent does not decrypt.
- **Hosted edits name the signed-in user.** On an `onBehalfOf` connection, receipts now carry
  the user as `actor`, taken from the token Entra accepted in the exchange. With
  `RevisionAuthorFromActor` on, tracked changes and comments carry that user's display name and
  the plan's author stays on the receipt. It is off by default, because `OfficeAgent` is the
  documented default author in 1.x. `ApplyOptions.RevisionAuthor`, `OfficeAgentClientOptions` and
  `OnBehalfOfActorProvider` are the direct API equivalents. See
  [identity](docs/deployment.md#authentication--identity).
- **Deploy to Azure, and a Copilot Studio connector.** `deploy/azure` is a repeatable Container
  Apps deployment with Entra authentication in front of the server, a persistent registration
  index, and the settings Copilot Studio needs. `deploy/copilot-studio` holds connector
  definitions for OAuth and API-key setups, with import steps. See
  [Azure](deploy/azure/README.md) and [the connector](deploy/copilot-studio/README.md).
- **Client recipes for Google ADK, Microsoft Foundry and ChatGPT.** Deployment and client setup
  now covers an ADK agent over stdio or HTTP, a Foundry agent's MCP tool in the portal and the
  Python SDK, and a ChatGPT custom MCP server, with the authentication each one supports. See
  [deployment and client setup](docs/deployment.md#b3-connect-each-client-to-the-hosted-url).
- **Samples for Python, Semantic Kernel and Microsoft 365 Copilot.**
  [python-openai-agents](samples/python-openai-agents/) and
  [python-langgraph](samples/python-langgraph/) edit the sample contract through the MCP server
  over stdio and leave a tracked change. They pass the server's own instructions to the model
  and print each tool call and the change report.
  [SemanticKernelWordEdit](samples/SemanticKernelWordEdit/) adds the tools to a kernel as a
  plugin and is built in CI. [M365ContractReviewer](samples/M365ContractReviewer/) is a Microsoft
  365 Copilot declarative agent whose action is a hosted server; it proposes redlines as tracked
  changes and comments on clauses that need a human decision.
- **Formula calculation in the session connection.** `EphemeralCalculateFormulas` and
  `EphemeralRejectFormulaErrors` turn calculation on for the MCP server's in-memory session
  connection, including the one it starts with when nothing is configured, as the folder and
  SharePoint connection settings already do. Both default to off.
- **Large files save to SharePoint.** A save of 4 MiB or more now goes through a Graph upload
  session in chunks, so SharePoint no longer stops at the 250 MB limit of a single request;
  `MaximumBytes` is the limit. A failed chunk is retried from where Graph says to resume. A save
  that fails before its last chunk stored nothing and is `write-rejected`; a lost reply or server
  error on the last chunk is `outcome-unknown`, and a conflict Graph states there is reported as
  that conflict. `Replace` still sends `If-Match`, and new names still use
  `conflictBehavior=fail`. `UploadSessionThresholdBytes` and `UploadSessionChunkBytes` set the
  threshold and the chunk size. See [document providers](docs/document-providers.md#the-sharepoint-provider).
- **An iManage Work provider.** The new `OfficeAgent.IManage` package reads and saves Word,
  PowerPoint and Excel files in iManage Work, over the Work REST API v2 with no iManage SDK. A
  document is registered by its id, such as `ACTIVE!12345.1`, or by an iManage Work link, and a
  registration follows the document's latest version. No save overwrites: `Replace` and
  `NewVersion` add an iManage version, and `NewDocument` and creation file a new document in a
  configured folder. Every save checks the version that was opened and locks the document while
  it uploads. A document someone has checked out is refused with what to do. Tokens come from
  `IManageOAuthTokenProvider` or your own `IIManageAccessTokenProvider`. The MCP server configures
  it with `OfficeAgent__IManageConnections__N__*`. [PRIVACY.md](PRIVACY.md) now names the iManage
  server as the one other service a host can configure. See
  [the iManage Work provider](docs/document-providers.md#the-imanage-work-provider).
- **Google Drive provider.** The new `OfficeAgent.GoogleDrive` package opens and saves Word,
  PowerPoint and Excel files in My Drive and shared drives through the Drive API, with no Google
  library. Register a file by its id or its Drive URL. Native Google Docs, Sheets and Slides are
  refused, never converted, because converting loses comments and suggested edits. Drive has no
  server-side check on a content update, so `Replace` compares the head revision just before it
  uploads; a write in between is kept in the file's version history. A service account
  authenticates with its key file, as itself or through domain-wide delegation. The MCP server
  configures it with `OfficeAgent__GoogleDriveConnections__N__*`. See
  [the Google Drive provider](docs/document-providers.md#the-google-drive-provider).
  ([#53](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/53))
- **Box provider.** The new `OfficeAgent.Box` package opens and saves Office files in Box, with
  no Box SDK. Register a file by its id or its Box URL. `Replace` uploads a new version with
  `If-Match` on the opened ETag, so Box refuses it if the file changed and keeps the old version
  in its history. New documents never take an existing name. A locked file and a Box Shield
  block each say what happened. The app authenticates with the client credentials grant, as its
  service account or as a user. The MCP server configures it with
  `OfficeAgent__BoxConnections__N__*`. See [the Box provider](docs/document-providers.md#the-box-provider).
  ([#56](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/56))
- **Azure Blob Storage provider.** The new `OfficeAgent.AzureBlob` package keeps documents in
  one blob container, under an optional prefix. Register a blob by its name relative to the
  prefix; a name that leaves it is refused with `AccessDenied`. `Replace` sends `If-Match` with
  the blob's ETag, and a new version, a renamed copy or a created document is written with
  `If-None-Match: *`, so nothing is overwritten. It signs in with `DefaultAzureCredential`, or a
  connection string from a secret store. The MCP server configures it with
  `OfficeAgent__AzureBlobConnections__N__*`. See
  [document providers](docs/document-providers.md#the-azure-blob-storage-provider).
- **Amazon S3 provider.** The new `OfficeAgent.AmazonS3` package does the same for one S3
  bucket and an optional key prefix, with S3 conditional writes: `If-Match` on `Replace`,
  `If-None-Match: *` on everything new. With bucket versioning on, a reference's version is the
  S3 version id. Credentials come from the AWS SDK's default chain. MinIO and Cloudflare R2
  support the same conditional writes. See
  [document providers](docs/document-providers.md#the-amazon-s3-provider). The MCP server
  configures it with `OfficeAgent__AmazonS3Connections__N__*`.
- **Every storage provider in the MCP server.** iManage, Google Drive, Box, Azure Blob and Amazon
  S3 connections are configured like SharePoint ones, with the same size, extension, change mode,
  granularity, calculation and registration-index settings. `list_connections` now also reports
  each connection's allowed extensions, default change mode and granularity, and whether it
  calculates formulas. `register_document` and `open_document` describe only the sources of the
  providers that are configured. `create_document` is offered for iManage, Drive and Box only
  where `CreationFolderId` is set. A missing or malformed setting stops the server at startup and
  names the environment variable to set; no message, tool result or descriptor carries a secret.
  See [MCP server settings](docs/mcp-server.md#settings).
- **Default change granularity on every provider.** The iManage, Google Drive, Box, Azure Blob and
  Amazon S3 providers take `DefaultChangeGranularity`, as the filesystem and SharePoint providers
  do, through `IConnectionGranularityDefaults`. See
  [default change granularity](docs/document-providers.md#default-change-granularity).
- **A fuzz target for document ingestion.** `tests/OfficeAgent.Fuzz` feeds arbitrary bytes to
  inspection with SharpFuzz and libFuzzer, starting from the repository's own fixtures. An input
  must produce a result or a documented refusal; any other exception, a hang or runaway memory is
  a finding. It runs locally from its README. See
  [ingestion limits](docs/ingestion-limits.md#how-the-limits-are-tested)
  ([#41](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/41)).

### Changed

- **.NET 10 replaces .NET 8.** Microsoft support for .NET 8 ended on 2026-11-10, so every package
  that targeted `net8.0` now targets `net10.0`, and the libraries keep `netstandard2.0`. A .NET 10
  application sees no difference, and both library targets expose the same public API. A .NET 8
  application still builds against the `netstandard2.0` assets, untested, but
  `OfficeAgent.Rendering` and the `OfficeAgent.Mcp` tool now need .NET 10. The SharePoint, iManage,
  Google Drive and Box packages no longer reference `System.Net.Http` 4.3.4, because
  `netstandard2.0` provides `HttpClient`. Contributors need only the .NET 10 SDK. The container
  image, the standalone downloads and the PyPI wheels ship .NET 10.0.15, the November 2026
  security release. See
  [platforms](docs/compatibility.md#platforms).
- **Agents start from the organization's template.** The creation guidance tells an agent to call
  `find_templates` before creating a document and to create from the best match, preferring
  organization, then workgroup, then personal templates. For a deck it reuses the template's own
  slides: it duplicates the example that fits and changes its text, tables, charts and pictures in
  place, then removes the examples it did not use. The registration guidance adds `list_documents`
  for a document the user describes rather than names.

- **Rows `insertTableRows` adds keep the template row's text formatting.** A new row copies
  the last row and now writes each value with that cell's first run formatting, instead of an
  unformatted run. Bookmarks, comment ranges and comment references are no longer copied
  into new rows, where they duplicated ids that must be unique.
- **`fill` on a slide writes its run before `a:endParaRPr`.** It used to append the run after
  it, which the schema does not allow. An empty value now leaves the shape with no run rather
  than an empty one.
- **A Word style the document does not define is refused.** A paragraph or table style that
  neither the document nor the plan defines used to be written anyway, and Word showed the
  paragraph as Normal without a word; the plan is now refused with the document's own styles
  of that type. Normal, Heading 1 to 3, List Paragraph and Table Grid are the exception: when
  a document lacks one, its standard definition is added, as Word does. Plans produced by
  document comparison keep their styles as before.
- **`server.json` passes `--stdio` to the NuGet package.** A client that built its configuration
  from the MCP Registry entry started the server over HTTP and never connected.
- **A new slide's title or body must have somewhere to go.** `insertSlide` used to drop a title
  the chosen layout had no title placeholder for, or a body it had no text placeholder for; it
  now refuses the operation and says which. Body text no longer goes into a picture, chart,
  table, footer or date placeholder.
- **A file locked in SharePoint says so.** A save refused because the file is checked out or
  open for exclusive editing keeps the `write-rejected` code, and its message now names the lock
  and the two ways forward.
- **Find results on a deck say where they are.** `find_in_document` reports `slide` or `notes` as
  each hit's `location`, as it already did for Word.
- **Ambiguous `find` targets name each candidate's location,** such as `match 0 (body):`, so an
  agent can tell a header from the body before choosing `match`.
- **A `find` target's `match` must be an index or `"all"`.** Any other string is refused with
  `invalid-argument` instead of being ignored.
- **The contract baselines grow by addition for change granularity.** The regenerated
  [C# API reference](docs/csharp-api.md) and [wire contract](docs/wire-contract.md) add the
  `ChangeGranularity` enum, `ChangeTextOp.Granularity`, `ProposedChange.Warning`,
  `IConnectionGranularityDefaults`, `DefaultChangeGranularity` on the filesystem, SharePoint and
  session-memory options and providers and on both MCP connection settings,
  `DefaultChangeGranularityFor` on `OfficeAgentClient` and `DocumentProviderRegistry`, a `warning`
  in every tool result's changes, and new text in `SystemPromptGuidance` and `PlanOperations`.
  Every default keeps the 1.2 behaviour, as decided in
  [#28](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/28) and
  [discussion #38](https://github.com/ilia-sokolov/OfficeAgent.NET/discussions/38).

### Fixed

- **Damaged packages the fuzz target found are refused as `malformed-package`.** A relationship
  id with no target, a relationship target that is not a valid part name, a part reached under
  two spellings, an unreadable core properties part, an attribute that does not parse as its
  type (such as a `sheetId` of `A`), and an empty main or slide part reached the caller as a raw
  `ArgumentException`, `FormatException` or `InvalidOperationException`. They now get the same
  refusal as any other damaged package, from every entry point. None could read or write outside
  the document.

## 1.2.0 - 2026-10-14

### Added

- **The MCP server runs without .NET installed.** Each release now attaches the server as one
  self-contained executable for Windows, macOS and Linux on x64 and Arm64
  (`officeagent-mcp-<runtime>.zip` or `.tar.gz`), and as an MCPB bundle for Claude Desktop on
  Windows and macOS (`officeagent-mcp-<runtime>.mcpb`). The bundle asks for a documents folder and
  edits `.docx`, `.pptx` and `.xlsx` files in it. Creating new documents and calculating
  workbook formulas each stay off until the user turns them on. Every archive and bundle is in `SHA256SUMS`, carries a build provenance
  attestation, and has a CycloneDX SBOM read from the executable itself, which names the .NET
  runtime it contains. The executables carry no publisher signature; see
  [standalone downloads](docs/mcp-server.md#standalone-downloads) for Gatekeeper and SmartScreen,
  and for how .NET runtime updates reach them.
- **Core properties for decks and workbooks.** `setProperty` on `core/title`, `core/creator`,
  `core/subject` and the other core properties now works on `.pptx` and `.xlsx` as it does on
  `.docx`, and inspection lists them as `docProperty` nodes. Search indexes, SharePoint columns
  and Office's title bar show these values. `field` and `settings/*` targets stay Word only
  ([#30](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/30)).
- **The Word compatibility mode.** `setProperty` on `settings/compatibilityMode` reads and sets
  the mode Word lays a document out in (`11`, `12`, `14` or `15`), creating the setting when the
  document has none. A document without it opens in Word in Compatibility Mode. Inspection
  reports the current value ([#44](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/44)).
- **`FindHit.ParaId`.** The paragraph id of a text hit, or `null` for a cell, shape or node hit,
  so C# callers no longer pattern-match the anchor to get it. Tool responses already carried
  `paraId` and are unchanged ([#26](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/26)).
- **How to delete text is documented.** `changeText` with an empty `with` is the supported way
  to delete a span, now with a recipe in the plan reference and a line in the agent prompt
  guidance ([#27](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/27)).
- **Formula calculation, in a new optional package.** `OfficeAgent.Excel.Calculation` calculates
  the formulas of an edited workbook and writes the results as cached values. Readers that do
  not calculate, such as previewers, data pipelines and `inspect_document`, then see values
  instead of empty cells. It calculates only an allowlist of functions, each checked against a
  known value. Volatile functions, structured and external references, array formulas, any
  other function, and everything that depends on them are reported as not calculated, with the
  reason. Turn it on with `AddExcelFormulaCalculation()` and `ApplyOptions.CalculateFormulas`,
  or per connection; the MCP server includes it, off by default. Only cached values change,
  and Excel still recalculates on open. `describe_capabilities` reports the engine and its
  functions ([#47](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/47),
  [#48](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/48)).
- **Formula errors in the change report.** With calculation on, `ChangeReport.Calculation`
  lists formulas that now evaluate to an error the input did not have, such as `#DIV/0!` or
  `#REF!`. Tool results carry it as `calculation`. `RejectFormulaErrors` refuses such a plan,
  or one that creates a circular reference, with the new `formula-error` code, and writes
  nothing ([#49](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/49)).
- **Hyperlinks on existing text.** The `link` verb turns a span of Word text into an `http`,
  `https` or `mailto` hyperlink without changing the text or its formatting
  ([#42](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/42)).
- **Merging table cells.** `mergeTableCells` merges a Word table cell with the cells to its
  right into one cell spanning `columnSpan` grid columns, keeping their content. Merges that
  would split an existing span, or that touch a vertical merge, are refused
  ([#43](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/43)).
- **Continuing an existing list.** `format` with `numberingId` attaches a paragraph to a list
  the document already defines, so a clause added to a template continues its numbering.
  Inspection lists each list as a `list` node with its levels
  ([#45](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/45)).

### Changed

- **The MCP server also targets `net10.0`.** `OfficeAgent.Mcp` now targets `net8.0` and
  `net10.0`, so the tool runs its `net10.0` build where .NET 10 is installed and keeps running on
  .NET 8 elsewhere. The container image and the standalone downloads run the `net10.0` build on
  the .NET 10 runtime. This release ships on .NET 10.0.13, the October 2026 security release,
  which fixes remote code execution and privilege escalation issues in ASP.NET Core and the
  runtime; the container image pins the patched base images and the standalone downloads bundle
  that runtime.

- **Built with the .NET 10 SDK.** .NET 8 support ends on 2026-11-10, so `global.json` now pins
  the .NET 10 SDK, for CI and for the container image's build stage. The packages still target
  `netstandard2.0` and `net8.0`, and nothing in the public API, the wire contract or document
  output changes. Contributors need the .NET 10 SDK, plus the .NET 8 runtime for the `net8.0`
  test projects.
- **The renderer reference image runs on .NET 10.** Its worker is now published self-contained
  for `linux-x64`, carrying its own .NET 10 runtime, on a digest-pinned `debian:bookworm-slim`
  base. Microsoft publishes no .NET 10 image on Debian 12, and the image's LibreOffice and
  Poppler pins are Debian 12 builds, so those pins, the hardening and the reference tests are
  unchanged. Rebuild the image to pick this up, and rebuild it with a current .NET 10 SDK to pick
  up .NET runtime security fixes; see [the renderer reference](deploy/renderer/README.md).

- **The libraries build without warnings, and a new warning fails the build.** Every public
  member now has XML documentation, and the nullable-reference warnings are fixed. A package whose
  slide, worksheet, workbook or main document part has no root element now fails with an
  `InvalidOperationException` naming the part, instead of a `NullReferenceException` later on.
  The public API and wire contract are unchanged.

### Fixed

- **Newer Excel functions written by `setCell` no longer show `#NAME?`.** A workbook stores a
  function added after Excel 2007 with a prefix (`_xlfn.STDEV.S`, `_xlfn._xlws.FILTER`). `setCell`
  wrote the formula as given, so Excel read all 160 such functions, `STDEV.S`, `TEXTJOIN`,
  `XLOOKUP` and `IFS` among them, as unknown names. `setCell` now adds the prefix Excel 16 writes
  for each of them.
  Formulas that already carry it, string literals, and older functions are unchanged. The native
  Office check for formula calculation found this.
- **The native Office record's corrupt-file controls are now actually opened.** The harness
  looked each control up by its base name, which all three share (`control-corrupt.docx`,
  `.pptx`, `.xlsx`), so every control worker failed before opening its file. That failure was
  counted as Office refusing the file. The v1.0.0 record therefore claimed "3 of 3 corrupt controls
  caught" without Office having opened any of them. Controls are now looked up by full name. A
  worker that fails without a result no longer counts as a catch, and the record check rejects
  such a result. In the new record, Word, PowerPoint and Excel each opened and refused their
  control. The 73 operation cases were never affected.
- **A tracked deletion is one revision.** `changeText` with an empty `with` under `Tracked`
  wrote the expected `w:del` and, beside it, an empty `w:ins` by the same author. Word's
  Review pane counted two changes for one deletion, and stepping through them landed on an
  insertion with no text. A tracked deletion now writes only the `w:del`. The `Direct` path
  no longer leaves an empty run behind where the text was. Replacements with text are
  unchanged ([#18](https://github.com/ilia-sokolov/OfficeAgent.NET/issues/18)).
- **Resolving a tracked move removes its range markers.** Accepting or rejecting a move removed
  or unwrapped the moved text but left the `w:moveFromRangeStart`/`End` and
  `w:moveToRangeStart`/`End` markers that bracketed it, so the output still named a move that no
  longer existed. A range is now removed once nothing in it is still a pending move; resolving
  only one half of a move keeps the other half and its range. Found by running the
  [docx-platform-tests](https://github.com/open-agreements/docx-platform-tests) conformance
  suite.
- **A render that times out during container start-up no longer leaves a container behind.** The
  renderer reference stopped a timed-out render with `docker kill`, which refuses a container that
  was created but never started, so `--rm` never removed it. It now removes the container with
  `docker rm -f`, once at the deadline and again after the client process has exited.

## 1.1.0 - 2026-09-30

### Added

- **Relaxed tool schemas for clients that ask the user for required inputs.**
  `OfficeAgentToolsOptions.StrictToolSchemas` and the MCP setting
  `OfficeAgent__StrictToolSchemas` default to `true`, which keeps every parameter required, as
  OpenAI strict function calling needs. Microsoft Copilot Studio asks its user for every required
  input the model leaves out and cannot send an empty string, so it asked for a `newName` before
  every in-place `apply_plan` and never completed one. With `false`, parameters that have a
  default are optional and a call that omits one gets the default; nothing else in the schemas
  changes. See [the MCP server settings](docs/mcp-server.md#settings).

- **A host can require every plan to carry its snapshot.** `OfficeAgentTools.RequirePlanSnapshot`
  and the MCP setting `OfficeAgent__RequirePlanSnapshot` (default `false`) make `preview_plan`,
  `apply_plan` and `edit_document` refuse a plan without a non-empty `snapshot.eTag`, with the
  new code `snapshot-required` (`ToolErrorCodes.SnapshotRequired`), before the document is read.
  A plan bound to its snapshot is refused as `stale-snapshot` once it has been applied, so a
  retried call cannot apply it twice; the setting makes that hold even when the model forgets to
  copy the snapshot. `OfficeAgentTools.SnapshotRequiredPromptGuidance` tells the agent, and the
  MCP server adds it to its instructions when the setting is on.

### Changed

- **An argument refused by storage is named.** A `newName` sent with `saveMode` `Replace` is now
  refused by the tool layer with a message naming `newName`, before storage is touched; it used
  to reach the provider and come back as "The document provider rejected an argument." Other
  provider `invalid-argument` refusals keep withholding the provider's own message and now add
  the call's arguments that reached storage, for example "Check connectionId, documentId,
  newName, or a document the plan references." A blank `newName` with `Replace` means no name.

- **The contract baselines grow only by addition.** The regenerated
  [C# API reference](docs/csharp-api.md) and [wire contract](docs/wire-contract.md) add two
  members (`OfficeAgentToolsOptions.StrictToolSchemas`, `OfficeAgentTools.RequirePlanSnapshot`),
  two constants (`ToolErrorCodes.SnapshotRequired`,
  `OfficeAgentTools.SnapshotRequiredPromptGuidance`), two configuration keys, one default, and
  three response states (`snapshot required` for `preview_plan`, `apply_plan` and
  `edit_document`). The text of `SystemPromptGuidance` changes as described under Fixed. Every
  default keeps 1.0 behaviour, so this is a minor release under the
  [compatibility policy](docs/compatibility.md).

### Fixed

- **The snapshot guidance covers Excel.** `SystemPromptGuidance` and the `preview_plan`
  description said the snapshot detects drift only in Word and PowerPoint XML. They now include
  Excel workbook, worksheet, table and note XML, as the Excel format has covered since 0.9.

## 1.0.0 - 2026-09-23

### Breaking changes and migration

- **Every tool response uses camelCase property names.** Before 1.0, casing depended on how a
  payload was built: `describe_capabilities` was PascalCase, and `inspect_document` mixed both.
  Requests are unaffected, since they have always been read case-insensitively. Migration: read
  camelCase, or match names case-insensitively. A host that deserialises responses into the
  library's own types should use `JsonSerializerDefaults.Web`. See
  [upgrading to 1.0](docs/upgrading-to-1.0.md).

- **Engine seams are marked `[Experimental("OFFICEAGENT001")]` and are outside the 1.x
  promise.** Twenty-five public types that exist to build format modules and operation
  handlers, including `IFormatModule`, `IOperationHandler` and `IDocumentService`, now produce
  error `OFFICEAGENT001` where your code names them. Hosting the engine never needs them.
  Migration: if you build a custom module, suppress `OFFICEAGENT001` and expect these types to
  change in minor releases. See [compatibility](docs/compatibility.md#engine-extensibility).

- **Cell and shape change targets use their plan discriminator.** A change or error target for
  an Excel cell or a PowerPoint shape was `{kind: "CellAnchor", id}`: a C# class name without
  the sheet, cell or slide. It is now `{kind: "cell", sheetId, address}` or
  `{kind: "shape", slideId, shapeId}`, like every other target. Migration: match `kind` against
  the plan's `$anchor` values. See [upgrading to 1.0](docs/upgrading-to-1.0.md).

- **A failed save reports what happened to storage.** A refusal, an accepted write whose
  registration failed, and a write whose outcome is unknown are now distinct. They carry the new
  codes `WriteRejected`, `RegistrationFailed` and `OutcomeUnknown`. The two uncertain outcomes
  raise `DocumentWriteOutcomeUnknownException` and `DocumentRegistrationFailedException`, both
  `DocumentWriteRecoveryException`s carrying the output's name and SHA-256. Previously they all
  surfaced as `IO`. Tool responses gain `writeOutcome` and, when uncertain, a `possibleOutput`
  locator.
  A cancellation after a write began is reported as `outcome-unknown`, never as nothing written.
  A taken output name is `AlreadyExists` rather than `IO`. Migration: see
  [upgrading to 1.0](docs/upgrading-to-1.0.md) and the [recovery guide](docs/recovery.md).

- **`SpreadsheetPartUtility` is internal.** It was public only so the Excel and PowerPoint
  assemblies could share it, it was hidden from IntelliSense, and its documentation called it
  infrastructure. Migration: none supported. It was never part of the documented surface.

### Added

- A [compatibility policy](docs/compatibility.md) covering versioning, unknown fields, nulls,
  defaults, deprecation and what is excluded from the 1.x promise.
- Public catalogues for every stable code: `ToolErrorCodes`, `TemplateDiagnosticCodes`,
  `ComparisonDiagnosticCodes`, `AssemblyDiagnosticCodes` and `RenderFailureCodes`, beside
  `ValidationErrorCodes`. Values are unchanged from 0.9.
- A [wire contract](docs/wire-contract.md) baseline, gated in CI beside the C# API reference.
  It records plan operations, anchors, the input schemas of all 22 tools, configuration keys, the
  default of every member a caller constructs, and responses in three layers: schemas derived
  from the 7 typed results, every anchor summary and receipt state, and 69 named response states
  including failures, cancellation, uncertain writes and partial batches. The gate also checks
  that the netstandard2.0 build exposes exactly the net8.0 surface.
- A tested [sandboxed renderer reference](deploy/renderer/README.md): a pinned LibreOffice and
  Poppler image and a host-side `IDocumentRenderer` that runs each render in a fresh container
  with no network, a read-only root, no capabilities, and memory, process and scratch limits.
  Each boundary is proved by an automated test in a dedicated CI job.
- `ToolErrorCodes.Cancelled`. The `cancelled` code every tool already emitted was the only one
  missing from the catalogues.
- A [maintenance and continuity](docs/maintenance.md) guide, a prerequisites section in the
  [release runbook](docs/releasing.md#prerequisites), and a stated runtime policy: OfficeAgent
  supports the .NET versions Microsoft supports and CI executes. .NET 8 support ends on
  2026-11-10; a .NET 10 application consumes the `net8.0` assets unchanged.
- A CI leg that runs the test suite and the packaged smoke on the .NET 10 runtime, and fails if
  the suite did not actually run on .NET 10.
- A [native Office compatibility](docs/native-compatibility.md) matrix. Every advertised
  operation, plus template population, comparison and assembly, is opened in desktop Word,
  PowerPoint and Excel, and what Office reports is checked. That includes accept and reject in
  Word, chart data editing in PowerPoint and recalculation in Excel. Corrupt controls prove the
  harness notices a refused file, and the known unsupported cases are listed.

### Changed

- The MCP server container image runs on the .NET 10 runtime instead of .NET 8, whose support ends
  on 2026-11-10. The server still targets `net8.0` and rolls forward. The tools it lists and their
  schemas are identical on both runtimes.
- Security fixes cover the latest published minor version only, which from 1.0 is the latest 1.x
  minor; every 0.x version becomes unsupported when 1.0.0 is published. The security response
  targets are unchanged and now name their owner. See [SECURITY.md](SECURITY.md).

### Fixed

- A package whose relationship points at a part missing from the archive is refused with
  `malformed-package` on every entry point. The SDK reported it as a bare
  `InvalidOperationException`, which reached callers. One flipped byte in an entry name produces
  this shape; the .NET 10 runtime compresses the test fixture differently, which is how its
  malformed-seed corpus found it.
- Documents OfficeAgent creates can be merged. The blank Word document's heading styles carry
  an outline level, as do styles written by `defineStyle` and `format`, and merge refused
  `w:outlineLvl` as unsupported content, so two documents `create_document` had just produced
  failed `preview_document_merge` with `unsupported-merge-content`.
- The ingestion-limits guide no longer shows an internal constructor that no host could call.
- Removing an unknown id from a memory or session connection fails with `not-found`, as every
  other provider already did, instead of reporting `removed: true`.
- The renderer refuses a file that is not the macro-free OOXML package its extension declares,
  with `renderer-failed`, before LibreOffice starts. LibreOffice chooses an import filter by
  content, so random bytes named `.docx` were rendered as a text document, and an OpenDocument
  file under a `.docx` name reached LibreOffice's ODF import.
- A template batch cancelled after its first item returns its result, with committed items and
  their receipts, instead of throwing and losing the record of outputs already written.
- A template batch reported an I/O failure with the uncatalogued code `i-o`; it now reports the
  same `io-error` a tool does. Every provider code is checked identical on both surfaces.
- The filesystem provider's creation race and path-safe messages never ran: they caught
  `IOException`, which the atomic writer had already wrapped. A lost race is now `AlreadyExists`.
- Registration after a new version is finished even if the caller cancels, on the filesystem and
  SharePoint, so a stored file is not left unregistered behind a plain cancellation.
- `describe_capabilities` reports `renderingAvailable: true` when an `IDocumentRenderer` is
  registered. It was always `false`, contradicting its documentation.
- `describe_capabilities` lists `copyStyles` for Word and PowerPoint, and `appendTableRows` for
  Excel, which also reports its `spreadsheetTable` and `worksheet` node kinds. Both verbs
  worked, but discovery probed only an operation's `Target`, while `copyStyles` also reads a
  `Source`. And Excel declared no node kinds, so a verb whose target is a table node was never
  offered. An agent that trusted discovery could not find either verb.
- A Word document from `create_document` opens in current Word rather than in "Compatibility
  Mode". It declared no compatibility mode, so Word treated it as a Word 2007 file with newer
  layout and features off. Documents you supply keep the mode they have.

## 0.9.0 - 2026-09-20

### Breaking changes and migration

- **Edit plans are now checked against a wire contract.** A plan carrying an unknown
  `contractVersion` is rejected with the stable code `contract-mismatch` before any provider
  is touched. Omitting the field keeps the legacy `0.2` behaviour, and the only value accepted
  explicitly is `"0.2"`. Plans with unknown properties, unknown operations or unknown enum
  values are rejected with `invalid-json` rather than being silently ignored. A v0.8 plan that
  omitted the field, or set it to `0.2`, still applies with identical change semantics.
  Migration: send no `contractVersion`, or exactly `"0.2"`, and stop sending fields the schema
  does not define. See [document plans](docs/document-plans.md).

- **Host resource ceilings are now enforced on every ingested package.** Seven limits bound
  compressed size, expanded size, entry count, XML characters, nesting depth, expansion ratio
  and part count. A package over a limit is refused with `input-too-large`, and a damaged or
  hostile package with `malformed-package`, both before any content is parsed. These are host
  ceilings: a request may narrow them and can never raise them. Documents that worked in v0.8
  are unaffected unless they exceed a ceiling, in which case they are now refused rather than
  processed. Migration: if you handle very large documents, set the limits you need on the
  host rather than relying on the defaults. See [ingestion limits](docs/ingestion-limits.md).

- A Word edit that would overlap an existing pending revision is now refused with
  `revision-overlap` instead of producing a redline that could not be rejected back to the
  original. This fixes silent content corruption; an edit that v0.8 accepted may now be
  refused, which is the point.

### Added

- Template preflight: `discover_template` reports a template's scalar slots, image and native
  chart slots and repeating rows; `preview_template_batch` validates a whole batch without
  writing and returns a token binding that review to the exact template bytes and batch; and
  `populate_template_batch` accepts that token so a commit whose inputs changed after review is
  refused with `stale-batch-preview`. Available on the direct API, the Agent Framework tools
  and the MCP server.
- Typed template values: a binding can place an image or set the data of a native chart the
  template already contains, bounded by per-batch media limits.
- Capability discovery: `describe_capabilities` reports the accepted plan contract, every
  registered format with its verbs and change modes, the host's ceilings, and the connections
  available with the capabilities held on each.
- Word comparison now covers table cell text where the table geometry is unchanged, and no
  longer reports a difference when the same words are merely split differently across equally
  formatted runs. Findings in covered areas survive a refusal elsewhere, so a blocked
  comparison still reports what it saw.
- Reproducible benchmarks over the tracked acceptance corpus, for both the direct API and an
  installed MCP server, with published raw runs and a documented threshold policy. See
  [benchmarks](docs/benchmarks.md).
- Open XML SDK interoperability guidance for applications that use both this library and the
  SDK directly. See [SDK interoperability](docs/sdk-interoperability.md).
- A generated [C# API reference](docs/csharp-api.md) covering the public surface of every
  library package, plus a package-backed `quickedit-sample.zip` release asset that runs outside
  the repository.

### Fixed

- Concurrent replacement saves through the in-memory session provider now perform the version
  check and mutation atomically. One of two writers using the same version succeeds and the other
  receives a version conflict instead of both being told they committed.
- Session import now validates the package against every configured ingestion ceiling before
  retaining it, and inline base64 admission uses the host's configured compressed-size ceiling.
- Word comparison now attributes table-cell changes to the table coverage area and does not report
  an unchanged table as exceeding the difference limit when body changes exactly fill that limit.
- Concurrent saves through the filesystem provider no longer lose an update. The version check
  and the publish are now one step per document, so two writers cannot both be told they
  succeeded while one write is discarded.
- A package that declares a main part but omits it is refused as `malformed-package` at the
  boundary instead of escaping later as an unhandled exception.
- Comparison findings are no longer discarded when an unsupported area blocks the plan.
- Release SBOM validation now reconciles declared first-party package dependencies and rejects
  a missing component or root dependency edge. Package, sample, and container publication now
  share the validated release workflow, and every third-party workflow action is pinned to an
  immutable commit.
- The QuickEdit sample and primary tracked-edit examples now set an explicit displayed revision
  author. Quickstart project creation works with current SDKs without requiring an installed
  .NET 8 template pack.

- Made a failed render fail closed. `RenderResult.Pages` and the new `RenderResult.PageCount`
  now throw `RenderFailedException`, carrying the stable failure code, when rendering did not
  succeed. Previously a caller that did not check `Succeeded` read the empty page list of a
  failed render as a zero-page document, so a page-count gate admitted every document on a host
  where LibreOffice was absent or a limit was hit. Use `Succeeded`, `EnsureSucceeded()`, or
  `TryGetPages` to branch on the failure without an exception. `RenderResult` is now built
  through the validated `RenderResult.Success` and `RenderResult.Failure` factories instead of
  object initializers, so a result cannot hold a success state and a failure code at once, and
  the failure contract is documented in [Visual rendering](docs/rendering.md#reading-the-result).

## 0.8.0 - 2026-09-12

- Added ordered Word document assembly with source formatting compatibility checks, native
  part/identifier import, isolated section headers, hash-bound preview/commit, multi-source
  receipts, host resource limits, MCP/Agent Framework tools, and a proposal-packet sample.

- Aligned the public MCP Registry entry with the current release and added a scheduled
  distribution check across GitHub, NuGet, and the registry.
- Made `QuickEdit` runnable against the bundled fictional contract, with a non-zero failure
  when its exact source text is absent.
- Added security, support, compatibility, and release-assurance policies plus a fail-closed
  NuGet vulnerability gate with expiring documented exceptions.
- Added plan-level Word revision author/timestamp metadata and structured apply receipts
  containing plan/input/output SHA-256 hashes, outcomes, provider output references, and a
  host-supplied authenticated actor kept separate from the displayed revision author.
- Added native editable PowerPoint charts with embedded workbooks for clustered-column, bar,
  line, and pie charts, including OfficeAgent-owned chart updates.
- Added the `OfficeAgent.Excel` module for bounded workbook inspection, raw or displayed-value
  search, typed cell and formula writes, table row appends, and cell-note management. Formula
  and value writes request recalculation on open; OfficeAgent does not evaluate formulas.
- Added an injectable, principal-aware connection access policy across MCP registration, read,
  create, edit, and removal operations, plus an authenticated two-user hosted gateway reference
  whose connection discovery and document access are isolated per caller.
- Added an optional renderer boundary and out-of-process LibreOffice/Poppler implementation with
  input, time, working-set, page-count, and output-size limits. Structural preview remains usable
  without a renderer.
- Added bounded template-batch population for tagged Word and PowerPoint values, including
  repeating Word table rows, independent outputs, per-item diagnostics, and audit receipts.
- Added read-only Word body-paragraph comparison with exact input hashes, explicit coverage
  diagnostics, and a snapshot-bound plan that produces native tracked insertions and deletions.
- Exposed both workflows through the direct .NET API, Agent Framework, and MCP, with runnable
  quote-generation and document-comparison samples.

### Fixed before release

- Made Word comparison fail closed when image bytes, table geometry, direct paragraph formatting,
  or other unsupported package content changes alongside supported paragraph text.
- Remapped drawing, picture, bookmark, hyperlink-anchor, and content-control identifiers when
  repeating Word rows, and rejected rows containing comment or note references that cannot be
  cloned safely.
- Distinguished Excel cell targets by sheet and normalized A1 address, included shared strings in
  snapshot drift detection, rejected single-cell edits inside shared-formula groups and legacy
  array-formula ranges, kept legacy note shape IDs unique after deletion, and requested
  recalculation after constant writes.
- Bounded redirected-output draining by the renderer timeout, including when a descendant keeps an
  inherited pipe open after the tracked launcher exits.
- Propagated the hosted gateway's authenticated principal into audit receipts and aligned the
  package, tool-schema, workflow, snapshot, rendering, support, and security documentation.

## 0.7.0 - 2026-09-09

Word review became a first-class workflow, and the server no longer needs storage to run.

### Word: broad tracked-change coverage

Tracked changes previously reached only `changeText`. Every other verb wrote straight into
the document, so under the default review policy a reviewer saw the text replacement marked
up and the new clause silently present. Now `insert`, `fill`, `format`, supported table and
image operations, `insertBreak` and `note` honour `mode`, and Word tracks them when it is
omitted. Image resizing remains direct because WordprocessingML has no revision for drawing
extent changes.

The markup is the real thing rather than a decoration: an inserted paragraph marks its
paragraph mark as well as its runs, so rejecting removes the paragraph instead of emptying
it; a removed row stays in place struck through until someone accepts it; `format` records
the properties it replaced, so rejecting restores exactly what was there.

### Word: comment threads, notes, page geometry

- **Comments** are readable and answerable, not write-only. `inspect_document` lists each
  one with its author, text, resolved state and reply parentage; `comment` gained `Reply`,
  `Resolve` and `Remove`.
- **Footnotes and endnotes** through a new `note` verb — add, update, remove — with Word
  owning the numbering.
- **Page setup and breaks** through `pageSetup` and `insertBreak`: paper size, orientation,
  margins, and page, column or section breaks.
- **Revision review** covers every marker WordprocessingML defines, not only run
  wrappers — paragraph marks, rows, cells, moves and the formatting revisions — each with
  its author and date, addressable individually, by `author:<name>`, or as `all`.

### Running without storage

Two ways, and they are not interchangeable:

- **A session connection** (`EphemeralConnectionId`) keeps documents in the server process.
  The agent addresses them by opaque id exactly as it would documents on disk;
  `import_document_content` and `export_document_content` move bytes across the boundary.
- **Inline content** (`AllowInlineContent`) adds `create_document_content`,
  `inspect_document_content` and `edit_document_content`, which carry the document as base64
  in both directions and hold nothing.

Prefer the session connection for anything beyond a single call. Chaining inline edits
requires the model to reproduce the document exactly to make the second call. In an
exploratory run, the session route completed and the inline route failed after the model
altered the base64; the run did not retain enough metadata to serve as a benchmark.

### Fixed

- Saving intermittently failed on Windows with *"Unable to remove the file to be replaced"*
  when a scanner or indexer briefly held the destination. The atomic write now retries, and
  a failure that outlives the retry is reported as a provider IO error naming the file
  rather than as an unexplained internal error. The document read and the version read had
  the same gap.
- An `insertImage` operation carrying an `imageDocumentId` lost its change mode when the
  bytes were resolved, so it could arrive as a redline the caller had not asked for.
- Content that is not a readable package is now reported as such, with the likely cause,
  instead of an unexplained internal error.
- Regular-expression searches now have a two-second match bound. A pattern that exceeds it
  returns the stable `regex-timeout` tool error instead of occupying the server indefinitely.

### Added for adoption

- A [`word-document-review` Agent Skill](skills/word-document-review/SKILL.md) teaching the
  review loop, storage choice and error recovery, packaged as a GitHub release asset with
  complete Claude Code and Codex installation instructions.
- A [fictional sample contract](samples/documents/services-agreement.docx) with a clause to
  edit, a table, an open comment and a pending redline, plus three reproducible review
  workflows covered by engine tests.
- A complete [ContractReview agent](samples/ContractReview/) that screens deterministically,
  delegates judgement to Microsoft Agent Framework, and applies one snapshot-bound plan.
- A `--config` / `OFFICEAGENT_CONFIG` JSON configuration file, so connections need not be
  written as indexed environment variables.
- A `defineStyle` verb.
- Documentation CI for internal links, release-version alignment, skill metadata, the MCP
  Registry schema, and a published configuration example loaded by the production binder.

### Behaviour changes to be aware of

- Under the default `Tracked` mode, `removeTableRows`, `removeTable`, `removeTableColumns`
  and `removeImage` now **mark** rather than delete. Pass `"mode": "Direct"` for the previous
  behaviour. Callers that assumed removal happened immediately should check.
- With no connection configured the server previously refused to start. It now starts on an
  in-memory session connection with creation enabled - equivalent to `EphemeralConnectionId=session`
  plus `AllowCreation=true` - and says so on stderr. Anything the host configured is left
  alone; the fallback applies only when nothing at all was set. The MCP Registry entry marks
  the filesystem variables optional to match.
- The registration tools (`register_document`, `open_document`, `edit_document`) are offered
  only when a filesystem or SharePoint connection exists. They take a path or URL, which a
  session connection does not have, so on a session-only server they could only fail.

## 0.6.0

Backgrounds, Word headers and footers, list numbering. See the
[release history](https://github.com/ilia-sokolov/OfficeAgent.NET/releases).
