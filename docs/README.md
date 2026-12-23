# OfficeAgent.NET documentation

[OfficeAgent documentation](https://ilia-sokolov.github.io/OfficeAgent.NET/) · [C# example](https://ilia-sokolov.github.io/OfficeAgent.NET/dotnet/) · [Agents and MCP](https://ilia-sokolov.github.io/OfficeAgent.NET/agents/) · [Python](https://ilia-sokolov.github.io/officeagent-python/) · [Examples by task](https://ilia-sokolov.github.io/OfficeAgent.NET/recipes/)

**Edit Office documents where they live. Built for AI agents.**

Preview a tracked edit in Word, update an editable PowerPoint chart or [calculate Excel formulas](excel.md#formula-calculation).
Save changes to local files or use [document providers](document-providers.md) to update Office files in SharePoint, Google Drive or iManage Work.
For visual review, [render page images](rendering.md) with the optional .NET package or [configured MCP render tools](rendering.md#render-tools-for-agents) in the 1.5 source. The calculation report identifies unsupported formulas. Preview checks the planned edits, while rendering shows the layout.

> [!IMPORTANT]
> This documentation targets OfficeAgent.NET 1.4.1. Pin package and container versions in
> production, review release notes before upgrading, and test representative documents.

## Choose by role

| You are... | Start with | Use as the contract |
| --- | --- | --- |
| Evaluating fit, evidence, and limits | [Library selection guide](choose-officeagent.md) | [Scope](#scope), [support](../SUPPORT.md), and the named evidence pages—not marketing examples |
| A .NET application developer | [Getting started](getting-started.md) | Public C# API plus [document plans](document-plans.md) |
| An agent or MCP integrator | [Agent integration](agent-integration.md) | Runtime tool schemas, tool descriptions, and the matching versioned skill |
| A production operator | [Deployment](deployment.md) | Provider, security, ingestion-limit, operation, and [recovery](recovery.md) contracts |
| A maintainer or release verifier | [Releasing](releasing.md) | Generated baselines, candidate verifiers, and explicitly versioned evidence corpora |

Generated [wire-contract](wire-contract.md) schemas define request and response structure but
deliberately exclude model-facing descriptions. Agents must use the runtime schemas and current
skills together; humans should use the task guides and public API reference. Historical `v0.9.0`
corpora and evaluations remain evidence for that release, not instructions for a 1.0 integration.

## Choose a task

| Goal | Start here | Then read |
| --- | --- | --- |
| Decide whether OfficeAgent fits | [Library selection guide](choose-officeagent.md) | [Support and compatibility](../SUPPORT.md) |
| Combine OfficeAgent with direct Open XML SDK edits | [SDK interoperability](sdk-interoperability.md) | [Concepts](concepts.md), [operations](operations.md) |
| Inspect Word preservation evidence | [Word preservation matrix](word-preservation-evidence.md) | [Corpus and rerun recipe](../tests/OfficeAgent.Tests/Corpus/v0.9.0/word-preservation/README.md) |
| Check what Office itself sees in OfficeAgent output | [Native Office compatibility](native-compatibility.md) | [Native corpus](../tests/OfficeAgent.Tests/Corpus/v1.0.0/native/README.md) |
| Edit a Word document from C# | [Getting started](getting-started.md) | [Concepts](concepts.md), [document plans](document-plans.md) |
| Look up a public C# type or member | [Generated C# API reference](csharp-api.md) | [Getting started](getting-started.md), [document plans](document-plans.md) |
| Create a Word document from scratch | [Create a document](getting-started.md#create-a-document-instead) | [Document plans](document-plans.md) |
| Start a document from a company template | [Create from a template](document-workflows.md#populate-a-template-batch) | [List documents and templates](document-providers.md#list-documents-and-templates), [Office template locations](mcp-server.md#office-template-locations) |
| Find a document or template the user describes | [List documents and templates](document-providers.md#list-documents-and-templates) | [Templates folders](document-providers.md#templates-folders), [listing the cloud connections](document-providers.md#listing-the-cloud-connections) |
| Create or update a PowerPoint deck | [PowerPoint support](powerpoint.md#creating-a-deck) | [Generating a deck](powerpoint.md#generating-a-deck) |
| Edit a deck for review, which has no tracked changes | [PowerPointReviewEdits sample](../samples/PowerPointReviewEdits/) | [PowerPoint support](powerpoint.md#addressing) |
| Inspect or update an Excel workbook | [Excel support](excel.md) | [Document plans](document-plans.md) |
| Update workbook inputs and get the new totals | [ExcelInputUpdate sample](../samples/ExcelInputUpdate/) | [Excel support](excel.md) |
| Generate many documents from a template | [Template population](document-workflows.md#populate-a-template-batch) | [TemplateBatch sample](../samples/TemplateBatch/) |
| Check a template batch before it writes | [Template preflight](document-workflows.md#preflight-a-template-batch) | [Capability discovery](capability-discovery.md) |
| Update a report or deck from a new workbook | [Report refresh](report-refresh.md) | [Excel support](excel.md), [document plans](document-plans.md#filltable--setchartdata--binddata) |
| Translate a document and keep its formatting | [Translate a document](translation-and-bulk-edits.md#translate-a-document) | [Document plans](document-plans.md#rewrite-a-paragraph-and-keep-its-formatting) |
| Make one change across many documents | [Edit many documents at once](translation-and-bulk-edits.md#edit-many-documents-at-once) | [Agent integration](agent-integration.md#addressing-text-instead-of-paragraph-ids) |
| Change a value in a commented table cell as a tracked change | [LiabilityCap sample](../samples/LiabilityCap/) | [Document plans](document-plans.md) |
| Add a table row as a tracked change and keep the comments | [TableRowInsertion sample](../samples/TableRowInsertion/) | [Document plans](document-plans.md) |
| Compare two Word documents and create a redline | [Document comparison](document-workflows.md#compare-two-word-documents) | [DocumentComparison sample](../samples/DocumentComparison/) |
| Assemble a proposal and appendices | [Word document assembly](document-assembly.md) | [DocumentAssembly sample](../samples/DocumentAssembly/) |
| Add document tools to an agent | [Agent integration](agent-integration.md) | [Document providers](document-providers.md) |
| Add document tools to a Semantic Kernel agent | [SemanticKernelWordEdit sample](../samples/SemanticKernelWordEdit/) | [Agent integration](agent-integration.md) |
| Use the MCP server from Python | [python-openai-agents sample](../samples/python-openai-agents/), [python-langgraph sample](../samples/python-langgraph/) | [MCP server](mcp-server.md) |
| Give Microsoft 365 Copilot a contract redline reviewer | [M365ContractReviewer sample](../samples/M365ContractReviewer/) | [Deployment](deployment.md#option-b---hosted-http-for-every-client) |
| Run the server with no .NET installed | [Install from PyPI](mcp-server.md#install-and-run) | [Standalone downloads](mcp-server.md#standalone-downloads) |
| Try the server and skills as a Claude Code plugin | [Claude Code plugin](mcp-server.md#claude-code-plugin) | [Skill installation](skill-installation.md) |
| Connect an MCP client locally | [MCP server](mcp-server.md#local-hosting-stdio) | [Deployment](deployment.md#option-a---local-stdio-for-claude-code-codex-and-google-adk) |
| Host OfficeAgent for a team | [Deployment](deployment.md#option-b---hosted-http-for-every-client) | [Operations](operations.md), [troubleshooting](troubleshooting.md) |
| Deploy the server to Azure | [Azure deployment](../deploy/azure/README.md) | [Deployment](deployment.md#authentication--identity) |
| Add the server to Copilot Studio as a connector | [Copilot Studio connector](../deploy/copilot-studio/README.md) | [Deployment](deployment.md#b3-connect-each-client-to-the-hosted-url) |
| Enforce per-user connection access | [Hosted gateway reference](../samples/HostedGateway/) | [Deployment](deployment.md#authentication--identity) |
| Render pages for visual verification | [Visual rendering](rendering.md) | [PageCounter sample](../samples/PageCounter/) |
| Handle labelled or encrypted files | [Sensitivity labels and protected files](document-providers.md#sensitivity-labels-and-protected-files) | [Security policy](../SECURITY.md#protected-content) |
| Read or write SharePoint files | [SharePoint provider](document-providers.md#the-sharepoint-provider) | [Authentication and identity](deployment.md#authentication--identity) |
| Read or version iManage Work documents | [iManage Work provider](document-providers.md#the-imanage-work-provider) | [Storage outcomes and recovery](recovery.md) |
| Read or write Office files in Google Drive or Box | [Google Drive provider](document-providers.md#the-google-drive-provider), [Box provider](document-providers.md#the-box-provider) | [Google Drive authentication](document-providers.md#google-drive-authentication), [Box authentication](document-providers.md#box-authentication) |
| Keep documents in Azure Blob Storage or Amazon S3 | [Azure Blob provider](document-providers.md#the-azure-blob-storage-provider), [Amazon S3 provider](document-providers.md#the-amazon-s3-provider) | [Storage outcomes and recovery](recovery.md) |
| Look up an operation's JSON | [Document plans](document-plans.md) | [Validation errors](document-plans.md#validation-errors) |
| Run a tracked Word review | [Sample review workflows](../samples/documents/README.md#reproducible-review-workflows) | [Optional review skill](skill-installation.md) |
| Edit a document that already has tracked changes | [Pending revisions](pending-revisions.md) | [Document plans](document-plans.md#validation-errors) |
| Bound what an untrusted document can spend | [Ingestion limits](ingestion-limits.md) | [Operations](operations.md), [fuzz target](../tests/OfficeAgent.Fuzz/README.md) |
| Recover from a failed or uncertain save | [Storage outcomes and recovery](recovery.md) | [Operations](operations.md#what-a-failed-commit-tells-you-about-storage) |
| Find out what the server supports before planning | [Capability discovery](capability-discovery.md) | [Document plans](document-plans.md) |
| Measure a candidate, or check for a regression | [Benchmarks](benchmarks.md) | [Word preservation evidence](word-preservation-evidence.md) |
| Move an existing integration from 0.9 to 1.0 | [Upgrading to 1.0](upgrading-to-1.0.md) | [Wire contract](wire-contract.md) |
| Check what behaves differently in 1.3 | [Behaviour changes in 1.3](compatibility.md#behaviour-changes-in-13) | [Changelog](../CHANGELOG.md) |

## Packages

| Package | Use it for | Target frameworks |
| --- | --- | --- |
| `OfficeAgent.Core` | Engine, direct .NET API, filesystem provider | `netstandard2.0`, `net10.0` |
| `OfficeAgent.Word` | Word `.docx` inspection, creation, and editing | `netstandard2.0`, `net10.0` |
| `OfficeAgent.PowerPoint` | PowerPoint `.pptx` inspection, creation, and editing | `netstandard2.0`, `net10.0` |
| `OfficeAgent.Excel` | Excel `.xlsx` inspection, creation, and editing | `netstandard2.0`, `net10.0` |
| `OfficeAgent.Excel.Calculation` | Optional formula calculation for a verified set of Excel functions | `netstandard2.0`, `net10.0` |
| `OfficeAgent.AgentFramework` | `Microsoft.Extensions.AI` / Microsoft Agent Framework tools | `netstandard2.0`, `net10.0` |
| `OfficeAgent.SharePoint` | Microsoft Graph document provider | `netstandard2.0`, `net10.0` |
| `OfficeAgent.IManage` | iManage Work document provider | `netstandard2.0`, `net10.0` |
| `OfficeAgent.GoogleDrive` | Google Drive document provider for Office files | `netstandard2.0`, `net10.0` |
| `OfficeAgent.Box` | Box document provider | `netstandard2.0`, `net10.0` |
| `OfficeAgent.AzureBlob` | Azure Blob Storage document provider | `netstandard2.0`, `net10.0` |
| `OfficeAgent.AmazonS3` | Amazon S3 (and S3-compatible) document provider | `netstandard2.0`, `net10.0` |
| `OfficeAgent.Mcp` | Standalone MCP server and .NET global tool | `net10.0` |
| `OfficeAgent.Rendering` | Optional bounded LibreOffice page-image rendering, with PDFium or Poppler, on this machine, in a container per render, or through the renderer service | `net10.0` |

Applications add `OfficeAgent.Core` plus at least one format module. Add a
provider or agent adapter only when that hosting model needs it. The standalone
MCP tool already includes all three format modules, formula calculation, and every built-in
provider: filesystem, session, SharePoint, iManage Work, Google Drive, Box, Azure Blob Storage
and Amazon S3.

## Core workflow

Every integration uses the same safety loop:

1. **Register or create** a document and keep its opaque `(connectionId, documentId)`.
2. **Inspect** structure and capture a snapshot.
3. **Find** text to obtain content-verified anchors.
4. **Preview** the complete plan without writing.
5. **Commit** the complete in-memory transaction through the provider and inspect `writeOutcome`.
6. **Open the result** only after `committed`; reconcile `possibleOutput` before retrying an uncertain write.
7. **Verify in native Office** when layout, recalculation, or consequential review matters.

The engine refuses stale snapshots, mismatched anchors, unsupported operations,
and optimistic-concurrency conflicts instead of guessing.

## Documentation map

### End-user tutorials and evidence

- [Library selection guide](choose-officeagent.md) - supported jobs, explicit non-goals, package choices, alternatives, and a verified direct .NET recipe.
- [Word preservation evidence](word-preservation-evidence.md) - operation-specific changed parts, protected bytes, semantic checks, refusals, and native Office limits.
- [Native Office compatibility](native-compatibility.md) - every advertised operation opened in Word, PowerPoint and Excel, with the harness, its controls, and known unsupported cases.
- [Getting started](getting-started.md) — first successful Word edit from C#.
- [Deployment and client setup](deployment.md) — local and hosted MCP recipes.
- [Skill installation](skill-installation.md) — optionally teach Claude Code or Codex a repeatable Word review workflow.

### Concepts

- [Concepts](concepts.md) — providers, anchors, snapshots, plans, and transactions.
- [Pending revisions](pending-revisions.md) - the text view of a redlined document, which successive edits are allowed, and what accept and reject guarantee.
- [PowerPoint support](powerpoint.md) — slide-specific addressing and behavior.
- [Excel support](excel.md) — worksheet, range, table, formula, and cell-note behavior.

### How-to guides

- [Agent integration](agent-integration.md) — expose bounded tools and deliver output.
- [Document providers](document-providers.md) — filesystem, SharePoint, iManage Work, Google Drive, Box, Azure Blob Storage and Amazon S3 storage.
- [Open XML SDK interoperability](sdk-interoperability.md) - the tested copy, edit, reinspect workflow, per-stage guarantees, and the two distinct staleness guards.
- [Operations](operations.md) — concurrency, memory, telemetry, and production operation.
- [Ingestion limits](ingestion-limits.md) - host ceilings for package size, expansion, parts, and XML, plus what is refused and how.
- [Capability discovery](capability-discovery.md) - the contract version, per-format verbs and change modes, effective ceilings, and authorized connections.
- [Visual rendering](rendering.md) — optional out-of-process PDF and page-image conversion.
- [Template population and comparison](document-workflows.md) — creating from a template, batch binding, repeating Word rows, comparison coverage, and redline generation.
- [Report refresh](report-refresh.md) — link a report or deck to workbook ranges and refresh it in one call.
- [Translation and bulk edits](translation-and-bulk-edits.md) — translate with formatting kept, and apply one plan to many documents.
- [Troubleshooting](troubleshooting.md) — diagnose setup, identity, and edit failures.
- [Support and compatibility](../SUPPORT.md) — supported runtimes, version policy, release assurances, and help routes.
- [Compatibility policy](compatibility.md) — what 1.x promises for the API, JSON, configuration and defaults, and what it excludes.
- [Security policy](../SECURITY.md) — supported versions, private reporting, and the hosted security boundary.

### Reference

- [Generated C# API reference](csharp-api.md) - public types and members from every library package.
- [Document plans](document-plans.md) — operation JSON and validation codes.
- [MCP server](mcp-server.md) — transports, settings, tools, and response contracts.
- [Command line](cli.md) — `officeagent` commands for editing files from a terminal, a script or an agent's shell, with exit codes.
- [Library bridge](library-bridge.md) — the line protocol the Python library uses, saving safely, and the generated contract.

### Maintainer and historical evidence

- [Maintenance and continuity](maintenance.md) - ownership, release accounts, runtime lifecycle, and repository continuity.
- [Releasing](releasing.md) — the maintainer steps for NuGet, PyPI, the MCP Registry, GitHub releases, and repository metadata.
- [Conformance checks](conformance.md) — each external format OfficeAgent publishes to and the CI check that holds it.
- [Fuzz target](../tests/OfficeAgent.Fuzz/README.md) - feed arbitrary bytes to inspection locally with SharpFuzz and libFuzzer.
- [Adoption validation](adoption-validation.md) — fresh-user trials required before broad promotion; blank rows are not evidence.
- [v0.9.0 agent selection evaluation](../evaluations/agent-selection/v0.9.0/README.md) - historical controlled protocol with explicit live-evidence limits.
- [v0.9.0 benchmarks](../evaluations/benchmarks/v0.9.0/README.md) - historical measurements, not 1.0 adoption proof.

## Scope

OfficeAgent edits Office files directly, without automating desktop Office. Preview checks the
edit plan. [Formula calculation](excel.md#formula-calculation) evaluates supported Excel functions
and reports skipped cells. [Rendering](rendering.md) produces page images with LibreOffice
and PDFium or Poppler. Inspect them for overflow and check exact pagination in the target application.
See the
[project limitations](../README.md#scope-and-limitations) before production use.

## Get help

Start with [Troubleshooting](troubleshooting.md). If the problem remains, open a
[GitHub issue](https://github.com/ilia-sokolov/OfficeAgent.NET/issues) with the
package version, provider, document format, operation, stable error code, and a
small sanitized reproduction. Do not attach confidential documents, access
tokens, registration indexes, or tenant identifiers.
