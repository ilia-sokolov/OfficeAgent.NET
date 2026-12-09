# Conformance checks

OfficeAgent.NET publishes to formats other people define: the Model Context Protocol, MCP Apps,
Copilot Studio connectors, Microsoft 365 app and agent packages, Azure templates and its own
generated contracts. This page names each one and the check that holds the repository to it.
Every check below runs in the [build workflow](../.github/workflows/build.yml) on each push and
pull request, so a change that breaks one fails the build.

| Contract | What is checked | Check |
| --- | --- | --- |
| MCP tools | Every tool has a title and explicit read-only, destructive, idempotent and open-world hints; which tools each setting publishes | `McpServerTests` |
| MCP Apps | `preview_plan` links `ui://officeagent/review`; the resource is served as `text/html;profile=mcp-app`; `apply_reviewed_plan` is visible to the view only; the page loads nothing from elsewhere and writes no data as markup; a review round trip saves through the server; with `ReviewBeforeSave`, the Copilot profile's `revise_document` and `update_workbook` link the view, save nothing, and Apply of their `review` block saves | `ReviewAppTests`, `CopilotProfileTests` |
| Copilot Studio and Microsoft 365 Copilot tool limits | The Copilot profile has the expected nine tools; descriptions are at most 1,000 characters; no schema uses `$ref`, `$defs`, `anyOf`, `allOf` or `oneOf`; arguments are flat; the profile instructions are under 2,048 characters | `CopilotProfileTests` |
| Copilot Studio connectors | `info.version` in both connector definitions equals the product version | [`check_deployment_definitions.py`](../scripts/check_deployment_definitions.py) |
| Microsoft 365 app and agent packages | Each app manifest, declarative agent and plugin in `deploy/certification`, `deploy/m365` and the `M365ContractReviewer` sample matches the `$schema` it declares; declarative agent instructions are at most 8,000 characters; each agent connector's tool list names, describes and gives an object input schema for every tool | [`validate_m365_packages.py`](../scripts/validate_m365_packages.py) |
| Azure deployment | `deploy/azure/azuredeploy.json` is what `az bicep build` makes from `main.bicep`, apart from the generator's metadata; the container image in `main.bicep` is the product version | [`check_deployment_definitions.py`](../scripts/check_deployment_definitions.py) |
| MCP Registry and Claude Desktop bundles | `server.json` matches the MCP Registry schema it declares; the bundle manifests match the MCPB manifest schema | [`validate_server_manifest.py`](../scripts/validate_server_manifest.py) |
| C# API, wire contract and library contract | The generated [C# API](csharp-api.md), [wire contract](wire-contract.md) and [library contract](library-contract.json) match the code | `tools/OfficeAgent.ApiDocs --check` |
| Error codes | Codes are lowercase kebab case, catalogued once, and never emitted as a bare string | `ErrorCodeCatalogTests` |
| Dependencies | No NuGet package with a known vulnerability | [`check_vulnerable_packages.py`](../scripts/check_vulnerable_packages.py) |
| Documentation | Local links resolve, code fences are well formed, and release metadata agrees | [`validate_docs.py`](../scripts/validate_docs.py) |

To run the script checks locally:

```powershell
python -m pip install --require-hashes -r scripts/requirements-ci.txt
python scripts/check_deployment_definitions.py
python scripts/validate_m365_packages.py
python scripts/validate_server_manifest.py
```

`check_deployment_definitions.py --skip-bicep` leaves out the template comparison where the Azure
CLI is not installed. `validate_m365_packages.py` downloads the schemas the packages declare, so
it needs network access.

These checks cover the files in this repository. A host's own behaviour, such as how Copilot
Studio, Microsoft 365 Copilot or an MCP Apps host renders a result, is checked by running the
deployment in a tenant before a release.
