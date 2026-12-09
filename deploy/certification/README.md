# Listing package

What Microsoft asks for to list OfficeAgent in the Microsoft 365, Copilot Studio and Azure AI
Foundry catalogs: an app manifest with an agent connector for a hosted server, its static tool
list, and an introduction.

| File | Purpose |
| --- | --- |
| `manifest.json` | Microsoft 365 app manifest, schema 1.30, with one `agentConnectors` entry: a remote MCP server at `${{OFFICEAGENT_MCP_URL}}` signed in through Microsoft Entra (`OAuthPluginVault`) |
| `mcptools.json` | The `tools/list` result of a server deployed with the [Azure template](../azure/README.md): the Copilot profile's tools. Generated; see below |
| `intro.md` | What OfficeAgent does, how it runs, what it stores, and where to get support |
| `color.png`, `outline.png` | Icons |
| `m365agents.yml`, `env/.env.dev` | Build and validate the package with Microsoft 365 Agents Toolkit |

## Build it

1. Deploy a server with the [Azure template](../azure/README.md) or the setup script.
2. In `env/.env.dev`, set `OFFICEAGENT_MCP_URL` to its `serverUrl` and `OFFICEAGENT_API_CLIENT_ID`
   to the API app's client id. Keep the filled-in file out of version control.
3. Open this folder in Visual Studio Code with Microsoft 365 Agents Toolkit and select
   **Provision**. It registers the Entra sign-in, then builds and validates
   `build/officeagent.dev.zip`.

Submitting the package is done by the publisher in Partner Center, through Microsoft's intake for
Microsoft 365 and Copilot apps.

To use a Key Vault-held credential instead of Entra sign-in, change the connector's
`authorization` to `{ "type": "AzureKeyVault", "referenceId": "<Key Vault configuration id>" }`.
The manifest only names the configuration; it does not grant access to the secret.

## Register with Agent 365

Agent 365 lets an organization register its own MCP server, so an administrator approves it
once and governs it from the Microsoft 365 admin center. It is in preview: see Microsoft's
[bring your own MCP server](https://learn.microsoft.com/microsoft-agent-365/admin/manage-byo-mcp-server)
page for its current prerequisites and supported clients. During the preview a registered server
cannot be republished, so register a released version.

The developer registers the deployed server with the Agent 365 CLI, signing users in with
Microsoft Entra and asking for the API app's scope:

```bash
a365 develop-mcp register-external-mcp-server   --server-name "OfficeAgent"   --server-url "<serverUrl>"   --publisher "<your organization>"   --description "Edits and creates Word, PowerPoint and Excel files in SharePoint and OneDrive."   --auth-type EntraOAuth   --remote-scopes "api://<api-client-id>/.default"   --tools "build_deck,fill_template,find_templates,list_connections,list_documents,read_document,review_document,revise_document,save_attachment,update_workbook"
```

`<serverUrl>` is the deployment's output and `<api-client-id>` the API app's client id. The tool
names are those in `mcptools.json`. Then an AI Administrator or Global Administrator opens the
[Microsoft 365 admin center](https://admin.cloud.microsoft/), selects **Agents**, **Tools**, then
**Requests (preview)**, reviews the server and its tools, approves it, and grants the Entra
permissions it asks for.

## Keeping it current

`mcptools.json` must match what the server publishes. A test compares them and fails when they
differ. To regenerate it after changing a Copilot tool:

```bash
OFFICEAGENT_WRITE_BASELINES=1 dotnet test tests/OfficeAgent.Tests --filter CertificationPackageTests
```

`python scripts/validate_m365_packages.py` checks this package, [the Microsoft 365 agent](../m365/)
and the [contract reviewer sample](../../samples/M365ContractReviewer/) against the schemas they
declare. CI runs both.
