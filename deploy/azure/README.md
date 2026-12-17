# Deploy to Azure Container Apps

A repeatable deployment of the OfficeAgent.NET MCP server for hosted clients such as
Copilot Studio and Microsoft 365 Copilot. It acts as the signed-in user against SharePoint.

[![Deploy to Azure](https://aka.ms/deploytoazurebutton)](https://portal.azure.com/#create/Microsoft.Template/uri/https%3A%2F%2Fraw.githubusercontent.com%2Filia-sokolov%2FOfficeAgent.NET%2Fmain%2Fdeploy%2Fazure%2Fazuredeploy.json)

## What it creates

| Resource | Purpose |
| --- | --- |
| Container App | The server, from the pinned image in the `image` parameter |
| Container Apps authentication | Requires a valid Entra token on every call except `/healthz`, and forwards it unchanged |
| Container Apps environment and Log Analytics workspace | Hosting and logs, kept for 30 days |
| Storage account with a file share at `/data` | The registration index, so registered documents survive restarts |
| User-assigned managed identity | The server's own identity, for Key Vault, Blob Storage and, with `credentialType` `ManagedIdentity`, in place of the client secret |
| Blob containers `registrations` and `receipts`, with role assignments, and a lifecycle rule that deletes records of recent saves after a day | Only with `maxReplicas` above 1 or `keepReceipts` |
| Application Insights | Only with `applicationInsights` |

By default it runs one replica, and it costs money while it runs. Set `minReplicas` to `0` to
scale to zero; the first call after idle is then slow. See [sizing and cost](sizing.md).

For a security review, [security-review.md](security-review.md) answers the usual questions on
one page. To put Azure API Management in front, see [apim.md](apim.md).

## Set up in one command

`setup.ps1` (PowerShell) and `setup.sh` (Bash, including Azure Cloud Shell) do everything below
in one run:

1. Create the API app registration, with v2 tokens, the `access_as_user` scope and the delegated
   Graph permissions `Files.ReadWrite.All` and `User.Read`.
2. Create the app Copilot Studio signs users in with, allowed to ask for that scope only and
   pre-authorized, so users are not asked to consent to the API.
3. Grant admin consent, or print the consent link for an administrator.
4. Deploy this template, passing the API app's secret straight into it without printing it.
5. Print the values to paste into Copilot Studio's MCP wizard.

```powershell
./deploy/azure/setup.ps1 -ResourceGroup officeagent -Location westeurope `
  -OutputFolder "https://contoso.sharepoint.com/sites/legal/Shared Documents/OfficeAgent" `
  -TemplatesFolder "https://contoso.sharepoint.com/sites/brand/Templates"
```

```bash
./deploy/azure/setup.sh --resource-group officeagent --location westeurope   --output-folder "https://contoso.sharepoint.com/sites/legal/Shared Documents/OfficeAgent"   --templates-folder "https://contoso.sharepoint.com/sites/brand/Templates"
```

Sign in with `az login` first, as someone who can create app registrations and deploy to the
subscription. Add `-DryRun` (`--dry-run`) to print every command without running any.

For an organization-wide deployment, the scripts also take:

| PowerShell | Bash | What it does |
| --- | --- | --- |
| `-CredentialType ManagedIdentity` | `--credential-type ManagedIdentity` | No secret on the API app: after the deployment, the script adds a federated credential that trusts the server's managed identity |
| `-MaxReplicas 3` | `--max-replicas 3` | Up to three instances, sharing registrations through Blob Storage |
| `-KeepReceipts` | `--keep-receipts` | Copy every write's receipt into a Blob container nobody can change for a year |
| `-ApplicationInsights` | `--application-insights` | One trace span per tool call, with no document content |
| `-RequireSensitivityLabel` | `--require-sensitivity-label` | Refuse templates without a sensitivity label |

`-MaxReplicas` above 1 and `-KeepReceipts` assign storage roles, which needs Owner or User Access
Administrator on the resource group.

Then, in Copilot Studio:

1. Open your agent, then **Tools**, **Add a tool**, **New tool**, **Model Context Protocol**.
2. Paste the values the script printed and select **Create**.
3. Copy the **Redirect URL** the wizard shows and run the `az ad app update` command the script
   printed with it.
4. Create the connection, sign in, and add the tool to the agent.

The script shows the Copilot Studio app's client secret once, for the wizard. Running it again
reuses both app registrations and adds a new secret to each; delete old ones under
**Certificates & secrets**.

To set up by hand instead, follow the next two sections.

## Before you deploy

Create the middle-tier API app registration in Entra ID:

1. Register an application and note its **Application (client) ID**.
2. Under **Expose an API**, set the Application ID URI to `api://<client-id>` and add a scope
   named `access_as_user`.
3. In the app's **Manifest**, set the access token version to `2` (`requestedAccessTokenVersion`,
   or `accessTokenAcceptedVersion` in the older manifest format). The default issues v1 tokens,
   which the template's authentication rejects with `401`.
4. Under **API permissions**, add the delegated Microsoft Graph permissions your documents need,
   such as `Files.ReadWrite.All`, and grant admin consent.
5. Under **Certificates & secrets**, create a client secret.
6. Under **Token configuration**, make sure the token includes the `name` claim if you want
   receipts to carry display names.

Every user in the tenant who can get a token for this app can call the server. Each one acts as
themselves, so SharePoint's own permissions still apply. To limit who can call it, turn on
**Assignment required** on the app's enterprise application and assign users or groups.

## Deploy

Use the **Deploy to Azure** button above, or the Azure CLI:

```bash
az group create --name officeagent --location westeurope
```

```bash
az deployment group create \
  --resource-group officeagent \
  --template-file deploy/azure/main.bicep \
  --parameters apiClientId=<client-id> apiClientSecret=<client-secret>
```

The deployment's `serverUrl` output is the MCP endpoint. A call without a token should return
`401`, and `/healthz` should return `200`.

## Parameters

| Parameter | Default | Meaning |
| --- | --- | --- |
| `apiClientId` | required | Client id of the app registration |
| `credentialType` | `ClientSecret` | How the server proves it is the API app. `ClientSecret`: a secret from `apiClientSecret` or `keyVaultSecretUri`. `ManagedIdentity`: no secret; add a federated credential to the app registration with the `federatedCredentialIssuer`, `federatedCredentialSubject` and `federatedCredentialAudience` outputs (the setup scripts do) |
| `apiClientSecret` | empty | The secret, stored as a Container Apps secret. Needed with `ClientSecret` unless `keyVaultSecretUri` is set |
| `keyVaultSecretUri` | empty | A Key Vault secret holding the client secret instead, such as `https://myvault.vault.azure.net/secrets/officeagent-api`. The vault must use Azure RBAC and be in the same resource group: the template gives the server's identity **Key Vault Secrets User** on it, which needs Owner or User Access Administrator. Rotating the secret in the vault needs no redeployment |
| `maxReplicas` | `1` | Most instances. Above 1, the server runs stateless (`StatelessHttp`) and keeps registrations in the `registrations` Blob container, so every instance resolves the same document ids. The instances also share their record of recent saves there, under `recent-saves/`, so a retried Copilot save is recognised on any of them; a lifecycle rule deletes those records after a day |
| `keepReceipts` | `false` | Copy every committed receipt into the `receipts` Blob container, which has a time-based retention policy: no one, including the server, can change or delete a receipt until it expires |
| `receiptRetentionDays` | `365` | How long each receipt is kept unchangeable. The policy starts unlocked so it can still be shortened; lock it in the portal once agreed |
| `applicationInsights` | `false` | Create Application Insights on the same Log Analytics workspace and send one span per tool call: tool, connection, outcome, error code, the user's object id. No arguments, names, text or content |
| `infrastructureSubnetId` | empty | Run inside your virtual network: the resource id of an empty subnet of `/23` or larger. Set it when the environment is first created; it cannot be added later |
| `internalOnly` | `false` | With a subnet, reach the server only from inside the network, for example through API Management |
| `accessRules` | none | Who may use which connection, by Entra group object id or app role. See [limit who can use which library](#limit-who-can-use-which-library) |
| `requireSensitivityLabel` | `false` | Refuse to make documents from templates without a Microsoft Purview sensitivity label. The label a new document inherits is reported either way |
| `federatedTokenAudience` | the cloud's | Audience of the managed identity token, for a sovereign cloud with its own |
| `toolProfile` | `Copilot` | `Copilot` publishes ten job-shaped tools for Copilot Studio and Microsoft 365 Copilot. `Full` publishes every tool, for coding agents and custom hosts. See [the Copilot profile](../../docs/mcp-server.md#the-copilot-profile) |
| `reviewBeforeSave` | `false` | With `toolProfile` `Copilot`, `revise_document` and `update_workbook` save nothing themselves: Microsoft 365 Copilot shows the changes with Apply and Discard, and only Apply saves, if the document is unchanged since. Leave it off for Copilot Studio, which does not show them. See [review before it is saved](../../docs/mcp-server.md#review-before-it-is-saved) |
| `outputFolder` | empty | SharePoint folder for new copies and new documents, as a folder URL or a `driveId/itemId` pair. Setting it turns on document creation. Empty: new copies are saved beside the source and nothing new is created |
| `templatesFolder` | empty | SharePoint folder holding the organization's templates, as a folder URL or a `driveId/itemId` pair. Adds a read-only connection named `templates` |
| `allowedExtensions` | `.docx`, `.pptx`, `.xlsx` | Extensions agents may open and save on the documents connection |
| `extraAudiences` | none | More token audiences to accept, such as the application id of a Microsoft 365 Copilot agent that calls the server directly |
| `graphBaseUrl` | `https://graph.microsoft.com/v1.0` | Graph endpoint. Change it for a sovereign cloud; the login endpoint follows the cloud you deploy to |
| `image` | the pinned release | Server image. Keep it on an exact version |
| `connectionId` | `sharepoint` | Connection id agents address documents under |
| `minReplicas` | `1` | Instances kept warm. `0` scales to zero |
| `revisionAuthorFromActor` | `false` | Author tracked changes and comments with the signed-in user's name. See [identity](../../docs/deployment.md#authentication--identity) |
| `tenantId` | the subscription's tenant | Tenant of the signed-in users |
| `name`, `location` | `officeagent`, the resource group's | Naming and region |

The outputs `authorizationUrl`, `tokenUrl` and `scopes` are the values Copilot Studio's MCP
wizard asks for under **Manual OAuth**. `managedIdentityClientId` and
`managedIdentityPrincipalId` name the server's identity.

## Limit who can use which library

The template trusts the user Container Apps authentication validated
(`TrustEasyAuthPrincipal`), so connection access can follow Entra groups or app roles. Pass the
rules as the `accessRules` parameter, for example in a parameters file:

```json
"accessRules": {
  "value": [
    { "connectionId": "sharepoint", "readGroups": [ "<readers-group-object-id>" ], "writeGroups": [ "<editors-group-object-id>" ] },
    { "connectionId": "templates", "readGroups": [ "<everyone-group-object-id>" ] }
  ]
}
```

Read groups may read and preview; write groups may also save and create. Once any rule exists,
a connection without one is closed. The API app registration must put the groups in the token:
under **Token configuration**, add a groups claim, preferably **Groups assigned to the
application**, so users in many groups still get one; or define app roles and assign them. See
[running for an organization](../../docs/mcp-server.md#running-for-an-organization).

## Create documents and use templates

Set `outputFolder` and agents can save new copies and create documents there. A new copy is
named `Contract (edited).docx`, then `Contract (edited 2).docx`. Set `templatesFolder` and agents
can find the organization's templates with `find_templates` and fill them with `fill_template`
(`create_document` with `templateConnectionId` `templates` in the full profile).

The templates connection is read-only, so nothing an agent does can change a template, and it
may hold real `.dotx`, `.potx` and `.xltx` files. Keep those extensions out of
`allowedExtensions`: on a connection agents can write to, a template extension also lets an agent
save a file under a template name. `ReadOnly` is enforced by OfficeAgent; give users read-only
SharePoint permissions on the templates folder as well.

## Connect a client

For Copilot Studio, use the [connector and its README](../copilot-studio/README.md).

The template sets `StrictToolSchemas=false`, which Copilot Studio and Microsoft 365 Copilot need.
With `toolProfile` `Full` it also sets `RequirePlanSnapshot=true`, so a retried call cannot apply
the same plan twice. The Copilot profile's tools build their plan inside each call, where a
snapshot cannot stop a retry, so the template leaves it off there; `reviewBeforeSave` protects
those saves instead. See [deployment and client setup](../../docs/deployment.md) for other clients.

## What this does not do

- It does not authorize per connection until you add access rules (above). Without them every
  authenticated caller may use every connection, as themselves. A host needing rules beyond
  groups registers its own `IConnectionAccessPolicy`; see the
  [HostedGateway sample](../../samples/HostedGateway/).
- It does not implement Conditional Access claims challenges. See the note in
  [deployment](../../docs/deployment.md#b2-put-authentication-in-front).
- It does not create the virtual network, private endpoints for storage, or backups. With
  `ClientSecret`, rotating the secret is yours: in Key Vault with `keyVaultSecretUri`, or by
  redeploying. `ManagedIdentity` has no secret to rotate.

After changing `main.bicep`, regenerate `azuredeploy.json`, which the button uses:

```bash
az bicep build --file deploy/azure/main.bicep --outfile deploy/azure/azuredeploy.json
```
