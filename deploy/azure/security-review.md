# Security review

The questions a security or architecture review asks about the
[Azure deployment](README.md), answered for the template as shipped. Settings named here are
template parameters unless marked as server settings.

## What runs where

| Component | Where | Holds |
| --- | --- | --- |
| OfficeAgent MCP server | Azure Container Apps, in your subscription | Nothing between calls except the registration index and the recent saves below |
| Container Apps authentication (Easy Auth) | In front of the server | Validates the caller's Entra token; refuses every call without one except `/healthz` |
| Registration index | Azure Files share, or the `registrations` Blob container with `maxReplicas` above 1 | Pairs of SharePoint drive id and item id behind each document id. No names, paths or content |
| Recent saves | Server memory, or the `registrations` Blob container under `recent-saves/` with `maxReplicas` above 1, deleted after a day | One blob per Copilot-profile save, for recognising a retried call within 15 minutes: a hash of the request, the document's version and content hash, its name, browser link and ids, the change count and the time. No content |
| Receipts | The `receipts` Blob container, with `keepReceipts` | One JSON blob per committed write: plan, input and output hashes, outcome, the signed-in user's object id and name, and the output document's id, name and version. No content |
| Logs | Log Analytics workspace, 30 days | Request lines, provider, connection id, item ids, sizes, timings and error codes. Document names and text are logged only at Debug, which the image does not enable |
| Renderer, with `rendering` | A second container app on an internal address in the same environment | Nothing between renders. Each render gets the document over https with a generated key, renders it in a fresh LibreOffice profile in the container's scratch space, returns the page images and deletes its files |
| Traces | Application Insights, with `applicationInsights` | One span per tool call: tool, connection id, outcome, error code, the user's object id. No arguments, names, text or content |

Documents are read from SharePoint into the server's memory, edited there, and written back
through Microsoft Graph. They are not written to disk, the file share or Blob Storage, except
that with `rendering` a document the agent asks to see is copied to the renderer's temporary
scratch space for the length of the render.

## Rendering

Off by default. With `rendering`, the full and Edit profiles gain `render_document` and
`render_preview`, which return page images to the model; the Copilot profile has neither. The
renderer runs LibreOffice, which parses the document, and PDFium, which parses LibreOffice's
PDF, in its own container, never in the server. Before LibreOffice starts, the renderer refuses
anything that is not the macro-free Word, PowerPoint or Excel package its name declares, and its
LibreOffice configuration turns off macros and linked content. The renderer has no Entra
identity, no Graph token and no access to storage.

The container serves many renders, so a document that compromised LibreOffice could see the
documents rendered after it on that instance. The template keeps the renderer on an internal
address and limits each instance to one render at a time. For documents from outside the
organization, a host with a container engine can run the server's `Sandbox` backend instead,
which starts a fresh container with no network for every render; see the
[renderer README](../renderer/README.md).

## Identity and access

- **Callers.** Easy Auth accepts only tokens issued by your tenant for the API app registration
  (or the extra audiences you list), in the v2 format. Who can get such a token is decided in
  Entra: turn on **Assignment required** on the enterprise application to limit it to assigned
  users and groups.
- **Documents.** The server exchanges the caller's token for a Microsoft Graph token through
  On-Behalf-Of, so every read and write happens as that user, with their SharePoint permissions.
  It never uses an application permission to reach documents. The delegated permissions are
  `Files.ReadWrite.All` and `User.Read`.
- **Connections.** With `accessRules`, Entra groups or app roles decide which connection a user
  may read and which they may also write, on top of SharePoint's own permissions. A connection
  without a rule is then closed. The templates connection is read-only whatever the user's
  rights.
- **The server's own identity.** A user-assigned managed identity. With `credentialType`
  `ManagedIdentity` it stands in for the client secret through a federated credential, so there
  is no secret to store, leak or rotate. With `ClientSecret`, the secret is a Container Apps
  secret, or a Key Vault reference with `keyVaultSecretUri`. The identity has Storage Blob Data
  Contributor on its own storage account only when Blob Storage is used, and Key Vault Secrets
  User on the named vault only.

## What an agent can and cannot do

- Every edit is validated against the document before anything is written; a plan that fails
  writes nothing. With the full tool profile, a plan must carry the snapshot of the version it
  was built against (`RequirePlanSnapshot`), so a retried call cannot apply the same change twice.
  The Copilot profile builds each plan inside the call; with `reviewBeforeSave`, nothing is saved
  until a person chooses Apply, and Apply is refused once the document has changed.
- Word edits are tracked changes by default, so a person accepts or rejects them in Word.
- New copies and new documents go to the output folder you name; nothing new is created without
  one.
- The Copilot tool profile publishes ten tools. None deletes a document. Removing a registration
  never deletes the file.
- Templates can be required to carry a Microsoft Purview sensitivity label
  (`requireSensitivityLabel`). A label is never removed or changed by an edit, and a document made
  from a template keeps the template's label.

## Network

- The server listens on HTTPS through Container Apps ingress; plain HTTP is refused.
- With `infrastructureSubnetId` it runs in your virtual network, and with `internalOnly` it has no
  public endpoint: put [API Management](apim.md) or another gateway in front. Copilot Studio and
  Microsoft 365 Copilot call the server from Microsoft's cloud, so they need a public entry
  point, through the gateway if not directly.
- Outbound, the server calls Entra ID (login), Microsoft Graph, and its own storage, Key Vault
  and Application Insights, and with `rendering` the renderer's internal address.
- The renderer accepts calls only from inside the environment and only with the key. Container
  Apps does not stop its outbound traffic; with `infrastructureSubnetId`, a network security
  group or firewall on that subnet can.
- Storage refuses public blob access and requires TLS 1.2. Private endpoints for storage are not
  created by the template.

## Records

- Each tool result carries a receipt: SHA-256 hashes of the plan, the input and the output, the
  outcome, and the user Entra validated. With `keepReceipts`, each receipt is also copied to a
  container under a time-based retention policy, so it cannot be changed or deleted until it
  expires. Lock the policy once its length is agreed.
- SharePoint's own version history and audit log record every save, as the user.

## Updates

- The image is pinned to an exact version in the `image` parameter and moves only when you
  redeploy with a new one. Release notes list every change. Downloadable builds come with
  SHA-256 checksums, a build provenance attestation and an SBOM; see
  [verify a download](../../docs/mcp-server.md#verify-a-download).
