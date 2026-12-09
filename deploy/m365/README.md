# Microsoft 365 Copilot agent

An agent for Microsoft 365 Copilot, in Microsoft 365 Agents Toolkit layout, whose one action is
your hosted OfficeAgent server. It revises Word documents with tracked changes and comments,
fills the organization's templates, builds decks and updates workbooks in SharePoint and
OneDrive, and answers with a link to each saved file.

| File | Purpose |
| --- | --- |
| `appPackage/manifest.json` | Microsoft 365 app manifest, schema 1.30 |
| `appPackage/declarativeAgent.json` | The agent: name, conversation starters, instructions, action. Schema 1.9 |
| `appPackage/ai-plugin.json` | The action: a `RemoteMCPServer` runtime at `${{OFFICEAGENT_MCP_URL}}`, tools discovered from the server. Plugin schema 2.4 |
| `appPackage/instruction.txt` | The instructions, written for the server's Copilot tool profile |
| `m365agents.yml` | Provisioning: creates the app, registers Entra single sign-on for the server, builds, validates and sideloads the package |
| `env/.env.dev` | Settings for the `dev` environment. Nothing is committed filled in |

For a contract-review-only agent built on the full tool profile, see the
[M365ContractReviewer sample](../../samples/M365ContractReviewer/).

## Before you start

- A server deployed with the [Azure template](../azure/README.md), with `toolProfile` `Copilot`
  (the default). Set `outputFolder` and `templatesFolder` there for the template and deck jobs.
- A Microsoft 365 tenant with Microsoft 365 Copilot, where your account shows **Custom App
  Upload Enabled** and **Copilot Access Enabled** in the Agents Toolkit **Accounts** pane.
- Visual Studio Code with the [Microsoft 365 Agents Toolkit](https://aka.ms/M365AgentsToolkit)
  6.12.0 or later.

## Provision and sideload

1. In `env/.env.dev`, set `OFFICEAGENT_MCP_URL` to the deployment's `serverUrl` output and
   `OFFICEAGENT_API_CLIENT_ID` to the API app's client id (the `officeagent-api` app the setup
   script created). Keep the filled-in file out of version control.
2. Open this folder in Visual Studio Code, sign in to Microsoft 365 in the **Accounts** pane, and
   select **Provision** in the **Lifecycle** pane. The toolkit writes
   `OFFICEAGENT_SSO_APPLICATION_ID_URI` into `env/.env.dev`.
3. On the API app registration, as
   [Microsoft's Entra SSO guide](https://learn.microsoft.com/microsoft-365/copilot/extensibility/plugin-authentication-entra-sso)
   describes:
   - add the `OFFICEAGENT_SSO_APPLICATION_ID_URI` value to `identifierUris`;
   - add the **Web** redirect URI `https://teams.microsoft.com/api/platform/v1.0/oAuthConsentRedirect`;
   - under **Expose an API**, add the client application `ab3be6b7-f5df-413d-ac2d-abf1e3fd9c0b`
     (the Microsoft Enterprise token store) for `access_as_user`.
4. Let the server accept that audience: run the setup script again with
   `-ExtraAudience <OFFICEAGENT_SSO_APPLICATION_ID_URI>` (`--extra-audience` in Bash), or deploy
   the template with it in `extraAudiences`.
5. In [Microsoft 365 Copilot](https://m365.cloud.microsoft/chat), open **Agents** and select
   **OfficeAgentdev**. The first call asks you to sign in.

To share it, select **Publish** in the **Lifecycle** pane; a tenant admin approves it in the
Microsoft 365 admin center.

## Troubleshooting

| Symptom | Likely cause |
| --- | --- |
| Provisioning stops at `oauth/register` | `OFFICEAGENT_MCP_URL` or `OFFICEAGENT_API_CLIENT_ID` is empty |
| Every call returns `401` | Step 3 or 4 was skipped |
| `consent-required` | An administrator has not granted the API app's Graph permissions |
| `sign-in-required` | The user's sign-in expired or needs another step; sign in again |
| The agent cannot create documents | The server has no `outputFolder` |
| `find_templates` finds nothing | The server has no `templatesFolder`, or the user cannot read it |
