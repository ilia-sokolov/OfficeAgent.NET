# OfficeAgent

OfficeAgent lets agents in Microsoft 365 Copilot, Copilot Studio and Azure AI Foundry change the
Word, PowerPoint and Excel files people already have, and make new ones from the organization's
templates, without breaking them.

## What it does

| Tool | Job |
| --- | --- |
| `list_documents`, `find_templates` | Find the file or template the user means in SharePoint or OneDrive |
| `read_document` | Read a document's text, a template's fields, a workbook's sheets |
| `revise_document` | Change wording and add comments in Word, as tracked changes by default |
| `review_document` | List the tracked changes and comments already in a document |
| `fill_template` | Make a new document from a template, with its fields filled |
| `build_deck` | Make a presentation, from the organization's template when there is one |
| `update_workbook` | Write values and formulas into workbook cells |
| `save_attachment` | Store a file from the chat so the other tools can use it |
| `list_connections` | Name the storage the server is set up for |

Every change is checked against the document before anything is saved. A change that does not
fit (text not found, found twice, a field the template does not have) is refused and nothing is
written. Each result carries a short summary of what changed and a link to the saved file.

## How it runs

- **In the customer's own tenant.** The organization deploys the server in its own Azure
  subscription from a published container image. There is no shared OfficeAgent service, and no
  document passes through a third party.
- **As the signed-in user.** Calls carry the user's Microsoft Entra token. The server exchanges
  it for Microsoft Graph access on that user's behalf (On-Behalf-Of), so SharePoint and OneDrive
  permissions apply as they are.
- **Permissions.** Delegated Microsoft Graph `Files.ReadWrite.All` and `User.Read`, granted by a
  tenant administrator.
- **Data.** Documents are read from and written back to the tenant's SharePoint and OneDrive,
  and pass through the server's memory while they are edited. The server stores only a
  registration index (document ids and where they are, no content) on the deployment's own
  storage. It never contacts the project. Traces and receipt copies are off unless the
  deploying administrator turns them on, and then go only to the tenant's own Application
  Insights and storage, without document content. See the
  [privacy policy](https://github.com/ilia-sokolov/OfficeAgent.NET/blob/main/PRIVACY.md).
- **Files it refuses.** Encrypted and sensitivity-label-protected files, macro-enabled files, and
  files over the configured size limit.

## Support

- Source, documentation and releases: https://github.com/ilia-sokolov/OfficeAgent.NET
- Issues: https://github.com/ilia-sokolov/OfficeAgent.NET/issues
- Security reports: https://github.com/ilia-sokolov/OfficeAgent.NET/security/policy
