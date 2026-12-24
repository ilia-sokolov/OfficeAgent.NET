# Edit a chart on managed storage

Use this exercise with a disposable copy of [quarterly-review.pptx](examples/quarterly-review.pptx). It updates the existing chart in the same file. The script stops for explicit approval before replacing it.

## Rehearse on a folder connection

Save [review_chart.py](examples/review_chart.py) beside the sample in an empty folder. Use a fresh Python 3.10+ environment with no other OfficeAgent connections configured.

```sh
python -m pip install officeagent-mcp=={{version}}
python review_chart.py
python review_chart.py --review
```

The first command after installation previews the edit. The second prints the target, snapshot and proposed Q4 values, then asks for approval. Enter `APPLY` only to replace this test copy. Any other answer leaves the deck unchanged. The folder connection stores its registration index under `.officeagent`.

## Run it on SharePoint

Upload a fresh copy of the sample to an authorised test library. Use a dedicated process environment with a [configured SharePoint connection](mcp-server.md#configuration-reference). For app-only access the host supplies these variables through its secret store.

| Setting under `OfficeAgent__SharePointConnections__0__` | Value |
| --- | --- |
| `ConnectionId` | `reports` |
| `TenantId`, `ClientId` and `ClientSecret` | App registration with access to the test library |
| `AllowedExtensions__0` | `.pptx` |
| `DefaultChangeMode` | `Direct` |

Use the full stdio profile with registration enabled. Replace the example source with the test file’s actual drive ID and item ID. Keep credentials out of prompts and command arguments.

```sh
python review_chart.py --connection reports --source "driveId/itemId" --review
```

For [Google Drive or iManage Work](document-providers.md#the-providers-at-a-glance), use the configured connection ID and the provider’s source format, such as a Drive file ID or Work document ID. On Google Drive choose a PPTX file. Native Google Slides files cannot be edited this way. The Python process passes identifiers to the MCP server. The server reads and writes the document through its provider. [Optional rendering](visual-review.md) writes PNGs locally, so enable it only when that is permitted.

## Verify the save

The client registers the source, inspects the document ID, previews a snapshot-bound plan and checks the input hash again after approval. It sends `apply_plan` once with `saveMode="Replace"`. It checks `writeOutcome`, inspects the returned ID and compares the reopened bytes with the output receipt using an empty preview. Confirm the new version in storage and open **Edit Data** on slide 3 to verify Q4 revenue of 52.5 and target of 52.

If the source changed, inspect it again and obtain approval for a new preview. If a write is uncertain or the process stops, [reconcile the destination](recovery.md) before retrying.
