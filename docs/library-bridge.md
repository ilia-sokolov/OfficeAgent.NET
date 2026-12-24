# Library bridge

`officeagent-mcp --bridge --contract=0.2` runs the engine as a library behind a line protocol, for a client in
another language. The [`officeagent` Python package](https://github.com/ilia-sokolov/officeagent-python)
is that client: it starts the engine from the `officeagent-engine` wheel and exposes these
operations as Python methods. The bridge is not MCP. It has its own operations, shaped for a
program rather than a model, and its own versioned contract.

The bridge ships in the same executable as the MCP server, so one engine wheel serves the MCP
launcher and the library, and a fix reaches both in the same release.

## Protocol

| | |
| --- | --- |
| Start | `officeagent-mcp --bridge --contract=0.2` for calculation or `officeagent-mcp --bridge` for legacy 0.1 |
| Transport | JSON-RPC 2.0 over stdin and stdout, one message per line, UTF-8. Nothing else is written to stdout; logs go to stderr. |
| Concurrency | One request at a time per process. Each reply is sent before the next request is read. Run more processes for parallel work. |
| End | Close stdin. The process exits and its open documents are discarded. |

```json
{"jsonrpc":"2.0","id":1,"method":"hello","params":{"client":"my-client","clientVersion":"0.2.0"}}
{"jsonrpc":"2.0","id":1,"result":{"engineVersion":"1.5.0","contractVersion":"0.2.0","contractSha256":"…","platform":"win-x64","formats":["word","powerpoint","excel"]}}
```

Call `hello` first and check `contractVersion`. The 1.5.0 executable reports the SHA-256 of
[its original contract](https://github.com/ilia-sokolov/OfficeAgent.NET/blob/v1.5.0/docs/library-contract.json)
with LF line endings. That file omitted `--contract=0.2` in `protocol.start`. The
[current contract](library-contract.json) corrects the command, so its digest changes even
though the schemas are identical. Match the hash to the exact engine release.

### Errors

A refusal is a JSON-RPC error. `data.code` is a wire error code and `data.details`, when
present, carries the specifics, such as a validation report.

| JSON-RPC code | When |
| --- | --- |
| `-32600` | A message with no method (`data.code` is `invalid-request`) |
| `-32601` | Unknown method (`unknown-operation`) |
| `-32602` | Params that cannot be read as the operation's schema, including unknown members (`invalid-json`) |
| `-32000` | Everything else: validation failures, a missing file or handle, a refused save, an unreadable package |

The contract lists every code an operation can return under `errorCodes`.

## Operations

| Operation | Does |
| --- | --- |
| `hello` | Returns the engine and contract versions |
| `capabilities` | Formats, plan operations and change modes this engine supports |
| `open` | Opens a document from a local path or base64 bytes and returns a handle. Writes nothing. |
| `close` | Frees a handle; unsaved changes are discarded |
| `inspect` | The document's structure: paragraphs, slots, tables, slides, sheets and anchors |
| `find` | Text hits with their anchors and context |
| `preview` | Validates a plan and reports what it would change. Changes nothing. |
| `apply` | Applies a plan in memory, all or nothing |
| `calculate` (0.2) | Applies edits and calculates supported Excel formulas in memory. Check `report.calculation` before saving. |
| `save` | Writes the document to its own path or a new one (see below) |
| `toBytes` | The document's current bytes as base64 |
| `refresh` | Updates a Word report or deck from the workbook cells its bindings name |
| `compare` | Differences between two Word documents, with a tracked plan when the comparison is complete |
| `templateDiscover` | A template's slots, repeating rows and media slots |
| `templatePreview` | Validates a template batch and returns a token bound to the template and batch |
| `templatePopulate` | Fills a template once per item and writes the outputs, all or nothing |
| `mergePreview` | Previews joining Word documents and returns a hash-bound merge plan |
| `merge` | Joins the previewed documents and writes the result |

Plans use the [document plan](document-plans.md) operations; their schemas are under
`planOperations` in the contract. Where a plan takes a target, the bridge also accepts
`{"find": "text", "match": 0 | "all", "caseSensitive": false, "wholeWord": false}` and resolves
it against the open document: text that is not there is refused with `anchor-not-found`, and
text found more than once without `match` is refused with `ambiguous-anchor`.

Edits are direct unless the document was opened with `trackChanges: true`, which makes Word
edits tracked revisions under the `author` given at open. PowerPoint and Excel edits are always
direct; a tracked edit to them is refused.

## Saving safely

`open` records the file's SHA-256. Every write then follows these rules:

- **A file changed on disk is not overwritten.** `save` to the document's own path re-hashes the
  file and refuses with `version-conflict` if it no longer matches. Save to a new path instead.
- **An existing file is not replaced by accident.** `save` to another path, `templatePopulate`
  and `merge` refuse an existing destination with `already-exists` unless `overwrite` is set.
- **A write is never partial.** The bytes go to a temporary file beside the destination
  (`.~officeagent-*.tmp`), which is renamed over it after one last hash check.
- **A batch is all or nothing.** `templatePopulate` validates every item first and refuses the
  whole batch if any item is invalid, so a refused batch writes no file.

Just before each write the engine sends a notification:

```json
{"jsonrpc":"2.0","method":"writing","params":{"handle":"d1","path":"C:\\work\\contract.docx","expectedSha256":"…","previousSha256":"…"}}
```

If the reply to that request never arrives, because the process was killed or the machine
stopped, the client cannot know from the protocol whether the write happened. It hashes the file
instead: `expectedSha256` means the write committed, `previousSha256` (or no file, when there was
none) means nothing was written, and anything else means the file changed for another reason.
The Python package does this in `officeagent.reconcile()`. If the process stops before a
`writing` notification, nothing was written.

A successful `save` reports `sha256`, `previousSha256`, `size` and `writeOutcome`, one of
`committed`, `notWritten`, `writtenNotRegistered` or `unknown`.

## The contract

[`library-contract.json`](library-contract.json) is generated from the bridge's operation
classes by `tools/OfficeAgent.ApiDocs`, together with the C# API reference and the wire
contract, and CI fails when the committed file differs from the generated one. It holds each
operation's params and result schemas, the `writing` notification, the error codes and the plan
operation schemas. Clients generate their types from it.

The contract is versioned on its own, starting at 0.1.0, and is not covered by the
[1.x compatibility promise](compatibility.md) while it is 0.x: a minor version may change it. A
client should explicitly support each 0.x minor version it uses. Python 0.2 supports
both 0.1 and 0.2 and checks the engine capabilities before calculating.

## Excel calculation in contract 0.2

Launch the local executable with `--bridge --contract=0.2` and check the version
returned by `hello`. Older executables may ignore the flag and answer 0.1.
Plain `--bridge` keeps the original 0.1 operations and contract hash for older clients.

Check `capabilities.formulaCalculation` before using `calculate`. Pass an Excel
handle and a plan, including an empty operations array to recalculate without edits.
The operation applies the plan and updates supported formula caches in memory.
Check `committed`, then read `report.calculation`. A committed result can still
have skipped cells, formula errors or a circular reference. Skipped caches may be
stale. Check every outcome before using totals. Call `save` separately to persist
the workbook. Ordinary edits continue to leave recalculation to Excel.

## What each format supports

| Job | Word | PowerPoint | Excel |
| --- | --- | --- | --- |
| Find text | Yes | Yes | Yes, displayed or raw cell values |
| Change text | Yes, tracked or direct | Yes, direct only | `setCell` value or formula |
| Fill named fields | Content controls, bookmarks | Shape names | No |
| Tables | Fill, insert and remove rows and columns, merge cells | Fill, insert and remove rows and columns | Append rows to an Excel table (none with a totals row) |
| Calculate formulas | No | No | Supported functions with contract 0.2 |
| Charts | No | Insert, update, replace data | No |
| Comments | Add, reply, resolve | Add, resolve | Legacy cell notes, add and remove |
| Tracked changes | Yes | Refused | Refused |
| Template batch with preflight | Yes, scalar slots and repeating rows | Scalar slots only | No |
| Refresh from a workbook | Content controls, tables | Text boxes, tables, charts | The data source |
| Compare and merge | Yes | No | No |
