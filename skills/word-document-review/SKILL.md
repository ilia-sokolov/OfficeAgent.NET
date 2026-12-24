---
name: word-document-review
description: Review and edit existing Word documents (.docx) through OfficeAgent MCP tools with tracked changes, comments, revision decisions, table updates, footnotes, page-layout changes or visual inspection of proposed edits with rendering tools. Use when a user asks to revise, redline, mark up, or resolve review state in an existing Word file. Do not use for read-only extraction, summarization, or creating a new document.
---

# Reviewing an existing Word document

## Choose the route before opening the file

Use the server workflow below for an MCP request, a registered document, or a file available through the host's storage or session connection. Keep that boundary even when Python is available. If the required connection is missing, report that before proceeding.

For an authorised local DOCX in a Python workflow, follow the [Python tracked changes guide](https://ilia-sokolov.github.io/officeagent-python/word-tracked-changes/) or the installed `docx-tracked-changes` skill instead. For a local shell workflow, check the [CLI commands](https://ilia-sokolov.github.io/OfficeAgent.NET/cli/). Preserve prior reviews, preview the proposed changes, respect approval requirements and verify the saved copy in either workflow.

## How is the document reaching the server?

Look at what `list_connections` returns, or at the tools you have. This decides everything
that follows, and getting it wrong is the most common way a session falls apart.

| What you see | What it means | Use |
| --- | --- | --- |
| A connection with `provider: "filesystem"`, `"sharepoint"`, `"imanage"`, `"googledrive"`, `"box"`, `"azureblob"` or `"amazons3"` | The document is in storage the host controls | Address it by `(connectionId, documentId)`. Edits save in place. |
| A connection with `provider: "session"` | The server holds documents in memory for this session | Same `(connectionId, documentId)` loop. `import_document_content` to put a document in, `export_document_content` once at the end. |
| Only `*_content` tools, no connections | Nothing is stored anywhere | `create_document_content` / `edit_document_content`, which carry the document as base64 both ways. |

### Prefer a handle to the bytes

If both a session connection and the `*_content` tools are available, use the session
connection for anything beyond a single edit.

Chaining `edit_document_content` calls means passing the whole document back as base64 to
make the second edit — which requires reproducing several thousand characters exactly. That
does not survive contact with reality: a single wrong character makes the content stop
being a readable package, and every call after it fails on a copy you cannot repair,
because your copy *is* the damaged one. Retrying sends the same damaged string again.

In an exploratory multi-step run, the session route completed while the inline route failed
after the model altered the base64. Treat this as a routing lesson, not a performance
benchmark: use a stable document id when the task needs more than one edit.

So: `import_document_content` once, edit by id as many times as you need,
`export_document_content` once at the end. Reach for `edit_document_content` only when the
whole job is a single self-contained call.

If you find yourself about to paste a long base64 string into a tool call, stop — that is
the moment to import the document and switch to ids.

## The loop

**inspect → find → preview → apply → export**

### 1. Inspect

`inspect_document` returns the outline, the paragraphs with their ids and `location`
(`body`, `header`, `footer`, `footnote`, `endnote`), the content controls, the styles, a
`snapshot` etag, and `nodes` — tables, images, revisions, comments, notes, document
properties.

Read the nodes before proposing anything. On a document under review they carry the state
that decides what the user actually wants:

- `kind: "revision"` — pending tracked changes, each with author and date, under paths like
  `ins#7`, `del#7`, `markIns#7` (a paragraph split), `rowIns#7`, `runFormat#7`.
- `kind: "comment"` — each comment with its author, its text, whether it is resolved, and
  which comment it replies to.
- `kind: "table"` / `"note"` / `"image"` — addressable structures.
- `kind: "sensitivityLabel"` — the document's Microsoft Purview label. No operation changes
  it, and saving keeps it.

On a large document use `fidelity: "outline"` or `"structure"` first and only pull
`"content"` for the part you need. Page with `paragraphOffset` / `paragraphLimit`.

**Read the open comments before editing a document under review.** They usually say what
the edit should be, and answering one is often more useful than guessing at the text.

### 2. Find

`find_in_document` returns content-verified anchors — `paraId`, `expect`, `occurrence`, and
`location`. Use it rather than composing an anchor yourself. `location` matters: identical
text in a header and in the body are different places, and only the anchor tells them apart.

Alternatively, in `edit_document` and `edit_document_content`, a target may name text
directly as `{ "find": "Acme Corp" }` and the server resolves it. That saves a round trip.
If the text matches more than once the call fails and lists each candidate — re-issue with
`{ "find": "Acme Corp", "match": 2 }` (zero-based), or use more surrounding text. Never
guess a match index; use one the error listed.

When the user means every occurrence - rename a party throughout - use
`{ "find": "Acme Corp", "match": "all" }`. The operation is repeated for each match,
including those in headers, footers and notes. `find` ignores case and matches inside
words unless the target adds `"caseSensitive": true` or `"wholeWord": true`.

If the user describes the document rather than naming its file ("the Fabrikam NDA"),
find it with `list_documents` and pass the `source` it returns to `open_document`. Ask
when several match.

### 3. Preview

`preview_plan` runs the whole plan and reports what would change, writing nothing. Use it
when the plan is speculative, touches many places, or was built from text you inferred
rather than looked up. Skip it for a single edit you are confident of — it costs a round
trip.

### 4. Apply

`apply_plan` applies the complete plan in memory before it asks the provider to save. A
validation or operation-conflict failure has `writeOutcome: "notWritten"`, so you never get
a document containing only half the plan. A provider can still fail after accepting the
finished bytes: `writeOutcome: "unknown"` means the output may exist, and
`"writtenNotRegistered"` means it exists but its registration failed. In either case, keep
`possibleOutput`, do not retry blindly, and ask the host or operator to reconcile the named
output and `expectedSha256`.

Put related edits in one plan rather than one call per edit. It is faster, and it means the
document is never in a half-edited state.

Copy the `snapshot` from inspect into the plan as
`"snapshot": { "eTag": "<snapshot>" }`. It detects the document changing under you between
inspect and apply.

### 5. Export

Only for a session connection: `export_document_content` once, at the end, so the host can
save or deliver the result. Do not export between edits — each export spends the whole
document in context for nothing. Documents in a session connection are gone when the server
stops, so say so if the user might expect the file to be saved somewhere.

For a connection backed by storage there is nothing to export: `apply_plan` already wrote
the file where it lives.

## Make review edits explicitly tracked

An omitted `mode` inherits the MCP connection's `DefaultChangeMode`. That connection
default may be `Direct`, especially when one connection handles both Word documents and
PowerPoint decks. For a reviewable Word edit, pass `"mode": "Tracked"` on every
operation that supports `mode`; do not rely on the connection default. This applies to
text changes, insertions, deletions, formatting, table and image edits, breaks, and notes.
Image resizing is the exception: WordprocessingML cannot represent a drawing-extent revision,
so a resize requested in tracked mode is applied directly and must be called out to the user.
Pass `"mode": "Direct"` only when the user has asked to change the document outright.

A deck (`.pptx`) has no revision vocabulary at all and refuses `"mode": "Tracked"`. Use
`Direct` there and tell the user that deck edits cannot be redlined; add a comment if the
change needs flagging.

### Mark only the words that change

A tracked `changeText` marks the whole `expect` as deleted and the whole `with` as
inserted. Add `"granularity": "Minimal"` so the redline keeps the words the two share at
the start and end and marks only the rest:

```json
{ "op": "changeText",
  "target": { "paraId": "w14:...", "expect": "Either party may terminate on 60 days' written notice" },
  "with": "Either party may terminate on 90 days' written notice",
  "mode": "Tracked", "granularity": "Minimal" }
```

The reviewer sees ~~60~~ 90 rather than a retyped clause, and adding words to a sentence
is a pure insertion. Words are split on whitespace and compared exactly. When the words to
delete carry different formatting, the whole `expect` is marked instead and the change
carries a `warning` saying so. The preview's `before` and `after` show what will be marked.

### Translate a paragraph and keep its formatting

A paragraph whose words differ in formatting has a `markedText` in `inspect_document`,
such as `Payment is due within <1>30 days</1> of invoice.` Rewrite it keeping each
`<n>…</n>` around the words that should carry that formatting, and send it as `withMarked`
with `expect` set to the paragraph's full text. A paragraph without `markedText` takes a
plain `with`.

Reviewing an existing redline:

```json
{ "op": "revision", "target": { "kind": "revision", "path": "all" }, "action": "Accept" }
{ "op": "revision", "target": { "kind": "revision", "path": "author:Jane Doe" }, "action": "Reject" }
```

`all` takes every revision; `author:<name>` takes one person's, which is how a document gets
cleared one reviewer at a time. A named path like `ins#7` addresses exactly one.

Comments are a conversation, not a write-only log:

```json
{ "op": "comment", "target": { "kind": "comment", "path": "comment#1" }, "action": "Reply", "text": "Confirmed with legal." }
{ "op": "comment", "target": { "kind": "comment", "path": "comment#1" }, "action": "Resolve" }
```

## When something fails

The server answers with a stable code. Each one has a specific recovery — retrying the same
call is almost never it.

| Code | What happened | Do this |
| --- | --- | --- |
| `expect-mismatch` | The text at that anchor is not what the plan expected — the document moved on | Re-inspect or re-find that operation's target, then re-issue. Do not force it. |
| `stale-snapshot` | The document changed since you inspected it | Re-inspect and rebuild the plan against the new snapshot. |
| `ambiguous-anchor` | The text matches several places | Re-issue with the `match` index the error listed, or more surrounding text. |
| `anchor-not-found` | Nothing matches | Check the wording against `inspect_document`. Re-sending the same text will fail identically. |
| `invalid-operation` | The operation is structurally wrong — an empty `expect` against a paragraph with text, a `format` with no properties, a deck asked for `Tracked` | Read the message; it names the specific problem. |
| `unsupported-operation` | The verb does not exist for this format — `revision`, `setProperty`, `pageSetup`, `insertBreak`, `note` on a deck | Do not translate it into something else silently. Tell the user this format cannot do it. |
| `requires-renderer` | Needs pagination or field recalculation | Use render tools for visual inspection when available. Ask for Word to update fields or confirm exact pagination. |
| `operation-conflict` | Two operations target one location in a plan | Merge them, or apply in separate plans. |
| `revision-overlap` | The edit spans somebody else's pending tracked change | Resolve that revision first with a `revision` operation if the user asks, or target a span wholly inside or outside it. Never resolve it as a side effect. |
| `encrypted-document` | The file is protected by a sensitivity label or a password | OfficeAgent does not decrypt. Tell the user and ask for an unprotected copy. |
| `version-conflict` | The stored document changed since you opened it | Re-open and rebuild. Someone else may be editing it. |
| `invalid-argument` on `contentBase64` | The content did not arrive intact | Your copy is damaged; re-sending it fails the same way. Import the document by handle instead. |
| `io-error` | The file could not be read or written | Usually open in Word. Tell the user to close it. |
| `not-found` / `access-denied` | The id does not resolve, or is outside the connection | Do not retry with a path — ids are provider-assigned. |
| `outcome-unknown` | A storage write began but the provider could not confirm its outcome | Do not retry or report the document unchanged. Give `possibleOutput` to the host/operator to reconcile first. |
| `registration-failed` | The bytes were written but the output registration failed | Do not write again. Reconcile the named output and `expectedSha256`, then register or deliver it. |
| `write-rejected` | Storage definitely refused the write | Nothing was written; correct the storage condition before retrying. |
| `cancelled` | The call was cancelled before a storage write began | Nothing was written. Confirm the request is still wanted before starting again. |
| `connection-forbidden` | Host policy denied this connection capability | Do not try another id or path. Ask the host to grant the required capability or choose an authorized connection. |

For every apply result, read `writeOutcome`. Only `notWritten` proves storage was unchanged;
`committed` identifies the saved result, and the two uncertain outcomes require reconciliation.

## What this cannot do

Be straight with the user about these rather than approximating:

- **Visual review.** When available, use `render_document` for the current page and
  `render_preview` with the same plan and `pages="changed"` for proposed edits.
  Inspect the images for overflow and split rows. Check for omitted pages.
  Structural preview alone cannot verify layout. Use Word for exact pagination,
  table-of-contents updates and field values.
- **This skill is for Word.** OfficeAgent also edits decks and workbooks, but review
  state - tracked changes and comment threads - is Word's.
- **Decks cannot be redlined.** PresentationML has no revision model.
- **A note's number is Word's.** Never type a superscript number into the text — add a real
  footnote and Word renumbers the rest.
- **List numbers are Word's too.** Use `format` with `listStyle`; typing "1." into the text
  produces "1. 1." once Word draws its own.

## A worked example

The user says: *"Open contract.docx, change the payment terms from 30 to 45 days, and flag
the liability cap for legal."*

1. `list_connections` → `documents` (filesystem).
2. `open_document("documents", "contract.docx")` — registers and inspects in one call.
3. Read the paragraphs and the `nodes`. Note any existing comments and revisions.
4. `find_in_document("thirty days")` → one hit, `location: "body"`.
5. One plan, applied once:

```json
{ "snapshot": { "eTag": "<from inspect>" },
  "operations": [
    { "op": "changeText",
      "target": { "paraId": "w14:...", "expect": "thirty days", "occurrence": 0 },
      "with": "forty-five days",
      "mode": "Tracked" },
    { "op": "comment",
      "target": { "paraId": "w14:...", "expect": "liability cap" },
      "text": "Legal to confirm the cap before signature.",
      "author": "Reviewer", "initials": "RV" }
  ] }
```

6. Report: the term is now a tracked change awaiting review, and a comment is on the
   liability cap. The file was saved in place.

The edit uses `mode: "Tracked"` explicitly, so it remains reviewable even when the
connection default is `Direct`. Both changes are in one plan, so the document is never
left half-changed.
