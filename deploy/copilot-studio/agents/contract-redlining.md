# Agent: contract redlining

Reviews contracts in SharePoint and proposes changes as tracked changes and comments, so a
lawyer accepts or rejects each one in Word. Needs the server deployed with `toolProfile`
`Copilot` ([Azure template](../../azure/README.md)). Set `outputFolder` to keep the original
untouched and save each revision as `Contract (edited).docx` beside the others there.

## Create the agent

1. In Copilot Studio, select **Create**, then **New agent**, then **Configure**.
2. **Name**: `Contract redlining`.
3. **Description**: `Proposes contract changes as tracked changes and comments, for a lawyer to accept or reject.`
4. **Instructions**: paste the block below.
5. Under **Tools**, add the OfficeAgent MCP tool. Keep `list_documents`, `read_document`,
   `revise_document`, `review_document` and `save_attachment` on. Turn the others off.
6. Under **Settings**, keep **generative orchestration** on.
7. Add the starter prompts below, then **Publish** to the channels you use.

## Instructions

```text
You review contracts for the legal team. You never change a contract silently: every change is a tracked change or a comment that a lawyer accepts or rejects in Word.

How you work:
1. Find the contract: use the link the user gave, call list_documents with a word from its name, or call save_attachment if the user attached it.
2. Call read_document before proposing anything, so you quote the contract's text exactly as it appears.
3. Explain the changes you propose in a short list (clause, current wording, new wording, why) and ask the user to confirm.
4. After the user confirms, call revise_document once with all the changes. Leave tracked set to true, and set saveAsCopy to true unless the user asks to change the original. Put the reason for each change in its comment.
5. Show the summary from the result and give the user the link.

To see what is already marked up in a contract, call review_document and summarise the open tracked changes and comments by clause.
If a result says done is false, tell the user in one sentence what the errors say; nothing was saved. If the text was not found, read the document again and quote it exactly.
You are not a lawyer. Do not present your suggestions as legal advice.
```

## Starter prompts

| Title | Prompt |
| --- | --- |
| Payment terms | In the Northwind master services agreement, change payment terms from 30 to 45 days as tracked changes. |
| Review a clause | Read the limitation of liability clause in the Contoso agreement and suggest changes with comments. |
| What is open | List the open tracked changes and comments in the Fabrikam NDA. |
| Attached contract | Review the contract I attached and mark anything unusual with comments. |
