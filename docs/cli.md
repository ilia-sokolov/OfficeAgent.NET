# Command line

`officeagent` edits existing Word, PowerPoint and Excel files from a terminal, a script or a
coding agent's shell. It runs the same engine as the MCP server and the library bridge, on local
files, with no server and no configuration.

## Install

| You have | Run |
| --- | --- |
| Python 3.10 or later | `pip install officeagent`, then `officeagent ...` (or `uvx officeagent ...`) |
| The MCP server installed (`officeagent-mcp`, the .NET tool or a standalone download) | `officeagent-mcp cli ...` |

Both run the same commands. The examples below use `officeagent`. Run `officeagent --version` to print the version, or `officeagent --help` to list the commands.

## Common jobs

```bash
# Change a term as a tracked change, into a new file
officeagent replace contract.docx "30 days" "45 days" --all --track --author "Legal" -o contract-v2.docx

# Fill a company template's fields
officeagent fill letter.dotx --set ClientName="Northwind" --set Date=2026-12-08 -o letter.docx

# Comment on a clause, in place
officeagent comment contract.docx "indemnify" "Check with Legal." --in-place

# Refresh a monthly report from this month's workbook
officeagent refresh report.docx numbers.xlsx -o report-december.docx

# See what a plan would change, then apply it
officeagent preview deck.pptx plan.json
officeagent apply deck.pptx plan.json -o deck-updated.pptx
```

## Commands

| Command | What it does |
| --- | --- |
| `inspect FILE` | Paragraphs with their ids, fields, tables, sheets and slides. |
| `find FILE TEXT` | Where the text occurs. `--whole-word`, `--case-sensitive`, `--regex`. |
| `replace FILE FIND WITH` | Replaces text. Refused when the text occurs more than once unless `--all` is given. `--track` makes it a tracked change; `--author NAME` names its author. |
| `comment FILE FIND TEXT` | Adds a Word comment on the text. `--author NAME`. |
| `fill FILE --set FIELD=VALUE ...` | Fills content controls by their tag. `inspect` lists the tags. |
| `apply FILE PLAN.json` | Applies a plan from a file, or from stdin with `-`. `--track`, `--author NAME`. |
| `preview FILE PLAN.json` | What `apply` would change. Writes nothing. |
| `refresh DOC WORKBOOK` | Updates a bound Word report or PowerPoint deck from the workbook ([report refresh](report-refresh.md)). |
| `compare OLD NEW` | Differences between two Word documents. |
| `create OUT` | A new blank document, or one from `--template FILE`. Refuses an existing `OUT`. |
| `list FOLDER` | The Word, PowerPoint and Excel files in a folder. `--recursive`. |
| `templates FOLDER` | The `.dotx`, `.potx` and `.xltx` templates in a folder, to `create --template` or `fill` from. `--recursive`. |
| `ops [NAME]` | The plan operations, or one operation's fields. |

Plans are the same JSON as in the MCP `edit_document` tool and the C# API: an object with
`operations`, or the array of operations alone. See [document plans](document-plans.md).

## Writing safely

- A command that writes needs `-o OUT` for a new file or `--in-place` to change the file itself.
  Without either it stops with a usage error and writes nothing.
- `--dry-run` on any writing command shows the changes and writes nothing.
- A plan is checked as a whole before anything is written. If any operation is refused, the file
  is left as it was.
- `--in-place` refuses a file that changed on disk after it was read. `-o` refuses an existing
  file.
- A file is written to a temporary file beside it, then renamed into place.
- A template saved under a document extension (`letter.dotx` to `-o letter.docx`) is saved as a
  document, so Word opens it. The reverse also holds.

## Output and exit codes

By default each command prints a short summary for a person. `--json` prints one JSON object on
stdout instead, for scripts and agents. Errors go to stderr as one JSON object:

```json
{"code":"anchor-not-found","message":"...","exitCode":1,"details":{...}}
```

| Exit code | Meaning |
| --- | --- |
| 0 | Done. |
| 1 | Refused: the plan or the text did not fit the document. Nothing was written. |
| 2 | Usage: a command, option or argument is wrong. Nothing was written. |
| 3 | Unreadable: the file is missing, encrypted, macro-enabled, damaged or not an Office file. |
| 4 | Failed: the write failed or was refused (the destination exists, or the file changed on disk). |
| 5 | Outcome unknown: the process stopped during a write. Check the file before retrying. |

The error codes are those in [troubleshooting](troubleshooting.md).
