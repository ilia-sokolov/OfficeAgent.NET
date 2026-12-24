# Installing the OfficeAgent MCP server

These steps are for an AI agent, such as Cline, that sets up MCP servers for a user. OfficeAgent edits existing Word, PowerPoint and Excel files in one folder the user chooses. It runs locally over stdio and needs no API key.

For [managed documents](https://ilia-sokolov.github.io/OfficeAgent.NET/document-providers/), use an existing authorised connection. For [Excel formula calculation](https://ilia-sokolov.github.io/OfficeAgent.NET/editors/#calculate-excel-formulas), check the connection settings. For [visual rendering](https://ilia-sokolov.github.io/OfficeAgent.NET/rendering/#render-tools-for-agents), check for `render_document` and `render_preview` on a full or Edit server with a configured backend.

## 1. Ask the user for a folder

Ask which folder of documents the server may read and edit. Use an absolute path to a directory that exists, and create it if the user wants a new one. The server can reach only files inside this folder.

Do not choose the user's whole home directory or a system folder.

## 2. Pick a launch command

Check which runtime is available, in this order:

1. **uv** (`uvx --version` works): no .NET needed. Use the command `uvx` with the arguments `["officeagent-mcp", "--stdio"]`.
2. **.NET 10 or later** (`dotnet --list-runtimes` shows `Microsoft.NETCore.App 10.` or higher): run `dotnet tool install --global OfficeAgent.Mcp`, then use the command `officeagent-mcp` with the arguments `["--stdio"]`.
3. Neither: install uv from https://docs.astral.sh/uv/getting-started/installation/ and use option 1.

## 3. Add the server

Add this entry to the client's MCP settings. For Cline that is `cline_mcp_settings.json`. Replace the command and arguments with the ones chosen in step 2, and `RootPath` with the folder from step 1.

```json
{
  "mcpServers": {
    "officeagent": {
      "command": "uvx",
      "args": ["officeagent-mcp", "--stdio"],
      "env": {
        "OfficeAgent__FileSystemConnections__0__ConnectionId": "documents",
        "OfficeAgent__FileSystemConnections__0__RootPath": "/absolute/path/to/documents"
      }
    }
  }
}
```

On Windows, write the path with escaped backslashes, for example `"C:\\Users\\me\\Documents\\agent-workspace"`.

The connection accepts `.docx` files by default. If the user also wants PowerPoint or Excel, add these lines to `env`:

```json
"OfficeAgent__FileSystemConnections__0__AllowedExtensions__0": ".docx",
"OfficeAgent__FileSystemConnections__0__AllowedExtensions__1": ".pptx",
"OfficeAgent__FileSystemConnections__0__AllowedExtensions__2": ".xlsx",
"OfficeAgent__FileSystemConnections__0__DefaultChangeMode": "Direct"
```

A PowerPoint deck refuses tracked changes, so a connection that serves `.pptx` needs `Direct` as its default. Word edits on that connection are then direct unless the agent sends `"mode": "Tracked"` for an edit the user wants to review in Word.

To let the agent create new documents as well as edit existing ones, add `"OfficeAgent__AllowCreation": "true"`.

## 4. Check it works

Call the `list_connections` tool. It should return one connection, `documents`, rooted at the chosen folder. Then call `list_documents` on it to see the user's files.

If the server fails to start:

- `RootPath` must be an absolute path to a directory that exists.
- The first `uvx` run downloads the package, which can take a minute. Retry once before changing anything.
- If `officeagent-mcp` is not found after `dotnet tool install`, the .NET tools folder is not on PATH. Use the full path (`~/.dotnet/tools/officeagent-mcp`, or `%USERPROFILE%\.dotnet\tools\officeagent-mcp.exe` on Windows) as the command.

## More

- Every setting: [docs/mcp-server.md](docs/mcp-server.md)
- Other clients, HTTP hosting and SharePoint: [docs/deployment.md](docs/deployment.md)
