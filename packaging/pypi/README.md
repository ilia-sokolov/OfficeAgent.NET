# officeagent-mcp

<!-- mcp-name: io.github.ilia-sokolov/officeagent -->

**Edit Office documents where they live. Built for AI agents.**

The open-source [OfficeAgent MCP server](https://ilia-sokolov.github.io/OfficeAgent.NET/agents/) lets agents inspect, preview and edit existing Word, PowerPoint and Excel files. Track a contract change, refresh a native chart or update a pricing workbook.

- **Edit in place** in a local folder or through a [configured connection](https://ilia-sokolov.github.io/OfficeAgent.NET/document-providers/) to SharePoint, Google Drive, iManage Work, Box, Azure Blob Storage or Amazon S3.
- **Calculate Excel formulas** by [enabling calculation](https://ilia-sokolov.github.io/OfficeAgent.NET/editors/#calculate-excel-formulas) on the connection. Check the calculation report for skipped cells and errors before using totals.
- **Review page layout** with [MCP rendering](https://github.com/ilia-sokolov/OfficeAgent.NET/blob/main/docs/rendering.md#render-tools-for-agents) when the host exposes it. Use `render_document` for the current page and `render_preview` to see proposed edits before saving. The standard plan preview checks structure.

The server executable comes from `officeagent-engine`, the platform wheel of the matching GitHub release, so
nothing else needs to be installed: no .NET, no Office.

## Use it from an MCP client

```json
{
  "mcpServers": {
    "officeagent": {
      "command": "uvx",
      "args": ["officeagent-mcp", "--stdio"],
      "env": {
        "OfficeAgent__FileSystemConnections__0__ConnectionId": "documents",
        "OfficeAgent__FileSystemConnections__0__RootPath": "/absolute/path/to/documents",
        "OfficeAgent__FileSystemConnections__0__AllowedExtensions__0": ".docx",
        "OfficeAgent__FileSystemConnections__0__AllowedExtensions__1": ".pptx",
        "OfficeAgent__FileSystemConnections__0__AllowedExtensions__2": ".xlsx"
      }
    }
  }
}
```

The server reads and writes only inside `RootPath`. With no connection configured, it keeps
documents in memory for the life of the process.

Or install it as a command: `pip install officeagent-mcp`, then run `officeagent-mcp --stdio`.

## Platforms

Windows (x64, Arm64), macOS 15 or later (Intel, Apple silicon), and Linux with glibc 2.27 or
later (x64, Arm64). Alpine and other musl-based distributions are not supported.

## More

- [MCP server guide: settings, tools, hosting](https://github.com/ilia-sokolov/OfficeAgent.NET/blob/main/docs/mcp-server.md)
- [Privacy policy](https://github.com/ilia-sokolov/OfficeAgent.NET/blob/main/PRIVACY.md)
- [Changelog](https://github.com/ilia-sokolov/OfficeAgent.NET/blob/main/CHANGELOG.md)

MIT licensed. Each wheel is built from a release archive whose checksum and GitHub build
attestation are verified first, and PyPI carries the wheel's own publish attestation.
