# officeagent-engine

The [OfficeAgent.NET](https://github.com/ilia-sokolov/OfficeAgent.NET) engine for one platform:
the self-contained executable from the matching GitHub release, taken byte for byte from the
release archive. No .NET and no Office are needed.

You do not install this package on its own. It is the shared dependency of:

- [`officeagent`](https://pypi.org/project/officeagent/), the Python library for editing
  existing Word, PowerPoint and Excel files;
- [`officeagent-mcp`](https://pypi.org/project/officeagent-mcp/), the MCP server.

Both start this executable, so an environment that installs both holds one copy of it.
`officeagent-mcp` pins the engine of its own release exactly; `officeagent` accepts a range of
engine versions and checks the engine's contract version when it starts.
