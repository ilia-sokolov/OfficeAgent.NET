"""The OfficeAgent MCP server, packaged so pip and uv can install it without .NET.

The executable comes from officeagent-engine, the platform wheel of the same release, which
this package depends on; this package only finds it and starts it.
"""
from pathlib import Path

__version__ = "__VERSION__"


def executable() -> Path:
    """The path of the bundled server executable."""
    from officeagent_engine import executable as engine_executable

    return engine_executable()
