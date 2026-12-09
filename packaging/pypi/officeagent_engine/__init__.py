"""The OfficeAgent engine: one platform's self-contained executable, with no .NET install.

Installed as a dependency of officeagent (the Python library) and officeagent-mcp (the MCP
server launcher), so an environment holds one copy of the executable whichever of them it uses.
This package only finds the executable; the two packages that depend on it start it.
"""
import sys
from pathlib import Path

__version__ = "__VERSION__"


def executable() -> Path:
    """The path of the bundled engine executable."""
    name = "officeagent-mcp.exe" if sys.platform == "win32" else "officeagent-mcp"
    return Path(__file__).resolve().parent / "bin" / name
