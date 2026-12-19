"""Entry point for the isolated, app-local Origin MCP on Windows."""
import runpy
import site
from pathlib import Path

site.addsitedir(str(Path(__file__).resolve().parent / "site"))
runpy.run_module("origin_pro_mcp.server", run_name="__main__")
