"""The server imports ``mcp.server.fastmcp``, which exists only in mcp 1.x."""
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent


def test_mcp_is_capped_below_2_everywhere():
    pyproject = (REPO_ROOT / "pyproject.toml").read_text(encoding="utf-8")
    requirements = (REPO_ROOT / "requirements.txt").read_text(encoding="utf-8")
    assert '"mcp>=1.0.0,<2"' in pyproject
    assert "mcp>=1.0.0,<2" in requirements.split()
