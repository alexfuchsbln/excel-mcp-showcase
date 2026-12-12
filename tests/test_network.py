"""No network service, no outgoing connections: the code imports no network modules."""
import re
from pathlib import Path

import pytest

NET = re.compile(r"^\s*(?:import|from)\s+(socket|ssl|urllib|http|requests|httpx|aiohttp|ftplib|smtplib|websockets?)\b", re.M)


@pytest.mark.parametrize("path", sorted((Path(__file__).parent.parent / "src").rglob("*.py")), ids=lambda p: p.name)
def test_no_network_imports(path):
    assert NET.findall(path.read_text(encoding="utf-8")) == []
