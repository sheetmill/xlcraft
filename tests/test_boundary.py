"""The package uses its siblings' public names only."""

import ast
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SIBLINGS = ("xlio", "xlrecalc", "xlformat")


def _sources():
    for folder in ("src", "tests", "capture"):
        yield from sorted((ROOT / folder).rglob("*.py"))


@pytest.mark.parametrize("path", list(_sources()), ids=lambda p: str(p.relative_to(ROOT)))
def test_no_private_sibling_names(path):
    tree = ast.parse(path.read_text(encoding="utf-8"))
    found = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            modules = [a.name for a in node.names]
        elif isinstance(node, ast.ImportFrom) and node.module:
            modules = [node.module] + [f"{node.module}.{a.name}" for a in node.names]
        elif isinstance(node, ast.Attribute) and isinstance(node.value, ast.Name):
            modules = [f"{node.value.id}.{node.attr}"]
        else:
            continue
        for module in modules:
            parts = module.split(".")
            if parts[0] in SIBLINGS and any(
                p.startswith("_") and not p.endswith("__") for p in parts[1:]
            ):
                found.append(f"{node.lineno}: {module}")
    assert not found, found
