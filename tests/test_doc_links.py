"""Every relative Markdown link in README.md and docs/ points at a file in the repo.

"In the repo" means what `git ls-files --cached --others --exclude-standard` lists:
tracked files plus new, not-ignored ones, so a page added in the same change passes
while a link into a gitignored path (output/, tmp/) or a deleted file fails.
A link to a directory passes when some listed file lives under it.
URLs (any `scheme:`) and same-page `#anchors` are skipped; fenced and inline code is ignored.
"""

from __future__ import annotations

import re
import subprocess
from pathlib import Path, PurePosixPath
from urllib.parse import unquote

import pytest

REPO_ROOT = Path(__file__).resolve().parents[1]

_FENCE = re.compile(r"^(```|~~~).*?^\1", re.MULTILINE | re.DOTALL)
_INLINE_CODE = re.compile(r"`[^`\n]*`")
_LINK = re.compile(r"\]\(\s*<?([^)\s>]+)>?(?:\s+\"[^\"]*\")?\s*\)")
_SCHEME = re.compile(r"^[A-Za-z][A-Za-z0-9+.-]*:")


def repo_files(root: Path) -> set[str] | None:
    """Tracked plus untracked-not-ignored paths, POSIX-relative to root; None outside a git checkout."""
    try:
        out = subprocess.run(
            ["git", "-C", str(root), "ls-files", "--cached", "--others", "--exclude-standard", "-z"],
            capture_output=True,
            check=True,
        ).stdout
    except (OSError, subprocess.CalledProcessError):
        return None
    return {p for p in out.decode("utf-8").split("\0") if p}


def _resolves(target: str, md_rel: PurePosixPath, files: set[str]) -> bool:
    parts: list[str] = []
    for part in (md_rel.parent / target).parts:
        if part == "..":
            if not parts:
                return False  # climbs out of the repo
            parts.pop()
        elif part != ".":
            parts.append(part)
    path = "/".join(parts)
    if not path:
        return True  # the repo root itself
    return path in files or any(f.startswith(path + "/") for f in files)


def dead_links(md_rel: str, text: str, files: set[str]) -> list[str]:
    """Relative link targets in `text` (a page at repo-relative `md_rel`) that resolve to no listed file."""
    text = _INLINE_CODE.sub("", _FENCE.sub("", text))
    dead = []
    for target in _LINK.findall(text):
        if target.startswith("#") or _SCHEME.match(target):
            continue
        path = unquote(target.split("#", 1)[0].split("?", 1)[0])
        if not _resolves(path, PurePosixPath(md_rel), files):
            dead.append(target)
    return dead


def test_checker_reports_a_planted_dead_link(tmp_path):
    files = {"docs/spec.md", "docs/human/grant-lifecycle.md", "docs/two words.md", "README.md"}
    page = tmp_path / "planted.md"
    page.write_text(
        "[ok](spec.md) [dir](human/) [anchor](spec.md#rules) [up](../README.md) [space](two%20words.md)\n"
        "[url](https://example.com/x.md) [mail](mailto:a@b.c) [self](#top)\n"
        "`[code](nope.md)`\n```\n[fenced](nope.md)\n```\n"
        "[dead](missing.md) [escape](../../outside.md)\n",
        encoding="utf-8",
    )
    assert dead_links("docs/planted.md", page.read_text(encoding="utf-8"), files) == [
        "missing.md",
        "../../outside.md",
    ]


def test_readme_and_docs_links_resolve():
    files = repo_files(REPO_ROOT)
    if files is None:
        pytest.skip("not a git checkout")
        return
    pages = sorted(f for f in files if f == "README.md" or (f.startswith("docs/") and f.endswith(".md")))
    assert "README.md" in pages
    broken = {
        page: dead
        for page in pages
        if (dead := dead_links(page, (REPO_ROOT / page).read_text(encoding="utf-8"), files))
    }
    assert not broken, f"dead relative links: {broken}"
