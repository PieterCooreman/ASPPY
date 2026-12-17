#!/usr/bin/env python3
"""Copy the agent brief and the starter app into the package.

``pip install asppy`` must deliver what an AI agent needs offline:
``developers.md`` (printed by ``asppy-guide``) and ``www_starter`` (unpacked by
``asppy-new``). This script mirrors them into ``ASPPY/guides/`` and
``ASPPY/starter/``, which pyproject.toml declares as package data. The copies
are committed, so users never run a build step.

The HTML documentation and the prompt builders are no longer kept in this
repository: they are managed on https://asppy.org.

    python tools/sync_guides.py            # sync, report what changed
    python tools/sync_guides.py --check    # verify only, exit 1 if stale
"""
from __future__ import annotations

import argparse
import filecmp
import shutil
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
GUIDES_DIR = REPO_ROOT / "ASPPY" / "guides"

# www_starter is mirrored too, so `asppy-new myapp` can scaffold a real MVC app
# for someone who pip-installed and has no checkout. developers.md tells every
# agent to "start every new app from www_starter", so that folder has to travel
# with the package or the instruction is a dead end.
STARTER_SRC_DIR = REPO_ROOT / "www_starter"
STARTER_DST_DIR = REPO_ROOT / "ASPPY" / "starter"

# Markdown files copied from the repo root into ASPPY/guides/.
ROOT_DOCS = ("developers.md", "README.md")



def planned_copies() -> list[tuple[Path, Path]]:
    """Return the (source, destination) pairs this script is responsible for."""
    pairs: list[tuple[Path, Path]] = []

    for name in ROOT_DOCS:
        src = REPO_ROOT / name
        if not src.is_file():
            raise SystemExit(f"sync_guides: expected file is missing: {src}")
        pairs.append((src, GUIDES_DIR / name))

    if not STARTER_SRC_DIR.is_dir():
        raise SystemExit(f"sync_guides: starter folder is missing: {STARTER_SRC_DIR}")
    for src in sorted(STARTER_SRC_DIR.rglob("*")):
        if src.is_file():
            rel = src.relative_to(STARTER_SRC_DIR)
            pairs.append((src, STARTER_DST_DIR / rel))

    return pairs


def is_stale(src: Path, dst: Path) -> bool:
    """True if dst is missing or differs from src (content, not timestamps)."""
    if not dst.is_file():
        return True
    return not filecmp.cmp(src, dst, shallow=False)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(
        prog="sync_guides.py",
        description="Mirror developers.md, README.md and www_starter/ into "
                    "the package so they ship with pip install.")
    ap.add_argument("--check", action="store_true",
                    help="do not write anything; exit 1 if any packaged copy "
                         "is missing or out of date (use this in CI)")
    args = ap.parse_args(argv)

    pairs = planned_copies()
    stale = [(s, d) for s, d in pairs if is_stale(s, d)]

    # Anything in the destination that no longer has a source is orphaned -
    # e.g. a docs page that was renamed or deleted upstream.
    expected = {d.resolve() for _, d in pairs}
    orphans = []
    for root in (GUIDES_DIR, STARTER_DST_DIR):
        if not root.exists():
            continue
        for existing in root.rglob("*"):
            if existing.is_file() and existing.resolve() not in expected:
                orphans.append(existing)

    if args.check:
        if not stale and not orphans:
            print(f"sync_guides: up to date ({len(pairs)} files)")
            return 0
        for s, d in stale:
            print(f"  STALE   {d.relative_to(REPO_ROOT)}")
        for o in orphans:
            print(f"  ORPHAN  {o.relative_to(REPO_ROOT)}")
        print(f"\nsync_guides: {len(stale)} stale, {len(orphans)} orphaned. "
              f"Run 'python tools/sync_guides.py' to fix.")
        return 1

    for src, dst in pairs:
        if is_stale(src, dst):
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(src, dst)
            print(f"  updated  {dst.relative_to(REPO_ROOT)}")

    for o in orphans:
        o.unlink()
        print(f"  removed  {o.relative_to(REPO_ROOT)}")

    total_kb = sum(d.stat().st_size for _, d in pairs) / 1024
    print(f"\nsync_guides: {len(pairs)} files bundled "
          f"({total_kb:,.1f} KB), {len(stale)} updated, {len(orphans)} removed")
    return 0


if __name__ == "__main__":
    sys.exit(main())
