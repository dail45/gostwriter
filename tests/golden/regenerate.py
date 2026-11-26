"""Regenerate golden snapshots.

Usage (from repo root):
    python tests/golden/regenerate.py [case ...] [--out DIR]

Writes ``<out>/<case>/<part path with / -> __>.xml``.  Default out dir is
``tests/golden/snapshots``.
"""

from __future__ import annotations

import shutil
import sys
from pathlib import Path

_ROOT = Path(__file__).resolve().parents[2]
for _p in (str(_ROOT / "src"), str(_ROOT)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

from tests.golden.cases import CASES  # noqa: E402
from tests.golden.normalize import part_to_filename, snapshot_case  # noqa: E402

SNAPSHOT_DIR = Path(__file__).resolve().parent / "snapshots"


def regenerate(names: list[str], out_dir: Path = SNAPSHOT_DIR) -> None:
    for name in names:
        parts = snapshot_case(name)
        case_dir = out_dir / name
        if case_dir.exists():
            shutil.rmtree(case_dir)
        case_dir.mkdir(parents=True)
        for part, text in parts.items():
            (case_dir / part_to_filename(part)).write_text(text, encoding="utf-8", newline="\n")
        print(f"{name}: {len(parts)} parts")


def main(argv: list[str]) -> int:
    args = list(argv)
    out_dir = SNAPSHOT_DIR
    if "--out" in args:
        i = args.index("--out")
        out_dir = Path(args[i + 1]).resolve()
        del args[i : i + 2]
    names = args or list(CASES)
    unknown = [n for n in names if n not in CASES]
    if unknown:
        print(f"Unknown case(s): {', '.join(unknown)}. Available: {', '.join(CASES)}", file=sys.stderr)
        return 2
    regenerate(names, out_dir)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
