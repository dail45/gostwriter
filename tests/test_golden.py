"""Golden snapshot tests: generated documents must stay byte-identical (after normalization).

Regenerate intentionally with:  python tests/golden/regenerate.py [case ...]
"""

from __future__ import annotations

import difflib
from pathlib import Path

import pytest

from tests.golden.cases import CASES
from tests.golden.normalize import part_to_filename, snapshot_case

SNAPSHOT_DIR = Path(__file__).resolve().parent / "golden" / "snapshots"
MAX_DIFF_LINES = 80


@pytest.mark.parametrize("case", sorted(CASES))
def test_golden_case(case: str) -> None:
    case_dir = SNAPSHOT_DIR / case
    assert case_dir.is_dir(), f"No snapshots for case {case!r}; run: python tests/golden/regenerate.py {case}"

    actual = snapshot_case(case)
    expected_files = {p.name: p for p in case_dir.iterdir() if p.is_file()}
    actual_files = {part_to_filename(part): part for part in actual}

    problems: list[str] = []
    for fname in sorted(expected_files.keys() - actual_files.keys()):
        problems.append(f"MISSING part (in snapshot, not generated): {fname}")
    for fname in sorted(actual_files.keys() - expected_files.keys()):
        problems.append(f"EXTRA part (generated, not in snapshot): {fname}")

    for fname in sorted(expected_files.keys() & actual_files.keys()):
        part = actual_files[fname]
        exp_text = expected_files[fname].read_text(encoding="utf-8")
        if exp_text == actual[part]:
            continue
        diff = list(
            difflib.unified_diff(
                exp_text.splitlines(),
                actual[part].splitlines(),
                fromfile=f"snapshot/{case}/{fname}",
                tofile=f"actual/{case}/{part}",
                lineterm="",
                n=2,
            )
        )
        shown = diff[:MAX_DIFF_LINES]
        more = f"\n... ({len(diff) - MAX_DIFF_LINES} more diff lines)" if len(diff) > MAX_DIFF_LINES else ""
        problems.append(f"DIFFERS: {part}\n" + "\n".join(shown) + more)

    if problems:
        pytest.fail(f"Golden mismatch in case {case!r}:\n\n" + "\n\n".join(problems), pytrace=False)
