# Debugging shape bugs in your confidential workbook

**When to use this:** You hit a bug in `rebuild` (or any other code path) on
your real `output/<your_confidential>.xlsx`. You want Claude's help reproducing
and fixing it, without sharing the real file.

## One-shot workflow

```bash
python -m scripts.make_reproducer output/<your_confidential>.xlsx
```

Override the output directory with `--out-dir`:

```bash
python -m scripts.make_reproducer output/<your_confidential>.xlsx --out-dir some/dir
```

From Windows, through WSL: set `DISTRO` and `REPO_WSL` (the full path, without `~`) at the top of
`scripts\make_reproducer.bat`, copy it into the folder that holds the workbook, and double-click it.
It takes no arguments and expects exactly one `.xlsx` in that folder. The repo's `.venv` must already
exist. To create it, run this inside WSL from the repo root:

```bash
uv venv --python 3.14 && source .venv/bin/activate
uv pip install -e ".[dev]"
```

Outputs land as `<out-dir>/synthetic.xlsx` and `<out-dir>/fp.json`
(default `tmp/`). The synthetic workbook has the same table shapes (row counts
per Config section, named-range spans, cross-sheet formula targets) as your
real file, populated with deterministic fake data (`Person_01`, `WP_A`, fixed
dates and rates). Safe to share.

## What to send Claude

1. A description of the bug ("After rebuild, Alice is missing from Config").
2. The path to the synthetic workbook (`tmp/synthetic.xlsx`).
3. Optionally, the fingerprint JSON (`tmp/fp.json`, always written alongside).

Do NOT send the real workbook. Claude will not open it.

## Privacy guarantees

- `scripts/shape_fingerprint.py` reads only row counts, sheet names, named-range
  spans, and formula coordinates. No cell values ever leave the real file.
- `scripts/build_from_shape.py` synthesises all names and numbers
  deterministically from the fingerprint. It never receives cell values from
  your real file.
- The pipeline is guarded by `tests/test_privacy_canary.py` — seeds the
  Config sheet's numbers, person names and text outside column A, and every
  non-formula cell of the other sheets, with markers, runs the full pipeline,
  and asserts that no marker appears in the fingerprint JSON or the synthetic
  workbook. The rest of Config's column A (labels, WP IDs, period names,
  grades) and the formulas are not seeded.

## Re-running after a fix

Rerun `make_reproducer.py` whenever you edit your real file — the reproducer
is cheap to regenerate and always reflects the current shape.
