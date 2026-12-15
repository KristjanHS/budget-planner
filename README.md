# budget-planner

Generates an Excel workbook that plans grant-project staff time and spend.

It is for the person who plans and reports staff time for one partner in an EU-funded grant project. I use it for my own project's budget.

[![test](https://github.com/KristjanHS/budget-planner/actions/workflows/test.yml/badge.svg)](https://github.com/KristjanHS/budget-planner/actions/workflows/test.yml)

![Capacity sheet with demo data: monthly FTE per person and work package, totals amber above 80% load and red above 100%](docs/demo.png)

## Quick start

Needs Python 3.14+ and [uv](https://docs.astral.sh/uv/). LibreOffice is optional. `scripts/recalc.py` needs it, and the tests that check formula values skip without it.

```bash
git clone https://github.com/KristjanHS/budget-planner && cd budget-planner
uv venv --python 3.14 && source .venv/bin/activate
uv pip install -e ".[dev]"
make demo
python scripts/recalc.py output/budget_plan_demo.xlsx
```

`make demo` writes `output/budget_plan_demo.xlsx` with sample Capacity and Actuals data. Excel recalculates it on open, so the last command is only for LibreOffice users.

On Windows without WSL, install Python 3.14 from [python.org](https://www.python.org/downloads/) with "Add to PATH" checked, then double-click:

| File | What it does |
|---|---|
| `setup.bat` | Creates `.venv` and installs dependencies. Run once |
| `init.bat` | Generates an empty workbook |
| `demo.bat` | Generates a workbook with demo data |
| `rebuild.bat` | Rebuilds `output/budget_plan.xlsx`. [How it works](#how-it-works) lists which entries survive |
| `scripts/make_reproducer.bat` | Needs WSL and the repo's `.venv`, created inside WSL with the `uv venv` and `uv pip install` commands in [Quick start](#quick-start). Set `DISTRO` and `REPO_WSL` (the full path, without `~`) at the top of the file, then copy it next to a confidential workbook and run it. Writes a synthetic copy with the same shape to the repo's `tmp/` |

## What it does

The workbook has 8 sheets, in tab order:

| Sheet | Holds |
|---|---|
| Config | Project parameters, the work-package table, team roster and grade rates |
| Timelog Plan | One work-package label per person per month, for timesheets that need whole-month entries |
| Actuals-Hours | Hours each person logged per work package per month |
| Capacity | Monthly FTE (full-time equivalent) per person across work packages and outside projects; cells turn amber above 80% load and red above 100% |
| Plan | Planned FTE per work package, summed from Capacity |
| Trends | Burn rate, cumulative spend chart and per-person load |
| Actuals | Posted cumulative EUR per work package from the accountant, checked against each budget ceiling |
| Summary | Yearly totals and budget health per work package |

Euro amounts come from FTE times a monthly rate per grade. Personnel is the only cost the workbook tracks, so indirect costs come out as a flat 25% of personnel EUR. The programme rule applies the 25% to all direct costs except subcontracting. Travel, equipment and other direct costs aren't in the workbook.

## How it works

Python seeds a new workbook once. After that the workbook is the source of truth: `python -m budget_planner rebuild` reads Config and the figures you entered on Actuals and Actuals-Hours, then regenerates all 8 sheets around them. So to change the plan, you edit a work package or an assignment on Config and rebuild.

Rebuild overwrites monthly FTE typed into Capacity. It also re-solves the Timelog Plan from the month set in Config's "Rebuild from month #", which defaults to 1, the whole plan. The old file is kept as a timestamped copy.

Everything derived is a live formula, so the file keeps working once it leaves Python. The catch is that Excel and LibreOffice don't always agree. LibreOffice treats `ISNUMBER(range)` inside a plain formula as an array; Excel collapses it to one value. A suite that recalculates through LibreOffice therefore stays green while Excel shows blank columns. One static test walks every built formula and fails on that shape, apart from two Actuals-Hours scan formulas it allowlists by exact pattern.

For what-if work, `python -m budget_planner --snapshot PATH` copies the file to `<name>.snapshot.xlsx`, and `--restore PATH` brings it back after archiving the current version with a timestamp.

`config.py` ships placeholder values. For real ones, put a `settings.env` of `KEY=VALUE` lines in a local directory and point `BUDGET_PLANNER_OVERLAY_DIR` at it; an empty value turns the overlay off. Generated workbooks in `output/` are gitignored because they carry those values.

The design, down to the cross-sheet formula graph, is in [docs/spec.md](docs/spec.md).

## How it was built

I built this with a coding agent: a written plan before each larger change, then review of what came back. Those plans are in [docs/plans/](docs/plans/).

The agent got one bug wrong twice. Actuals columns rendered blank in Excel, and its first fix blamed `COLUMN(range)` for needing array entry. That fix shipped. The columns stayed blank. Its second mistake was the account of why the tests missed it: it said no test covered gaps between postings, but `tests/test_actuals_posted.py` did, and had stayed green ([archived design doc](docs/plans/archive/2026-07-27-actuals-posted-idx-cse-design.md), item 4, corrected in `1ec128f`). What found the real cause was reading the values Excel had cached in a file I'd saved, which pointed at `ISNUMBER(range)`; LibreOffice computes that formula correctly, so no recalc test could ever have caught it, and the fix shipped with the static formula guard.

Cutting scope went better. The redesign of the actuals input took the most aggressive of three options and deleted a forecast tab, a forecast band and three derived rows that recomputed numbers shown elsewhere.

I also wanted agent help on bugs in my real workbook without sharing its numbers, so a reproducer rebuilds a confidential file as a synthetic one with the same shape. A canary test plants markers in the Config sheet's numbers, its people's names and its text outside column A, and in every non-formula cell of the other sheets, and fails if one shows up in the output.

The working method is written up in [claudeconf](https://github.com/KristjanHS/claudeconf).

## Tests

```bash
make check
```

This recalculates `output/budget_plan.xlsx` through LibreOffice if the file exists, then runs pytest. No test reads that file. `make test` runs pytest alone.

Each test that checks formula values builds and recalculates its own workbook in a temp directory, and skips when LibreOffice is missing; set `REQUIRE_LIBREOFFICE=1` and those skips fail instead. The suite has 517 tests (static count of `def test_` lines under `tests/`). CI runs `make test` on Python 3.14 with headless LibreOffice and `REQUIRE_LIBREOFFICE=1`, on every push to `main` and every pull request.

## Limits

- `scripts/recalc.py` runs on Linux and macOS only; on Windows, open the file in Excel to recalculate.
- Needs Python 3.14 or newer.
- Tracks one partner's share of a grant; there is no multi-partner view.
- Projects run 1 to 120 months (`PROJECT_MONTHS`).
- In Excel, the latest-month scans on Actuals-Hours still return 0, because they keep the `ISNUMBER(range)` shape. So actual person-months read 0: Capacity's Actual PM column divides each row's cumulative hours by `hours_per_fte_month`, and those cumulative hours come out 0 however many hours are entered. The automatic hours through-month in `Actuals-Hours!C1` reads 0, so the one in use (D1) is 0 too unless you type a month into B1. The Actuals EUR sheet is fixed.

## Docs

- [docs/human/](docs/human/): background on the grant budgeting model, plus how-tos for LibreOffice setup and for debugging a real workbook
- [docs/analysis/](docs/analysis/): past audits of the code and tests

## License

MIT. See `LICENSE`.
