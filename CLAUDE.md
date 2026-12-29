# CLAUDE.md

Notes for Claude Code (and humans) working in this repository. For what the scripts do and how the package is
organised, see `README.md` and `docs/core_design.md`; this file only records things that are not obvious from the code.

## Environment
- The project uses **Python 3.9**. Install with `pip install -r requirements.txt` (or `pip install -e .[test]`).
- pandas 2 and 3 are both supported (`pandas>=2.0`). Python 3.9 gets pandas 2.3.3, as pandas 3 needs
  Python >= 3.11. The unit tests pass with pandas 2.3.3 and 3.1.2. Keep the code working with both.
- pandas 3 stores text columns as the new `str` dtype instead of `object`. Never test for text with
  `dtype == 'object'`; use `pd.api.types.is_numeric_dtype(...)` (or `is_string_dtype`), as in
  `Fossagrim/plotting/misc_plots.py: qc_stand_data()`.

## Tests
- Run `python -m pytest Fossagrim/unit_tests` (110 tests, all passing).
- `test_real_data.py` uses the real FHF23-0007 files in `Fossagrim/test_data/`. **Never modify those files.**
  - `... Heureka results.xlsx` holds only the six raw Heureka sheets, with no `Rearranged results` sheet.
    The original backup was removed, but can be restored from git history with
    `git restore --source=fecd3cd -- "Fossagrim/test_data/FHF23-0007 v01_1 Heureka results - orig backup.xlsx"`.
  - The rearrange test writes to `... Heureka results - rearranged by tests.xlsx` (constant
    `REAL_REARRANGED_RESULTS` in `Fossagrim/unit_tests/conftest.py`). It is kept for visual inspection,
    overwritten on every run, and ignored by git. If it is open in Excel the test fails and asks you to close it.

## Package layout
- `Fossagrim/core` (renamed from `Fossagrim/io`) holds the core functionality: `common`, `stands`, `forvaltning`,
  `heureka_results`, `monetization`.
- `core/fossagrim_io.py` keeps its name on purpose: it is the backwards compatible entry point that re-exports
  everything (`import Fossagrim.core.fossagrim_io as fio`).
- `Fossagrim/legacy` is kept for reference only, and is not part of the main workflow.

## Average stand options
- The averages have three options, sheet (`source`) × weighting × mean (see `docs/core_design.md`). The defaults
  (`data`, `area`, `arithmetic`) are the original method, and must keep giving byte-identical output: there are
  tests for this, and `qc_averages.py` compares every other version against it.
- The *Forvaltning* sheet (`core/forvaltning.py`) is not laid out like the *data* sheet:
  - Headers are in Excel row 7, but the per stand parameters (AO–AW: `Fossagrim ID`, `Trees pr mål`, ...) have
    their headers in row 8, which also holds Excel's `=SUM` totals. Stands start in row 9.
  - Headers repeat (`Total`, `Gran`, `Active`). Columns are found by header text, left most first, never by letter.
  - It is almost all formulas, so it is read with `openpyxl` `data_only=True` (Excel's cached values). A file
    saved by openpyxl without Excel has no cached values. The tests edit the real file by saving a
    `data_only=True` copy, which keeps the values.
- With the *Forvaltning* sheet, `Prod.areal` holds the harvest adjusted active area, and the original area is
  `Prod.areal (total)`. Excel's own *Active* area column does not include the harvest share.

## Editing and git
- On Windows, `core.autocrlf=true` gives CRLF files in the work tree. Don't rewrite files with `sed -i`, which
  strips the CRs and makes every line show as changed; use editor tools instead.
- Work on `master`. Commit only when asked, and push only when asked.
