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
- Python 3.9 gets at most matplotlib 3.9.4, which lacks newer arguments such as `boxplot(orientation=...)`
  (matplotlib >= 3.10, where `vert=` is deprecated). Pick the keyword from the installed signature, as
  `HORIZONTAL_BOXPLOT` in `plotting/misc_plots.py` does, rather than raising the minimum version.
- The system Pythons on the Windows machine have neither pytest nor the dependencies, and PyCharm's interpreter
  belongs to another project. To run the tests, create a throwaway venv (outside the repo) and
  `pip install -r requirements.txt`. Testing with both pandas 2.3.3 + matplotlib 3.9.4 (what Python 3.9 gets) and
  the latest pandas 3 + matplotlib has caught version problems.

## Tests
- Run `python -m pytest Fossagrim/unit_tests` (127 tests, all passing).
- `FHF-0094 Forvaltningsplan_t10_v10.xlsx` is a real Forvaltningsplan in the 2026 template, with other column names
  in the Forvaltning sheet (see `docs/core_design.md`). It is also never to be modified. When a new template breaks
  `core/forvaltning.py`, add header aliases in `utils/definitions.py` after checking the Excel formulas behind
  the new columns (read with `openpyxl` without `data_only`), rather than changing the reading code.
- `test_real_data.py` uses the real FHF23-0007 files in `Fossagrim/test_data/`. **Never modify those files.**
  - `... Heureka results.xlsx` holds only the six raw Heureka sheets, with no `Rearranged results` sheet.
    The original backup was removed, but can be restored from git history with
    `git restore --source=fecd3cd -- "Fossagrim/test_data/FHF23-0007 v01_1 Heureka results - orig backup.xlsx"`.
  - The rearrange test writes to `... Heureka results - rearranged by tests.xlsx` (constant
    `REAL_REARRANGED_RESULTS` in `Fossagrim/unit_tests/conftest.py`). It is kept for visual inspection,
    overwritten on every run, and ignored by git. If it is open in Excel the test fails and asks you to close it.
  - `... QC averages.xlsx` is committed output of `qc_averages.py` on the test data, for inspection in Excel. No
    test uses it. Regenerate it (and copy it over) when the averaging code or the test data changes.
- When running `qc_averages.py` on the test data, pass `--output-folder` (e.g. a temporary folder). Its default
  output folder is the Forvaltningsplan's folder, which would put logs and csv files into `test_data/`.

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
- With the *Forvaltning* sheet, the volume columns (`Gran`, `Furu`, `Lauv`, `Total`) hold the harvested volumes and
  `Vol/daa` = active volume / active area, so V × ProdArea in the Heureka csv is the active volume (Excel's AC /
  *Active* column). V is a density, so the harvest share shows up in ProdArea, not in V: lowering both would count
  it twice (decided Jan 2027). The standing volumes are `<species> (standing)`.
- If the dominant species' hogst% is 0 but other species are harvested, the area uses Total hogst / Total instead
  (flag `Harvest share from volume`, warned by `qc_averages.py`; e.g. FHF-0094 stand 620-3-1-14).
- Agreed design decisions (Dec 2026): the harvest share is that of the stand's *dominant* species; the tree
  species are always combined by active-area fraction, whatever the weighting; the geometric mean only applies
  to the columns in `fossagrim_keys_geometric_mean`. Ask before changing these.
- How changes to the averaging have been verified, and should be again:
  - Default output unchanged: write the Heureka csv for the real file with the old code (`git show HEAD:...` into
    a temporary module) and the new code, and compare the files byte for byte.
  - `qc_averages.py` on the test data: no WARNING file, and "all the same" for the independent recalculation.
  - The QC workbook's formulas can be evaluated outside Excel with the `formulas` package (installed in a
    throwaway venv only, not a project dependency); on FHF23-0007 they match Python to about 1e-15.

## Heureka import
- The *Note* column is limited to `HEUREKA_MAX_NOTE_LENGTH` = 231 characters (`average_note()` in `core/stands.py`).
  Heureka accepted 231, but failed on 251 with "String or binary data would be truncated" in
  `TreeSimulatorForStandRegister.Simulate`. Keep 231: it leaves the accepted FHF-0094 default file unchanged.
- This is an exception to the byte-identical default output: the default notes of FHF23-0007 were 433 and 636
  characters, and are now cut. Only the *Note* column is affected.
- The other exception is V. The volumes of the Forvaltningsplan are **assumed** to be m3sk (decided Jan 2027, awaiting
  verification), so V is no longer multiplied by 1.19, with either sheet. Heureka's wiki defines V as m3sk/ha, so never
  export m3fub. If the Forvaltningsplan turns out to be m3fub, change `FORVALTNINGSPLAN_VOLUME_UNIT` in
  `utils/definitions.py`, and the expected values in the tests.

## Editing and git
- On Windows, `core.autocrlf=true` gives CRLF files in the work tree. Don't rewrite files with `sed -i`, which
  strips the CRs and makes every line show as changed; use editor tools instead. `.gitattributes` keeps the
  repository itself LF, and marks `*.xlsx` as binary.
- Work on `master`. Commit only when asked, and push only when asked. The usual rhythm is one step at a time:
  implement, run the full test suite, report, then commit and push when asked, with one commit per step.
