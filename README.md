# Fossagrim core design

Scripts that prepare input to, and handle results from, the forest growth simulator
[Heureka](https://www.heurekaslu.se) for Fossagrim's project forests.

The scripts read a project's **Forvaltningsplan** (aka *Bestandsutvalg*, an Excel file with one row per forest
stand). They compute one weighted *average stand* per tree species (Spruce, Pine, Birch) over the active stands,
and write a stand register that Heureka can import. By default the averages are weighted by area, from the *data*
sheet; see [docs/core_design.md](docs/core_design.md) for the other options. Each average stand is simulated twice in
Heureka:

* **BAU**: *business as usual*, with clear cutting and planting
* **PRES**: *preservation*

The simulation results are pasted back into an Excel file, and the scripts rearrange them and combine the tree
species, weighted by area, into one result per method.

## Installation

Requires Python 3.9 or newer.

```bash
pip install -e .            # pandas, numpy, matplotlib, openpyxl, xlsxwriter, pypdf
pip install -e .[test]      # + pytest
pip install -e .[plots]     # + bokeh, for plot_collected_stand_data()
```

## Workflow

All scripts can be run from any folder.

### -1. Input units
In Allma, which produces the "StandBasket" ("Bestandsliste") input sheet of Forvaltningsplanen, the following units 
are used (personal communication with Allma, 15.02.2023):
- Grunnflatesum: m2/ha
- Gjennomsnittsdiameteren er vektet med grunnflaten, såkalt grunnflateveid middeldiameter
- Gjennomsnittshøyden er vektet med grunnflaten

In the "Sumtallsrapport" all volums are gross volumes (m3) without reduction for the top nor the bark

### 0. Quality check the input (optional)

```bash
python Fossagrim/qc_input_pdfs.py <forvaltningsplan.xlsx> <hovedtallsrapport.pdf> <sumtallsrapport.pdf> <project_name>
```

This compares the Forvaltningsplan with the Hovedtallsrapport and the Sumtallsrapport: productive area, volume and
selected stands. It also checks for harvest in MIS figures and in hogstklasse < IV, and for numbers that were written
as text. It writes `qc_log <project_name>.txt`, and `WARNING <project_name>.txt` if it finds problems, next to the
Forvaltningsplan.

### 1. Create the Heureka input

```bash
python Fossagrim/create_heureka_input_files.py <project_name> <project_folder> <forvaltningsplan.xlsx> [<unique_id>]
    [--sheet {data,forvaltning}] [--weighting {area,volume,trees}] [--mean {arithmetic,geometric}]
```

The options decide how the average stands are calculated. The defaults (`data`, `area`, `arithmetic`) are the
original method:

| Option | Meaning |
|---|---|
| `--sheet forvaltning` | Read the stands from the *Forvaltning* sheet, where the active area of a stand is scaled with the harvest share (*Gran/Furu/Lauv hogst%*) of its dominant species |
| `--weighting volume` / `trees` | Weight the averages by active volume, or by number of active trees (trees per daa × active area), instead of active area |
| `--mean geometric` | Geometric instead of arithmetic mean, for volume per daa, trees per daa, diameter, height and basal area |

See [docs/core_design.md](docs/core_design.md) for the details. The *Note* column of the csv file says which
version was used.

This creates two files in `project_folder`:

| File | Content |
|---|---|
| `<project_name> Averaged stand data.csv` | The stand register to import into Heureka, with one average stand per tree species. `unique_id` (optional) is written to the `UniqueID` column so that the Woods platform can tell versions apart |
| `<project_name> Heureka results.xlsx` | An empty workbook with one sheet per species and method, e.g. `FHF23-007 v01 Spruce BAU` |

Project names of 20 characters or more are cut to their first 10 characters in sheet names, because Excel allows
at most 31 characters.

### 1b. Compare and double-check the average stands (optional)

```bash
python Fossagrim/qc_averages.py <forvaltningsplan.xlsx> <project_name> [--output-folder <folder>] [--write-csv]
```

This calculates all 12 versions of the average stands (sheet × weighting × mean) and compares them with the old
version (the defaults above). It also checks the *Forvaltning* sheet against the totals Excel calculated and against
the *data* sheet, and recalculates every average independently. It writes `qc_averages_log <project_name>.txt`,
`WARNING qc_averages <project_name>.txt` if a check fails, and `<project_name> QC averages.xlsx`, where every average
is an Excel formula next to the Python value. With `--write-csv`, it also writes the Heureka csv file of every
version. The output goes next to the Forvaltningsplan unless `--output-folder` is given.

### 2. Simulate in Heureka

Import the csv file and run BAU and PRES for each average stand. Then paste each result into its sheet of the
results workbook. The result must include the variable `Year`.

### 3. Rearrange the results

```bash
python Fossagrim/rearrange_heureka_results.py <project_name> <project_folder> <forvaltningsplan.xlsx> <heureka_results.xlsx>
    [--sheet {data,forvaltning}]
```

This adds the sheet `Rearranged results`, which holds one table per simulation (one row per 5 year period) and one
area weighted combination of the tree species per method. If the sheet already exists, nothing is written. Delete
the sheet first to redo the step. Use the same `--sheet` as in step 1: with `forvaltning`, the tree species are
combined by their harvest adjusted share of the active area.

### Overview of all projects (optional)

```bash
python Fossagrim/pair_report.py <project_development_folder> [--csv <output.csv>]
```

Finds every Forvaltningsplan / Heureka results pair in the same subfolder and reports active volume, active area,
the period 0 Total Extracted Volume of the combined BAU table, and active area × extracted volume / 10. The source
files are only read. The table is printed and written to `heureka_pairs.csv` (`;` separated, decimal commas).

### Using the project settings file

`Fossagrim/utils/projects_new.py` runs steps 0, 1 and 3 from the project settings workbook
(`ProjectForestsSettings.xlsx`) instead of from command line arguments. Edit the variables at the bottom of the
file (including `source`, `weighting` and `mean`, the options of step 1) and run it.

## Code overview

| Module | Purpose |
|---|---|
| `create_heureka_input_files.py`, `rearrange_heureka_results.py`, `qc_input_pdfs.py`, `qc_averages.py`, `pair_report.py` | Command line scripts (see above) |
| `core/common.py` | Read Excel files, and read/write the semicolon separated Heureka csv files |
| `core/stands.py` | Forvaltningsplan → Heureka: active stands, averaging (sheet, weighting and mean options), unit conversion, export |
| `core/forvaltning.py` | Read the stands, and Excel's totals, from the *Forvaltning* sheet of the Forvaltningsplan |
| `core/heureka_results.py` | Read, rearrange and combine Heureka results; nature and climate effects (PRES − BAU) |
| `core/monetization.py` | The monetization Excel workbook (currently only used by the legacy workflow) |
| `core/fossagrim_io.py` | Backwards compatible entry point that re-exports all of the above |
| `utils/definitions.py` | Column names, Heureka keys, sheet names, averaging rules, colors |
| `utils/project_setup.py` | File and sheet naming conventions shared by the scripts |
| `utils/monetization_parameters.py` | Excel formulas of the monetization workbook |
| `plotting/misc_plots.py` | QC plots of stand data and Heureka results |
| `legacy/` | Code that is no longer used, kept for reference (see `legacy/__init__.py`) |

### How stands are averaged

`core/stands.py: average_over_stands()` treats each Forvaltningsplan column according to the lists in
`utils/definitions.py`:

* `fossagrim_keys_to_sum_over` (area and volumes): summed
* `fossagrim_keys_to_average_over` (age, height, density, ...): weighted by active area (`Prod.areal`), or by
  active volume or number of active trees (`weighting`). With `mean='geometric'`, the columns in
  `fossagrim_keys_geometric_mean` use the weighted geometric mean
* `fossagrim_keys_to_most_of` (soil and vegetation codes): the value of the stand closest to the weighted average
* All other columns: copied from the first stand

The options, and how the *Forvaltning* sheet is read, are described in [docs/core_design.md](docs/core_design.md).

`arrange_export_of_one_stand()` then converts the units to Heureka's (daa → ha, m3/daa → m3sk/ha,
per daa → per ha). The volumes of the Forvaltningsplan are assumed to be m3sk already
(`FORVALTNINGSPLAN_VOLUME_UNIT` in `utils/definitions.py`).

## Tests

```bash
python -m pytest
```

The tests are in `Fossagrim/unit_tests`. Most of them use small synthetic files that are created on the fly
(see `conftest.py`). Tests in `test_real_data.py` use the real FHF23-0007 Forvaltningsplan and Heureka results in `Fossagrim/test_data/`, which are
tracked in git. These tests are skipped if the files are missing. The tests never modify these files: the rearranged
results are written to `Fossagrim/test_data/FHF23-0007 v01_1 Heureka results - rearranged by tests.xlsx`, which is
kept after the test run for visual inspection (overwritten on every run, and ignored by git). `test_qc_averages.py`
runs `qc_averages.py` on the real Forvaltningsplan, and checks that it reports inconsistencies in an edited copy.

`Fossagrim/legacy/manual_checks.py` contains older manual checks that use files on the Fossagrim OneDrive. They are
not part of the automatic test suite.
