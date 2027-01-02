# fossagrim

Scripts that prepare input to, and handle results from, the forest growth simulator
[Heureka](https://www.heurekaslu.se) for Fossagrim's project forests.

The scripts in the *core* folder contains the basic functionality of the Fossagrim library.

See the README.md file for a more general overview of the functionality

## stands.py
The scripts read a project's **Forvaltningsplan** (aka *Bestandsutvalg*, an Excel file with one row per forest
stand). They compute one weighted *average stand* per tree species (Spruce, Pine, Birch) over the active stands.
A forest stand (one row in the **Forvaltningsplan**) is considered *Active* if the *Proj vol* column in the *Forvaltning*
sheet of the **Forvaltningsplan** is equal to 1 (the *Volum status* column of the *data* sheet is a copy of it).
Each "average" tree species is represented in the resulting *Averaged stand data* .csv file, which Heureka can import.

Previously, the scripts have read the *data* sheet of the **Forvaltningsplan** to calculate the average forest stands.
We noticed that that sheet forgot to take into account that not all of the area in each stand was to be cut down. The
columns *Gran hogst%*, *Furu hogst%* and *Lauv hogst%* in the *Forvaltning* sheet represents the percentage of the
area to be cut down, and this was not always taken into account in the *data* sheet when calculating the active area and
active volume.

### Options for calculating the average stands
There are three options, which give 2 × 3 × 2 = 12 versions of the average stands. The defaults are the original
method (the *old* version), so nothing changes unless an option is given.

| Option | Values | Default |
|---|---|---|
| sheet (`source`) | `data`, `forvaltning` | `data` |
| weighting | `area`, `volume`, `trees` | `area` |
| mean | `arithmetic`, `geometric` | `arithmetic` |

They are available as `--sheet`, `--weighting` and `--mean` in `create_heureka_input_files.py` (`--sheet` also in
`rearrange_heureka_results.py`), as keyword arguments of `core/stands.py: average_over_stands()`,
`export_fossagrim_stand_to_heureka()` and `get_active_forests_from_stand()`, and as variables in
`utils/projects_new.py`. The *Note* column of the csv file says which version was used, e.g.
*Volume weighted geometric average (Forvaltning sheet) for Spruce of stands ...*. Heureka fails on too long notes, so
the list of stands is cut when the note exceeds 231 characters, and then ends with e.g. *... (16 stands)*.

**Sheet.** `data` reads the *data* sheet, where the active area of a stand is its productive area (`Prod.areal`).
`forvaltning` reads the *Forvaltning* sheet (`core/forvaltning.py: read_forvaltning_sheet()`) into the same table
layout as the *data* sheet, so the averaging and export code is the same for both. With `forvaltning`:

* active area = *Prod.areal* × harvest share of the stand's dominant species (*Gran hogst%*, *Furu hogst%* or
  *Lauv hogst%*, chosen by *Bonitering treslag*) × *Proj area* × *Proj vol*. It replaces `Prod.areal`, so it is
  also the `ProdArea` exported to Heureka, and the area used to combine the tree species in
  `rearrange_heureka_results.py`. The original area is kept as `Prod.areal (total)`
* if the dominant species is not harvested (its hogst% is 0 or empty), but other species are, the harvest share of
  the stand's volume (*Total hogst* / *Total*) is used instead, so that its volume is not lost. `qc_averages.py`
  warns for these stands
* active volume = *Total hogst* × *Proj area* × *Proj vol* (the same as Excel's *Active* volume column)
* the volumes are the harvested ones: *Gran*, *Furu* and *Lauv* are *Gran/Furu/Lauv hogst* (each species' volume ×
  its own hogst%) × *Proj area* × *Proj vol*, and *Total* is the active volume. So `PropSpruce`, `PropPine` and
  `PropBirch` are the proportions of the harvested volume. The standing volumes are kept as *Gran (standing)*, ...,
  *Total (standing)*
* *Vol/daa* = active volume / active area, as the *Forvaltning* sheet has no such column. The volume exported to
  Heureka, V × ProdArea, is then the active volume (exactly, with area weighting and the arithmetic mean), while V
  stays the density of the harvested part of the stands. *Tilvekst/daa* is not in the *Forvaltning* sheet, and is
  left empty (it is not exported to Heureka)
* Inventory year, altitude, latitude, peat, soil moisture code and (volume weighted) vegetation type are project wide
  values at the top of the sheet, and are copied into every stand, as in the *data* sheet

The *Forvaltning* sheet has its own layout, described by the `FORVALTNING_*` constants in `utils/definitions.py`:
the headers of the stand list are in Excel row 7, but the headers of the per stand parameters (*Fossagrim ID*,
*Trees pr mål*, ...) are in row 8, next to Excel's totals. Columns are found by their header text (with aliases for
older templates, e.g. *Proj areal*), and the left most is used when a header occurs more than once (*Total*,
*Gran*, *Active*). Only the values Excel calculated when the file was last saved can be read.

The 2026 template (e.g. FHF-0094 in `test_data`) moved and renamed columns. The aliases map its columns to the same
meaning: *Prod.vol* = *Total*, *Active.vol* = *Total hogst* (species volume × hogst% × (Hogstår > 0)), *i* =
*Proj vol* (Hogstår > 0 and Proj areal = 1), *Act.vol.gran/furu/lauv* = *Gran/Furu/Lauv hogst*, *GBTBestand* =
*Fossagrim ID*, and *Trees pr daa* = *Trees pr mål*.
Excel's totals are *Active.areal*, *Act.area.gran/furu/lauv* and *Act.vol* instead of *Active*, *Gran/Furu/Bjørk*
and *Active* (`FORVALTNING_EXCEL_*` in `utils/definitions.py`).

On FHF23-0007, 102 of the 162 active stands are only partly harvested, and the harvest share reduces the active
area from 3203.6 to 2936.2 daa (−8.4 %; Pine −10.9 %, Spruce −3.4 %).

**Comparing with Excel.** `create_heureka_input_files.py --sheet forvaltning` prints the areas and volumes per species
(`core/stands.py: area_and_volume_summary()`). They differ from Excel's totals in the *Forvaltning* sheet for two
reasons, here with the numbers of FHF-0094:

* *ProdArea* is in ha, and includes the harvest share, which Excel's *Act.area.gran/furu/lauv* do not. Spruce has
  312.01 daa in Excel, and 254.71 daa = 25.47 ha in the csv file. In total, 469.30 daa becomes 367.34 daa
* the csv file groups the volumes by the dominant species of the stand (Spruce 6110.7, Pine 729.0, Birch 1799.8
  m3sk), and Excel's *Act.vol.gran/furu/lauv* by the species of the trees (5748.3, 813.6, 2077.6). The totals are
  equal: the sum of V × ProdArea is Excel's *Act.vol*, 8639.5, apart from rounding in the csv file

Heureka's V is gross volume (m3sk, standing volume over bark). The volumes of the Forvaltningsplan are assumed to be
m3sk too, so they are not converted. This is not verified yet. If they turn out to be net volume (m3fub, under bark),
set `FORVALTNINGSPLAN_VOLUME_UNIT = 'm3fub'` in `utils/definitions.py`, and V is multiplied by 1.19, as it was before
January 2027.

**Weighting.** Each averaged column is weighted by

* `area`: the active area
* `volume`: the active volume (*Active volume* with the *Forvaltning* sheet, which includes the harvest share;
  *Total* with the *data* sheet)
* `trees`: the number of active trees, *Antall trær pr mål* (trees per daa) × active area

The weighting is also used by the *most of* rule (soil and vegetation codes: the value of the stand closest to the
weighted average). Sums (area and volumes) are not weighted. The tree species are always combined by their share of
the active area, whatever the weighting.

**Mean.** `arithmetic` is Σ w·x / Σ w. `geometric` is exp(Σ w·ln x / Σ w), and is only used for the columns in
`fossagrim_keys_geometric_mean` in `utils/definitions.py` (volume per daa, trees per daa, diameter, height and basal
area); all other columns keep the arithmetic mean. The geometric mean needs values > 0, and stops with an error
naming the column otherwise.

### More tree species
The code is driven by the species lists in `utils/definitions.py`. To add a species, add it to `SPECIES_NAMES`
(English name: the names used in *Bonitering treslag*), its Norwegian name to `HEUREKA_SITE_INDEX_SPECIES`, and its
harvest column to `SPECIES_HARVEST_COLUMN`. `validate_key_definitions()` (run by the unit tests) names anything
that is missing. The volume proportions exported to Heureka (`PropPine`, `PropSpruce`, `PropBirch` in
`core/stands.py: arrange_export_of_one_stand()`) are still fixed to *Furu*, *Gran* and *Lauv*.

### qc_averages.py
```bash
python Fossagrim/qc_averages.py <forvaltningsplan.xlsx> <project_name> [--output-folder <folder>] [--write-csv]
```
Tests the versions against each other, and the Python calculated averages against independent and *Excel*
calculated ones. It only reads the Forvaltningsplan.

1. **Versions against the old one**: the average stands of all 12 versions side by side per tree species, with the
   difference in % to the old version
2. **The Forvaltningsplan against itself**: the *Forvaltning* sheet against the totals Excel calculated (active area,
   in total and per species, active volume, in total and per bonitet, and the volume weighted bonitet), and
   against the *data* sheet (the same active stands, with the same parameters). Also active stands in MIS figures,
   harvest shares outside 0 − 1, how much area the harvest share removes, stands where only other species than the
   dominant one are harvested, and that the volume exported to Heureka is the active volume
3. **Independent recalculation**: every average of every version is recalculated with plain numpy, without the
   averaging code of the library
4. **Excel**: a QC workbook where every average is an Excel formula (`SUMPRODUCT` over the stands) next to the
   Python value, with the difference coloured green (equal) or red. It is calculated when opened in Excel (in
   LibreOffice, press Ctrl+Shift+F9 if the cells say *not calculated*)

It writes `qc_averages_log <project_name>.txt`, `WARNING qc_averages <project_name>.txt` if a check fails, and
`<project_name> QC averages.xlsx` (sheets *Versions*, *Averages*, *Stands* and *Checks*). With `--write-csv`, it also
writes the Heureka csv file of every version, `<project_name> Averaged stand data <sheet> <weighting> <mean>.csv`, so
the old and new versions can be compared, or imported into Heureka, side by side. The old version's file is
identical to what `create_heureka_input_files.py` writes by default.
