"""
Quality check of the average stands: compares the different ways of calculating them with each other, and
double-checks the Python calculations against independent calculations and against Excel.

Usage:
    python qc_averages.py <forvaltningsplan.xlsx> <project_name> [--output-folder <folder>] [--write-csv]

The average stands can be calculated in 2 x 3 x 2 = 12 versions (see core/stands.py: average_over_stands()):
    sheet:      'data' or 'forvaltning' (active area scaled with the harvest share of the dominant species)
    weighting:  'area', 'volume' or 'trees'
    mean:       'arithmetic' or 'geometric'
The 'old' version, data / area / arithmetic, is the original method, and the default everywhere.

Checks:
    1. Versions against the old one: the average stands of every version, and their difference in % to the old
       version, per tree species                                                     compare_versions()
    2. The Forvaltningsplan against itself                                           check_forvaltningsplan()
       - the Forvaltning sheet against the totals Excel calculated: active area (total and per species), active
         volume, active volume per bonitet (Bonitet sheet) and the volume weighted bonitet
       - the Forvaltning sheet against the data sheet: the same active stands, with the same parameters
       - active stands in MIS figures, harvest shares outside 0 - 1, and how much area the harvest share removes
       - the harvested volumes of the species add up to the active volume of each stand
       - warns for active stands where the dominant species is not harvested, but other species are (their area
         uses the harvest share of the volume), and for active volume without active area
       - the volume exported to Heureka (V x ProdArea) with the Forvaltning sheet is the active volume, per tree
         species and in total                                                        check_exported_volume()
    3. Independent recalculation: every average of every version is recalculated with plain numpy, without the
       averaging code of the library, and compared with it                           check_independently()
    4. Excel: a QC workbook where every average is an Excel formula next to the Python value, with the
       difference. Open it in Excel (which recalculates the formulas) to see the comparison.
                                                                                     write_qc_workbook()

Writes, in the output folder (default: the folder of the Forvaltningsplan):
    "qc_averages_log <project_name>.txt"       the values that were compared
    "WARNING qc_averages <project_name>.txt"   only if inconsistencies were found
    "<project_name> QC averages.xlsx"          the QC workbook (sheets Versions, Averages, Stands, Checks)
    with --write-csv, also the Heureka stand register of every version:
    "<project_name> Averaged stand data <sheet> <weighting> <mean>.csv"

The Forvaltningsplan is only read. The script can be called from any folder.
"""
import argparse
import itertools
import math
import os
import sys

import numpy as np

# Make the Fossagrim package importable when this file is run as a script
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from Fossagrim.core.common import my_float  # noqa: E402
from Fossagrim.core.forvaltning import read_excel_totals, unadjusted_active_area, number  # noqa: E402
from Fossagrim.core.stands import (  # noqa: E402
    read_stands, active_forests_from_table, average_over_stands, export_fossagrim_stand_to_heureka,
    average_description)
from Fossagrim.utils.definitions import (  # noqa: E402
    STAND_SOURCES, WEIGHTINGS, MEANS, DEFAULT_STAND_SOURCE, DEFAULT_WEIGHTING, DEFAULT_MEAN, DEFAULT_STAND_ID_KEY,
    FORVALTNINGSPLAN_DATA_SHEET, SPECIES_KEY, ACTIVE_AREA_KEY, ACTIVE_VOLUME_KEY, TOTAL_AREA_KEY,
    HARVEST_FRACTION_KEY, HARVEST_FALLBACK_KEY, HARVESTED_VOLUME_COLUMNS, STANDING_VOLUME_KEYS, fossagrim_keys_to_average_over,
    fossagrim_keys_geometric_mean)

ID = DEFAULT_STAND_ID_KEY
VERSIONS = list(itertools.product(STAND_SOURCES, WEIGHTINGS, MEANS))
OLD_VERSION = (DEFAULT_STAND_SOURCE, DEFAULT_WEIGHTING, DEFAULT_MEAN)
AREA_KEY = ACTIVE_AREA_KEY  # summed over the stands: the active area of the average stand
TREES_KEY = 'Antall trær pr mål'
# The columns that are compared: the active area, and every averaged column
COMPARED_KEYS = [AREA_KEY] + list(fossagrim_keys_to_average_over)
RELATIVE_TOLERANCE = 1e-9  # Python library vs independent recalculation
EXCEL_TOLERANCE = 1e-6  # Python vs the values Excel calculated (relative, or absolute for values < 1)
# Per stand parameters that must be the same in the data and Forvaltning sheets: key: absolute tolerance
SAME_IN_BOTH_SHEETS = {
    'År': 1e-9, 'Antall trær pr mål': 1e-9, 'Gjennomsnitts diameter': 1e-9, 'Middelhøyde': 1e-9,
    'Grunnflatesum': 1e-9, 'Svensk bonitet': 1e-9, 'Plantetetthet': 1e-9, 'Rotasjonsperiode': 1e-9,
    'Tynnings år': 1e-9,
}
VOLUME_PER_DAA_KEY = 'Vol\n/\ndaa'
VOLUME_PER_DAA_TOLERANCE = 0.05 + 1e-9  # rounded to one decimal in the data sheet, calculated from the Forvaltning
# The version whose exported volume (V x ProdArea) must equal the active volume exactly
VOLUME_CHECK_VERSION = ('forvaltning', 'area', 'arithmetic')


def version_name(version):
    """e.g. 'data / area / arithmetic (old)'"""
    return '{} / {} / {}{}'.format(*version, ' (old)' if version == OLD_VERSION else '')


def short_key(key):
    """Column name on one line"""
    return key.replace('\n', '')


def close(a, b, tolerance=EXCEL_TOLERANCE):
    """True if a and b are equal within 'tolerance' (relative, or absolute for values < 1)"""
    return abs(a - b) <= tolerance * max(1., abs(a), abs(b))


def fmt(x):
    """Number for the log file"""
    if x is None or (isinstance(x, float) and math.isnan(x)):
        return 'n/a'
    return '{:.4f}'.format(x) if abs(x) < 1e4 else '{:.1f}'.format(x)


# ---------------------------------------------------------------------------------------------------------------
# The average stands of every version
# ---------------------------------------------------------------------------------------------------------------

def load_stands(stand_file):
    """{source: stand table} and {source: {species: [active stand ids]}}"""
    tables, active = {}, {}
    for source in STAND_SOURCES:
        tables[source] = read_stands(stand_file, source, sheet_name=FORVALTNINGSPLAN_DATA_SHEET)
        if tables[source] is None:
            raise IOError('Could not read {}. Is it open in Excel?'.format(stand_file))
        active[source], _, _ = active_forests_from_table(tables[source], ID, stand_file)
    return tables, active


def calculate_versions(tables, active, warn_text):
    """
    The average stands of every version, as {version: {species: {key: value}}}. A version that can not be
    calculated (e.g. a geometric mean of a value <= 0) is left out, with a warning.
    """
    results = {}
    for version in VERSIONS:
        source, weighting, mean = version
        try:
            avg = average_over_stands(active[source], tables[source], ID, '', weighting=weighting, mean=mean)
        except ValueError as err_msg:
            warn_text += 'WARNING: version {} could not be calculated: {}\n'.format(version_name(version), err_msg)
            continue
        results[version] = {avg[ID].iloc[i]: {key: my_float(avg[key].iloc[i]) for key in COMPARED_KEYS}
                            for i in range(len(avg))}
    return results, warn_text


def compare_versions(results, log_text):
    """1. Every version against the old one, per tree species"""
    log_text += '\n1. The average stands of every version, and their difference to the old version\n'
    log_text += '   ({})\n'.format(', '.join('{}: {}'.format(i + 1, version_name(v)) for i, v in enumerate(VERSIONS)))
    old = results.get(OLD_VERSION, {})
    for species in old:
        log_text += '\n {}\n'.format(species)
        log_text += '  {:<26}'.format('Column') + ''.join(
            '{:>12}'.format('{} {}'.format(i + 1, '(old)' if v == OLD_VERSION else '')) for i, v in enumerate(VERSIONS))
        log_text += '\n'
        for key in COMPARED_KEYS:
            values, differences = [], []
            for version in VERSIONS:
                value = results.get(version, {}).get(species, {}).get(key, math.nan)
                values.append('{:>12}'.format(fmt(value)))
                reference = old[species][key]
                if version == OLD_VERSION or math.isnan(value) or math.isnan(reference) or reference == 0:
                    differences.append('{:>12}'.format(''))
                else:
                    differences.append('{:>11.2f}%'.format(100. * (value - reference) / reference))
            log_text += '  {:<26}'.format(short_key(key)[:26]) + ''.join(values) + '\n'
            log_text += '  {:<26}'.format('   difference to old') + ''.join(differences) + '\n'
    return log_text


# ---------------------------------------------------------------------------------------------------------------
# 2. The Forvaltningsplan against itself
# ---------------------------------------------------------------------------------------------------------------

def _check(name, python_value, excel_value, log_text, warn_text, checks, tolerance=EXCEL_TOLERANCE):
    """Compares one value, adds it to the log (and to the warnings if they differ), and to 'checks'"""
    if excel_value is None:
        log_text += '  {}: Python {}, not found in Excel\n'.format(name, fmt(python_value))
        checks.append((name, python_value, None, False))
        warn_text += 'WARNING: {} not found in the Forvaltningsplan\n'.format(name)
        return log_text, warn_text
    ok = close(python_value, number(excel_value), tolerance)
    log_text += '  {}: Python {}, Excel {} {}\n'.format(name, fmt(python_value), fmt(number(excel_value)),
                                                       'OK' if ok else '<- DIFFERS')
    checks.append((name, python_value, number(excel_value), ok))
    if not ok:
        warn_text += 'WARNING: {}: Python {} differs from Excel {}\n'.format(
            name, fmt(python_value), fmt(number(excel_value)))
    return log_text, warn_text


def check_forvaltningsplan(stand_file, tables, active, log_text, warn_text):
    """
    2. The Forvaltning sheet against Excel's totals and against the data sheet.
    Returns log_text, warn_text and the list of checks (name, Python value, Excel value, ok) for the QC workbook
    """
    checks = []
    forvaltning, data = tables['forvaltning'], tables['data']
    is_active = np.array([number(x) == 1 for x in forvaltning['Volum status']])
    excel = read_excel_totals(stand_file)

    log_text += '\n2. The Forvaltningsplan\n'
    log_text += ' The Forvaltning sheet against the totals calculated by Excel (without the harvest share)\n'
    unadjusted = unadjusted_active_area(forvaltning)
    log_text, warn_text = _check('Active area (daa)', unadjusted.sum(), excel['active_area'], log_text,
                                 warn_text, checks)
    for norwegian, excel_value in excel['active_area_per_species'].items():
        rows = np.array([x == norwegian for x in forvaltning[SPECIES_KEY]])
        log_text, warn_text = _check('Active area {} (daa)'.format(norwegian), unadjusted[rows].sum(),
                                     excel_value, log_text, warn_text, checks)
    volume = np.array([number(x) for x in forvaltning[ACTIVE_VOLUME_KEY]])
    log_text, warn_text = _check('Active volume (m3 ub)', volume.sum(), excel['active_volume'], log_text,
                                 warn_text, checks)

    per_bonitet = {}
    for bonitet, v in zip(forvaltning['Bonitet'], volume):
        per_bonitet[bonitet] = per_bonitet.get(bonitet, 0.) + v
    for bonitet, excel_value in excel['active_volume_per_bonitet'].items():
        log_text, warn_text = _check('Active volume of bonitet {} (m3 ub)'.format(bonitet),
                                     per_bonitet.get(bonitet, 0.), excel_value, log_text, warn_text, checks)
    if len(per_bonitet) > 0 and excel['volume_weighted_bonitet'] is not None:
        largest = max(per_bonitet, key=per_bonitet.get)
        ok = largest == excel['volume_weighted_bonitet']
        log_text += '  Volume weighted bonitet: Python {}, Excel {} {}\n'.format(
            largest, excel['volume_weighted_bonitet'], 'OK' if ok else '<- DIFFERS')
        checks.append(('Volume weighted bonitet', largest, excel['volume_weighted_bonitet'], ok))
        if not ok:
            warn_text += 'WARNING: volume weighted bonitet: Python {} differs from Excel {}\n'.format(
                largest, excel['volume_weighted_bonitet'])

    log_text += ' The Forvaltning sheet against the data sheet\n'
    data_ids = sorted(str(i) for stands in active['data'].values() for i in stands)
    forvaltning_ids = sorted(str(i) for stands in active['forvaltning'].values() for i in stands)
    same = data_ids == forvaltning_ids
    log_text += '  Active stands: {} in the data sheet, {} in the Forvaltning sheet, {}\n'.format(
        len(data_ids), len(forvaltning_ids), 'the same' if same else 'NOT the same')
    if not same:
        warn_text += 'WARNING: different active stands in the data and Forvaltning sheets. Only in data: {}. ' \
                     'Only in Forvaltning: {}\n'.format(', '.join(sorted(set(data_ids) - set(forvaltning_ids))),
                                                        ', '.join(sorted(set(forvaltning_ids) - set(data_ids))))

    data_rows = {str(i): r for r, i in enumerate(data[ID])}
    forvaltning_rows = {str(i): r for r, i in enumerate(forvaltning[ID])}
    pairs = [(data_rows[i], forvaltning_rows[i]) for i in forvaltning_ids if i in data_rows]
    # (column in the data sheet, column in the Forvaltning sheet, name, tolerance)
    # The Forvaltning table holds the harvested volumes, so the standing ones are compared with the data sheet
    standing_total = forvaltning[STANDING_VOLUME_KEYS['Total']].map(number)
    standing_per_daa = standing_total / forvaltning[TOTAL_AREA_KEY].map(number)
    compared = [(data['Prod.areal'], forvaltning[TOTAL_AREA_KEY], 'Prod.areal', 1e-9)] + \
        [(data[key], forvaltning[key], short_key(key), tolerance) for key, tolerance in SAME_IN_BOTH_SHEETS.items()] + \
        [(data['Total'], standing_total, 'Total (standing volume)', 1e-9),
         (data[VOLUME_PER_DAA_KEY], standing_per_daa, 'Vol/daa (standing volume)', VOLUME_PER_DAA_TOLERANCE)]
    for data_column, forvaltning_column, name, tolerance in compared:
        differing = [forvaltning[ID].iloc[f] for d, f in pairs
                     if not abs(number(data_column.iloc[d]) - number(forvaltning_column.iloc[f])) <= tolerance]
        log_text += '  {}: {}\n'.format(name, 'the same for all active stands' if len(differing) == 0 else
                                        'differs for stands {}'.format(', '.join(str(x) for x in differing)))
        if len(differing) > 0:
            warn_text += 'WARNING: {} differs between the data and Forvaltning sheets for stands {}\n'.format(
                name, ', '.join(str(x) for x in differing))

    log_text += ' Active stands\n'
    mis = [forvaltning[ID].iloc[r] for r in np.where(is_active)[0] if str(forvaltning['Miljøfig'].iloc[r]) == 'Ja']
    log_text += '  In MIS figures (Miljøfig = Ja): {}\n'.format(', '.join(str(x) for x in mis) if mis else 'none')
    if mis:
        warn_text += 'WARNING: active stands in MIS figures: {}\n'.format(', '.join(str(x) for x in mis))
    harvest = np.array([number(x) for x in forvaltning[HARVEST_FRACTION_KEY]])
    outside = [forvaltning[ID].iloc[r] for r in np.where(is_active)[0] if not 0 <= harvest[r] <= 1]
    log_text += '  Harvest share outside 0 - 1: {}\n'.format(', '.join(str(x) for x in outside) if outside else 'none')
    if outside:
        warn_text += 'WARNING: harvest share outside 0 - 1 for stands {}\n'.format(', '.join(str(x) for x in outside))
    partly = int(np.sum(is_active & (harvest < 1)))
    adjusted = np.array([number(x) for x in forvaltning[ACTIVE_AREA_KEY]]).sum()
    log_text += '  {} of {} active stands are only partly harvested. The harvest share reduces the active area ' \
                'from {} to {} daa ({:.2f}%)\n'.format(partly, int(np.sum(is_active)), fmt(unadjusted.sum()),
                                                       fmt(adjusted), 100. * (adjusted / unadjusted.sum() - 1.))

    # The harvested volumes of the species must add up to the active volume of each stand
    species_sum = sum(forvaltning[key].map(number).fillna(0.) for key in HARVESTED_VOLUME_COLUMNS)
    differing = [forvaltning[ID].iloc[r] for r in np.where(is_active)[0]
                 if not close(species_sum.iloc[r], volume[r], RELATIVE_TOLERANCE)]
    log_text += '  Harvested volume of the species ({}) = active volume: {}\n'.format(
        ', '.join(HARVESTED_VOLUME_COLUMNS.values()),
        'for all active stands' if len(differing) == 0 else 'NOT for stands {}'.format(
            ', '.join(str(x) for x in differing)))
    if differing:
        warn_text += 'WARNING: the harvested volume of the species differs from the active volume for stands ' \
                     '{}\n'.format(', '.join(str(x) for x in differing))
    # Active stands where the dominant species is not harvested, but other species are: the harvest share of the
    # area is then the harvest share of the stand's volume (Total hogst / Total), see core/forvaltning.py
    fallback = [r for r in np.where(is_active)[0] if bool(forvaltning[HARVEST_FALLBACK_KEY].iloc[r])]
    descriptions = ['{} ({}, {} hogst% = 0, harvest share of the volume {:.3f})'.format(
        forvaltning[ID].iloc[r], forvaltning[SPECIES_KEY].iloc[r], forvaltning[SPECIES_KEY].iloc[r],
        number(forvaltning[HARVEST_FRACTION_KEY].iloc[r])) for r in fallback]
    log_text += '  Dominant species not harvested, but other species are: {}\n'.format(
        ', '.join(descriptions) if descriptions else 'none')
    if descriptions:
        warn_text += 'WARNING: in these active stands, the dominant species is not harvested, but other species ' \
                     'are. Their active area is calculated with the harvest share of the stand\'s volume ' \
                     '(Total hogst / Total) instead of the hogst% of the dominant species. Check the hogst% in ' \
                     'the Forvaltning sheet: {}\n'.format(', '.join(descriptions))
    # Active stands without active area: their volume can not be exported to Heureka
    no_area = [forvaltning[ID].iloc[r] for r in np.where(is_active)[0]
               if volume[r] > 0 and not number(forvaltning[ACTIVE_AREA_KEY].iloc[r]) > 0]
    if no_area:
        log_text += '  Active volume, but no active area: {}\n'.format(', '.join(str(x) for x in no_area))
        warn_text += 'WARNING: active stands with active volume, but no active area, their volume is not ' \
                     'exported to Heureka: {}\n'.format(', '.join(str(x) for x in no_area))
    return log_text, warn_text, checks


def check_exported_volume(tables, active, results, log_text, warn_text, checks):
    """
    2b. With the Forvaltning sheet (area weighted, arithmetic mean), the volume exported to Heureka, V x ProdArea
    (Vol/daa x active area of the average stand), is the active volume of its stands
    """
    if VOLUME_CHECK_VERSION not in results:
        return log_text, warn_text
    table = tables['forvaltning'].set_index(ID)
    log_text += ' The volume exported to Heureka (Vol/daa x active area, version {})\n'.format(
        version_name(VOLUME_CHECK_VERSION))
    total = 0.
    for species, values in results[VOLUME_CHECK_VERSION].items():
        exported = values[VOLUME_PER_DAA_KEY] * values[AREA_KEY]
        total += exported
        expected = table.loc[list(active['forvaltning'][species]), ACTIVE_VOLUME_KEY].map(number).sum()
        log_text, warn_text = _check('Exported volume {} (m3 ub) against the active volume'.format(species),
                                     exported, expected, log_text, warn_text, checks)
    expected = table[ACTIVE_VOLUME_KEY].map(number).sum()
    log_text, warn_text = _check('Exported volume, all species (m3 ub) against the active volume', total, expected,
                                 log_text, warn_text, checks)
    return log_text, warn_text


# ---------------------------------------------------------------------------------------------------------------
# 3. Independent recalculation
# ---------------------------------------------------------------------------------------------------------------

def independent_average(table, stand_ids, version, key):
    """
    One value of an average stand, calculated directly from the stand table with numpy (without the averaging
    code of core/stands.py)
    """
    _, weighting, mean = version
    rows = table[table[ID].astype(str).isin([str(i) for i in stand_ids])]
    area = rows[ACTIVE_AREA_KEY].map(number).to_numpy()
    if key == AREA_KEY:
        return area.sum()
    if weighting == 'area':
        w = area
    elif weighting == 'volume':
        w = rows[ACTIVE_VOLUME_KEY if ACTIVE_VOLUME_KEY in rows else 'Total'].map(number).to_numpy()
    else:
        w = area * rows[TREES_KEY].map(number).to_numpy()
    x = rows[key].map(number).to_numpy()
    if mean == 'geometric' and key in fossagrim_keys_geometric_mean:
        return math.exp((w * np.log(x)).sum() / w.sum())
    return (w * x).sum() / w.sum()


def check_independently(tables, active, results, log_text, warn_text):
    """3. Every average of every version, recalculated without the library, must be the same"""
    n, differing = 0, []
    for version, species_results in results.items():
        source = version[0]
        for species, values in species_results.items():
            for key in COMPARED_KEYS:
                expected = independent_average(tables[source], active[source][species], version, key)
                if math.isnan(expected) and math.isnan(values[key]):
                    continue
                n += 1
                if not close(values[key], expected, RELATIVE_TOLERANCE):
                    differing.append('{} {} {}: library {}, independent {}'.format(
                        version_name(version), species, short_key(key), fmt(values[key]), fmt(expected)))
    log_text += '\n3. Independent recalculation of every average: {} values compared, {}\n'.format(
        n, 'all the same' if not differing else '{} differ'.format(len(differing)))
    for text in differing:
        log_text += '  {}\n'.format(text)
        warn_text += 'WARNING: independent recalculation differs: {}\n'.format(text)
    return log_text, warn_text


# ---------------------------------------------------------------------------------------------------------------
# 4. The QC workbook, with the averages calculated by Excel formulas
# ---------------------------------------------------------------------------------------------------------------

def _cell(row, col, absolute=True):
    """A1 style reference of a zero-based (row, col)"""
    from xlsxwriter.utility import xl_rowcol_to_cell
    return xl_rowcol_to_cell(row, col, row_abs=absolute, col_abs=absolute)


def _write_number(ws, row, col, value, fmt_=None):
    if value is None or (isinstance(value, float) and not math.isfinite(value)):
        ws.write_blank(row, col, None, fmt_)
    else:
        ws.write_number(row, col, float(value), fmt_)


def write_qc_workbook(qc_file, tables, active, results, checks):
    """
    4. The QC workbook:
        Versions:  every version side by side per tree species, with the difference in % to the old version
        Averages:  for every version and tree species, the Python value of every averaged column, the same
                   average calculated by an Excel formula from the Stands sheet, and the difference
        Stands:    the active stands of both sheets, with their weights (and ln(x) for the geometric means)
        Checks:    the checks of the Forvaltningsplan against Excel's totals (see check_forvaltningsplan())
    The Excel formulas are calculated when the workbook is opened in Excel.
    """
    import xlsxwriter

    wb = xlsxwriter.Workbook(qc_file, {'nan_inf_to_errors': True})
    bold = wb.add_format({'bold': True, 'text_wrap': True, 'valign': 'top'})
    number_format = wb.add_format({'num_format': '0.0000'})
    percent = wb.add_format({'num_format': '0.00%'})
    red = wb.add_format({'bg_color': '#FFC7CE', 'font_color': '#9C0006'})
    green = wb.add_format({'bg_color': '#C6EFCE', 'font_color': '#006100'})

    ws_versions = wb.add_worksheet('Versions')
    ws_averages = wb.add_worksheet('Averages')
    ws_stands = wb.add_worksheet('Stands')
    ws_checks = wb.add_worksheet('Checks')

    # --- Stands: one row per active stand and source --------------------------------------------------------
    weight_columns = ['Weight area', 'Weight volume', 'Weight trees']
    stand_headers = ['Sheet', 'Species', ID] + weight_columns + [short_key(k) for k in COMPARED_KEYS[1:]]
    ln_keys = [k for k in COMPARED_KEYS[1:] if k in fossagrim_keys_geometric_mean]
    stand_headers += ['ln({})'.format(short_key(k)) for k in ln_keys]
    for c, header in enumerate(stand_headers):
        ws_stands.write(0, c, header, bold)
    column_of = {header: c for c, header in enumerate(stand_headers)}
    r = 1
    for source in STAND_SOURCES:
        table = tables[source]
        rows_of = {str(i): k for k, i in enumerate(table[ID])}
        for species, stand_ids in active[source].items():
            for stand_id in stand_ids:
                k = rows_of[str(stand_id)]
                area = number(table[ACTIVE_AREA_KEY].iloc[k])
                volume = number(table[ACTIVE_VOLUME_KEY if ACTIVE_VOLUME_KEY in table.keys() else 'Total'].iloc[k])
                ws_stands.write(r, 0, source)
                ws_stands.write(r, 1, species)
                ws_stands.write(r, 2, str(stand_id))
                _write_number(ws_stands, r, 3, area)
                _write_number(ws_stands, r, 4, volume)
                _write_number(ws_stands, r, 5, area * number(table[TREES_KEY].iloc[k]))
                for key in COMPARED_KEYS[1:]:
                    _write_number(ws_stands, r, column_of[short_key(key)], number(table[key].iloc[k]))
                for key in ln_keys:
                    x = _cell(r, column_of[short_key(key)], absolute=False)
                    ws_stands.write_formula(r, column_of['ln({})'.format(short_key(key))],
                                            '=IF(AND(ISNUMBER({0}),{0}>0),LN({0}),"")'.format(x), None, '')
                r += 1
    last_stand_row = r - 1

    def stand_range(header):
        c = column_of[header]
        return "Stands!{}:{}".format(_cell(1, c), _cell(last_stand_row, c))

    # --- Averages: Python value | Excel formula | difference ------------------------------------------------
    fixed = ['Version', 'Sheet', 'Weighting', 'Mean', 'Species']
    for c, header in enumerate(fixed):
        ws_averages.write(1, c, header, bold)
    ws_averages.write(0, 0, 'Python: the library result. Excel: the same average calculated with a formula from the '
                            'Stands sheet (calculated when opened in Excel). Difference: Excel - Python', None)
    for j, key in enumerate(COMPARED_KEYS):
        c = len(fixed) + 3 * j
        ws_averages.write(1, c, '{}\nPython'.format(short_key(key)), bold)
        ws_averages.write(1, c + 1, '{}\nExcel'.format(short_key(key)), bold)
        ws_averages.write(1, c + 2, '{}\nDifference'.format(short_key(key)), bold)
    sheet_range, species_range = stand_range('Sheet'), stand_range('Species')
    weight_range = {'area': stand_range('Weight area'), 'volume': stand_range('Weight volume'),
                    'trees': stand_range('Weight trees')}
    r = 2
    for version, species_results in results.items():
        source, weighting, mean = version
        for species, values in species_results.items():
            for c, text in enumerate([version_name(version), source, weighting, mean, species]):
                ws_averages.write(r, c, text)
            # The stands of this sheet (column B) and species (column E)
            mask = '({}=$B{})*({}=$E{})'.format(sheet_range, r + 1, species_range, r + 1)
            for j, key in enumerate(COMPARED_KEYS):
                c = len(fixed) + 3 * j
                python_value = values[key]
                _write_number(ws_averages, r, c, python_value, number_format)
                if not math.isfinite(python_value):
                    continue
                if key == AREA_KEY:
                    formula = '=SUMPRODUCT({m}*{a})'.format(m=mask, a=weight_range['area'])
                elif mean == 'geometric' and key in fossagrim_keys_geometric_mean:
                    formula = '=EXP(SUMPRODUCT({m}*{w}*{x})/SUMPRODUCT({m}*{w}))'.format(
                        m=mask, w=weight_range[weighting], x=stand_range('ln({})'.format(short_key(key))))
                else:
                    formula = '=SUMPRODUCT({m}*{w}*{x})/SUMPRODUCT({m}*{w})'.format(
                        m=mask, w=weight_range[weighting], x=stand_range(short_key(key)))
                ws_averages.write_formula(r, c + 1, formula, number_format, 'not calculated')
                ws_averages.write_formula(r, c + 2, '=IF(ISNUMBER({e}),{e}-{p},"")'.format(
                    e=_cell(r, c + 1, False), p=_cell(r, c, False)), number_format, '')
            r += 1
    last_average_row = r - 1
    for j in range(len(COMPARED_KEYS)):
        c = len(fixed) + 3 * j + 2
        target = '{}:{}'.format(_cell(2, c, False), _cell(last_average_row, c, False))
        first, python_first = _cell(2, c, False), _cell(2, c - 2, False)
        ws_averages.conditional_format(target, {
            'type': 'formula', 'format': red,
            'criteria': '=AND(ISNUMBER({d}),ABS({d})>{t}*MAX(1,ABS({p})))'.format(
                d=first, p=python_first, t=EXCEL_TOLERANCE)})
        ws_averages.conditional_format(target, {
            'type': 'formula', 'format': green, 'criteria': '=ISNUMBER({d})'.format(d=first)})
    ws_averages.freeze_panes(2, len(fixed))
    ws_averages.set_column(0, 0, 32)
    ws_averages.set_column(len(fixed), len(fixed) + 3 * len(COMPARED_KEYS), 12)

    # --- Versions: side by side, with the difference to the old version -------------------------------------
    old = results.get(OLD_VERSION, {})
    ws_versions.write(0, 0, 'The average stands of every version. Difference: (version - old) / old', None)
    r = 2
    for species in old:
        ws_versions.write(r, 0, species, bold)
        for i, version in enumerate(VERSIONS):
            ws_versions.write(r, 1 + 2 * i, version_name(version), bold)
            ws_versions.write(r, 2 + 2 * i, 'Difference to old', bold)
        r += 1
        for key in COMPARED_KEYS:
            ws_versions.write(r, 0, short_key(key))
            for i, version in enumerate(VERSIONS):
                value = results.get(version, {}).get(species, {}).get(key, math.nan)
                _write_number(ws_versions, r, 1 + 2 * i, value, number_format)
                reference = old[species][key]
                if version != OLD_VERSION and math.isfinite(value) and math.isfinite(reference) and reference != 0:
                    ws_versions.write_number(r, 2 + 2 * i, (value - reference) / reference, percent)
            r += 1
        r += 1
    ws_versions.set_column(0, 0, 26)
    ws_versions.set_column(1, 2 * len(VERSIONS), 13)
    ws_versions.freeze_panes(0, 1)

    # --- Checks ------------------------------------------------------------------------------------------------
    for c, header in enumerate(['Check', 'Python', 'Excel (Forvaltningsplan)', 'OK']):
        ws_checks.write(0, c, header, bold)
    for r, (name, python_value, excel_value, ok) in enumerate(checks, start=1):
        ws_checks.write(r, 0, name)
        for c, value in [(1, python_value), (2, excel_value)]:
            if isinstance(value, (int, float)):
                _write_number(ws_checks, r, c, value, number_format)
            else:
                ws_checks.write(r, c, '' if value is None else str(value))
        ws_checks.write(r, 3, 'OK' if ok else 'DIFFERS', green if ok else red)
    ws_checks.set_column(0, 0, 40)
    ws_checks.set_column(1, 2, 22)

    ws_stands.freeze_panes(1, 3)
    wb.close()


# ---------------------------------------------------------------------------------------------------------------

def write_version_csv_files(stand_file, project_name, output_folder, active, log_text):
    """The Heureka stand register of every version, so they can be compared or imported side by side"""
    log_text += '\nHeureka stand register of every version:\n'
    for version in VERSIONS:
        source, weighting, mean = version
        csv_file = os.path.join(output_folder, '{} Averaged stand data {} {} {}.csv'.format(project_name, *version))
        try:
            export_fossagrim_stand_to_heureka(stand_file, csv_file, average_over=active[source], stand_id_key=ID,
                                              sheet_name=FORVALTNINGSPLAN_DATA_SHEET,
                                              average_name='{} '.format(project_name), source=source,
                                              weighting=weighting, mean=mean)
            log_text += '  {}\n'.format(os.path.basename(csv_file))
        except ValueError as err_msg:
            log_text += '  {}: not written, {}\n'.format(version_name(version), err_msg)
    return log_text


def qc_averages(stand_file, project_name, output_folder=None, write_csv=False):
    """
    Runs all checks and writes the log file, the QC workbook, and the warning file if any inconsistencies were
    found (see the module doc string). Old log and warning files of the same project are removed first.

    :return:
        str, str: the log text and the warning text (empty if no inconsistencies were found)
    """
    from datetime import datetime

    if output_folder is None:
        output_folder = os.path.dirname(os.path.abspath(stand_file))
    log_file = os.path.join(output_folder, 'qc_averages_log {}.txt'.format(project_name))
    warn_file = os.path.join(output_folder, 'WARNING qc_averages {}.txt'.format(project_name))
    qc_file = os.path.join(output_folder, '{} QC averages.xlsx'.format(project_name))
    for old_file in [log_file, warn_file]:
        if os.path.exists(old_file):
            os.remove(old_file)

    log_text = 'QC of the average stands done {}\n'.format(str(datetime.now()))
    log_text += ' Using Forvaltningsplan: {}\n'.format(os.path.basename(stand_file))
    log_text += ' Old version: {} ({})\n'.format(version_name(OLD_VERSION), average_description())
    warn_text = ''

    tables, active = load_stands(stand_file)
    results, warn_text = calculate_versions(tables, active, warn_text)
    log_text = compare_versions(results, log_text)
    log_text, warn_text, checks = check_forvaltningsplan(stand_file, tables, active, log_text, warn_text)
    log_text, warn_text = check_exported_volume(tables, active, results, log_text, warn_text, checks)
    log_text, warn_text = check_independently(tables, active, results, log_text, warn_text)
    write_qc_workbook(qc_file, tables, active, results, checks)
    log_text += '\n4. Excel: the averages are calculated with Excel formulas in {}\n' \
                '   (sheet Averages, open it in Excel to calculate them)\n'.format(os.path.basename(qc_file))
    if write_csv:
        log_text = write_version_csv_files(stand_file, project_name, output_folder, active, log_text)

    with open(log_file, 'w', encoding='utf-8') as f:
        f.write(log_text)
    if len(warn_text) > 0:
        with open(warn_file, 'w', encoding='utf-8') as f:
            f.write(warn_text)
        print(warn_text)
    print('QC of the average stands written to {}'.format(output_folder))
    return log_text, warn_text


def main(argv=None):
    parser = argparse.ArgumentParser(
        description='Compare the versions of the average stands, and double-check the calculations')
    parser.add_argument('stand_file', help='Full path name of the Forvaltningsplan Excel file')
    parser.add_argument('project_name', help='Name of the project, used in the names of the output files')
    parser.add_argument('--output-folder', help='Folder of the output files (default: the folder of the '
                                                'Forvaltningsplan)')
    parser.add_argument('--write-csv', action='store_true',
                        help='Also write the Heureka stand register of every version')
    args = parser.parse_args(argv)
    qc_averages(args.stand_file, args.project_name, args.output_folder, args.write_csv)


if __name__ == '__main__':
    main()
