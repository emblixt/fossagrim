"""
Reading the stands from the 'Forvaltning' sheet of the Forvaltningsplan, as an alternative to the 'data' sheet.

The 'data' sheet ignores how much of each stand is harvested, so its productive area overestimates the active
area. The 'Forvaltning' sheet holds the harvest share of each species ('Gran hogst%', 'Furu hogst%', 'Lauv hogst%').
read_forvaltning_sheet() returns a table with the same column names as the data sheet (as read with
common.read_excel), so that stands.average_over_stands() and stands.arrange_export_of_one_stand() can be used on it
unchanged, with these differences:
    'Prod.areal'            the active area: productive area x harvest share of the dominant species
                            x Proj area x Proj vol
    'Prod.areal (total)'    the original productive area
    'Active volume'         Total hogst x Proj area x Proj vol (the same as Excel's 'Active' volume column)
    'Harvest fraction'      harvest share of the dominant species. If it is 0, but other species are harvested,
                            the harvest share of the stand's volume (Total hogst / Total) is used instead
    'Harvest share from volume'   True for the stands where that fallback was used
    'Gran', 'Furu', 'Lauv'  the harvested volume of each species ('<species> hogst', i.e. its volume x its own
                            hogst%) x Proj area x Proj vol, so PropSpruce/PropPine/PropBirch are those of the
                            harvested volume
    'Total'                 the active volume
    '<species> (standing)', 'Total (standing)'    the standing volumes (the volume columns of the data sheet)
    'Vol/daa'               not in the Forvaltning sheet, calculated as active volume / active area, so the volume
                            exported to Heureka (V x ProdArea) is the active volume
    'Tilvekst/daa'          not in the Forvaltning sheet, left empty (NaN). It is not exported to Heureka
    'Areal status', 'Volum status'   from 'Proj area' and 'Proj vol' (the data sheet copies these columns)
    InventoryYear, Altitude, Latitude, Peat, SoilMoistureCode, VegetationType
                            project wide values from the top of the sheet, copied into every stand (as in the
                            data sheet)

Layout of the sheet (see FORVALTNING_* in utils/definitions.py):
    rows 1 - 6:  title, and the project wide values (a label, with the value to its right)
    row 7:       headers of the stand list (Gnr, Bnr, ..., Proj area, Proj vol, Active, ...)
    row 8:       Excel's totals of the stand list, and the headers of the per stand parameters (Fossagrim ID,
                 Trees pr mål, ...) to the right of it
    row 9...:    one stand per row

The values are the ones Excel calculated when the file was last saved. A file that was never saved by Excel (e.g.
written by a script) has no calculated values, and can not be read.
"""
import math

import numpy as np
import openpyxl
import pandas as pd

from Fossagrim.core.common import my_float
from Fossagrim.utils.definitions import (
    FORVALTNINGSPLAN_QC_SHEET, FORVALTNINGSPLAN_QC_HEADER_ROW, FORVALTNING_STAND_COLUMNS, FORVALTNING_PROJECT_VALUES,
    FORVALTNING_VOLUME_WEIGHTED_BONITET, FORVALTNING_EXCEL_ACTIVE_AREA, FORVALTNING_EXCEL_ACTIVE_VOLUME,
    FORVALTNING_EXCEL_SPECIES_AREA, SPECIES_KEY, SPECIES_NAMES, SPECIES_HARVEST_COLUMN,
    HEUREKA_SITE_INDEX_SPECIES, ACTIVE_AREA_KEY, TOTAL_AREA_KEY, ACTIVE_VOLUME_KEY, HARVEST_FRACTION_KEY,
    HARVEST_FALLBACK_KEY, HARVESTED_VOLUME_COLUMNS, STANDING_VOLUME_KEYS, fossagrim_standdata_keys)

VOLUME_PER_DAA_KEY = 'Vol\n/\ndaa'
GROWTH_PER_DAA_KEY = 'Tilvekst\n/\ndaa'
BONITET_SHEET = 'Bonitet'


def normalize_header(text):
    """Header text without leading/trailing white space, with single spaces, and in lower case"""
    return ' '.join(str(text).split()).casefold()


def number(x):
    """my_float() that returns NaN for empty cells and text that is not a number"""
    if x is None or (isinstance(x, str) and x.strip() == ''):
        return math.nan
    try:
        return my_float(x)
    except ValueError:
        return math.nan


def _zero_if_nan(x):
    return 0. if math.isnan(x) else x


def _load_rows(stand_file, sheet_name):
    """All rows of a sheet as lists of the values Excel calculated, or None if the file is locked"""
    try:
        wb = openpyxl.load_workbook(stand_file, read_only=True, data_only=True)
    except PermissionError as err_msg:
        print(err_msg)
        print('Is the file open in Excel? Close it and try again.')
        return None
    try:
        if sheet_name not in wb.sheetnames:
            raise ValueError('{} has no sheet "{}"'.format(stand_file, sheet_name))
        return [list(row) for row in wb[sheet_name].iter_rows(values_only=True)]
    finally:
        wb.close()


def header_columns(rows, header=FORVALTNINGSPLAN_QC_HEADER_ROW):
    """
    The column indexes (zero-based) of each header of the Forvaltning sheet, as
    {normalized header: [column index, ...]}, left to right. The headers of the stand list (row header + 1) come
    first, then the text cells of the row below it (the headers of the per stand parameters).
    """
    columns = {}
    for row in [rows[header], rows[header + 1]]:
        for c, value in enumerate(row):
            if isinstance(value, str) and value.strip() != '':
                columns.setdefault(normalize_header(value), []).append(c)
    return columns


def find_column(columns, names, required=True, after=None, before=None):
    """
    The left most column index whose header is one of 'names' (and that lies between the columns 'after' and
    'before', when given). Raises ValueError if 'required' and not found, else returns None.
    """
    for name in names:
        for c in columns.get(normalize_header(name), []):
            if (after is None or c > after) and (before is None or c < before):
                return c
    if required:
        raise ValueError('Column {} not found in the "{}" sheet'.format(
            ' / '.join('"{}"'.format(n.replace('\n', ' ')) for n in names), FORVALTNINGSPLAN_QC_SHEET))
    return None


def project_values(rows, header=FORVALTNINGSPLAN_QC_HEADER_ROW):
    """
    The project wide values above the stand list, as {label (normalized): value}. The value of a label is the
    first non-empty cell to its right.
    """
    values = {}
    for row in rows[:header]:
        for c, cell in enumerate(row):
            if isinstance(cell, str) and cell.strip() != '':
                value = next((v for v in row[c + 1:] if v not in (None, '')), None)
                values.setdefault(normalize_header(cell), value)
    return values


def species_of(norwegian_name):
    """English species name (key of SPECIES_NAMES) of a value in the SPECIES_KEY column, or None"""
    for species, names in SPECIES_NAMES.items():
        if norwegian_name in names:
            return species
    return None


def _is_stand(row, id_columns):
    """True if the row is a stand, and not one of the empty (zero) rows at the end of the sheet"""
    return any(row[c] not in (None, '', 0, '0') for c in id_columns)


def read_forvaltning_sheet(stand_file, sheet_name=FORVALTNINGSPLAN_QC_SHEET, header=FORVALTNINGSPLAN_QC_HEADER_ROW):
    """
    Reads the stands of the Forvaltning sheet into the same table layout as the data sheet (see the module doc
    string for the differences).

    :param stand_file:
        str
        Full path name of the Forvaltningsplan Excel file
    :param sheet_name:
        str
    :param header:
        int
        Zero-based row index of the headers of the stand list
    :return:
        pandas DataFrame with one row per stand, or None if the file is locked (open in Excel)
    """
    rows = _load_rows(stand_file, sheet_name)
    if rows is None:
        return None
    columns = header_columns(rows, header)
    if len(columns) == 0:
        raise ValueError('No headers found in row {} of the "{}" sheet of {}. Has the file been saved by Excel? '
                         'Only the values calculated by Excel can be read.'.format(header + 1, sheet_name, stand_file))
    index = {key: find_column(columns, names) for key, names in FORVALTNING_STAND_COLUMNS.items()}
    top = project_values(rows, header)
    project = {key: top.get(normalize_header(label)) for key, label in FORVALTNING_PROJECT_VALUES.items()}

    id_columns = [index['Gnr'], index['Bnr'], index['Bestand']]
    records = []
    for row in rows[header + 2:]:
        if not _is_stand(row, id_columns):
            continue
        record = {key: row[c] for key, c in index.items()}
        record.update(project)

        total_area = number(record['Prod.areal'])
        status = _zero_if_nan(number(record['Areal status'])) * _zero_if_nan(number(record['Volum status']))
        species = species_of(record[SPECIES_KEY])
        harvest = _zero_if_nan(number(record[SPECIES_HARVEST_COLUMN[species]])) if species is not None else 0.
        active_volume = _zero_if_nan(number(record['Total hogst'])) * status
        standing_total = number(record['Total'])

        # When only other species than the dominant one are harvested, the harvest share of the stand's volume
        # (Total hogst / Total, i.e. 'Total hogst%') is used instead, so that its active volume is not lost
        fallback = harvest == 0. and active_volume > 0. and standing_total > 0.
        if fallback:
            harvest = _zero_if_nan(number(record['Total hogst'])) / standing_total
        record[HARVEST_FALLBACK_KEY] = fallback

        active_area = _zero_if_nan(total_area) * harvest * status
        record[TOTAL_AREA_KEY] = total_area
        record[HARVEST_FRACTION_KEY] = harvest
        record[ACTIVE_AREA_KEY] = active_area
        record[ACTIVE_VOLUME_KEY] = active_volume
        # The volumes that are exported to Heureka are the harvested ones (see STANDING_VOLUME_KEYS)
        for key, standing_key in STANDING_VOLUME_KEYS.items():
            record[standing_key] = number(record[key])
        for key, harvested in HARVESTED_VOLUME_COLUMNS.items():
            record[key] = _zero_if_nan(number(record[harvested])) * status
        record['Total'] = active_volume
        # Volume per daa of the active area, so that active area x Vol/daa = active volume. Stands without active
        # area (not active, or no harvest of the dominant species) keep the standing volume per daa
        if active_area > 0:
            record[VOLUME_PER_DAA_KEY] = active_volume / active_area
        else:
            record[VOLUME_PER_DAA_KEY] = standing_total / total_area if total_area > 0 else math.nan
        record[GROWTH_PER_DAA_KEY] = math.nan
        records.append(record)

    # Same column order as the data sheet, followed by the columns that only the Forvaltning sheet has
    extra = [key for key in FORVALTNING_STAND_COLUMNS if key not in fossagrim_standdata_keys] + \
        [TOTAL_AREA_KEY, ACTIVE_VOLUME_KEY, HARVEST_FRACTION_KEY, HARVEST_FALLBACK_KEY] + \
        list(STANDING_VOLUME_KEYS.values())
    table = pd.DataFrame(records, columns=list(fossagrim_standdata_keys) + [k for k in extra
                                                                             if k not in fossagrim_standdata_keys])
    return table


def read_excel_totals(stand_file, sheet_name=FORVALTNINGSPLAN_QC_SHEET, header=FORVALTNINGSPLAN_QC_HEADER_ROW):
    """
    The values Excel calculated in the Forvaltningsplan, used to double-check the Python calculations
    (see qc_averages.py). The active area in Excel does NOT include the harvest share.

    :return:
        dict (values are None when not found)
        'active_area':              total active area (daa), Excel's 'Active' area column (Proj area x Proj vol
                                    x Productive)
        'active_area_per_species':  {Norwegian species name: active area}, the columns after 'Active'
        'active_volume':            total active volume (m3 ub), Excel's 'Active' volume column
        'volume_weighted_bonitet':  the bonitet with the largest active volume
        'active_volume_per_bonitet': {bonitet: active volume}, from the 'Proj act vol' column of the Bonitet sheet
    """
    rows = _load_rows(stand_file, sheet_name)
    columns = header_columns(rows, header)
    totals = rows[header + 1]
    area_column = find_column(columns, FORVALTNING_EXCEL_ACTIVE_AREA)
    volume_column = find_column(columns, FORVALTNING_EXCEL_ACTIVE_VOLUME, after=area_column)

    per_species = {}
    for name in HEUREKA_SITE_INDEX_SPECIES:
        c = find_column(columns, FORVALTNING_EXCEL_SPECIES_AREA.get(name, [name]), required=False,
                        after=area_column, before=volume_column)
        if c is not None:
            per_species[name] = totals[c]

    result = {
        'active_area': totals[area_column],
        'active_area_per_species': per_species,
        'active_volume': totals[volume_column],
        'volume_weighted_bonitet': project_values(rows, header).get(
            normalize_header(FORVALTNING_VOLUME_WEIGHTED_BONITET)),
        'active_volume_per_bonitet': {},
    }

    try:
        bonitet_rows = _load_rows(stand_file, BONITET_SHEET)
    except ValueError:
        return result
    for r, row in enumerate(bonitet_rows):
        headers = [normalize_header(v) if isinstance(v, str) else None for v in row]
        if 'norsk bonitet' in headers and 'proj act vol' in headers:
            name_c, volume_c = headers.index('norsk bonitet'), headers.index('proj act vol')
            for data_row in bonitet_rows[r + 1:]:
                if data_row[name_c] not in (None, ''):
                    result['active_volume_per_bonitet'][data_row[name_c]] = data_row[volume_c]
            break
    return result


def unadjusted_active_area(table):
    """Active area of each stand without the harvest share, as Excel calculates it (Proj area x Proj vol x area)"""
    return np.array([_zero_if_nan(number(a)) * _zero_if_nan(number(s1)) * _zero_if_nan(number(s2))
                     for a, s1, s2 in zip(table[TOTAL_AREA_KEY], table['Areal status'], table['Volum status'])])
