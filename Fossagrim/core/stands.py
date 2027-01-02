"""
Reading stands from the Fossagrim "Forvaltningsplan" (a.k.a. "Bestandsutvalg") Excel file, averaging them
per tree species, and exporting them to a stand register csv file that Heureka can import.

See https://www.heurekaslu.se/wiki/Import_of_stand_register for the parameters used by Heureka.

Typical flow (see create_heureka_input_files.py):
    get_active_forests_from_stand()      -> which stands are active, grouped per species
    export_fossagrim_stand_to_heureka()  -> average_over_stands() + arrange_export_of_one_stand() + write_csv_file()

The average stands can be calculated in several ways (see STAND_SOURCES, WEIGHTINGS and MEANS in
utils/definitions.py). The defaults, source='data', weighting='area' and mean='arithmetic', are the original method.
"""
import numpy as np
import pandas as pd

from Fossagrim.core.common import my_float, read_excel, write_csv_file
from Fossagrim.core.forvaltning import read_forvaltning_sheet
from Fossagrim.utils.definitions import (
    heureka_mandatory_standdata_keys, heureka_standdata_keys, heureka_standdata_desc,
    fossagrim_keys_to_average_over, fossagrim_keys_to_sum_over, fossagrim_keys_to_most_of,
    fossagrim_keys_geometric_mean, derived_keys_to_sum_over, derived_keys_to_average_over,
    FORVALTNINGSPLAN_VOLUME_UNIT, VOLUME_TO_M3SK, translate_keys_from_fossagrim_to_heureka,
    FORVALTNINGSPLAN_HEADER_ROW, SPECIES_KEY, UNPRODUCTIVE_SPECIES, SPECIES_NAMES,
    HEUREKA_SITE_INDEX_SPECIES, STAND_SOURCES, WEIGHTINGS, MEANS, DEFAULT_STAND_SOURCE, DEFAULT_WEIGHTING,
    DEFAULT_MEAN, ACTIVE_AREA_KEY, ACTIVE_VOLUME_KEY, TOTAL_AREA_KEY, HEUREKA_MAX_NOTE_LENGTH)

# Non-default Heureka keys that are always exported in addition to heureka_mandatory_standdata_keys
EXTRA_EXPORT_KEYS = ['PlantDensity', 'UserDefinedVariable2_RotationPeriod', 'UserDefinedVariable3_ThinningYear']

DEFAULT_AVERAGE_NAME = 'Avg Stand'
TREES_PER_DAA_KEY = 'Antall trær pr mål'


def check_option(value, options, name):
    """Raises ValueError if 'value' is not one of 'options'"""
    if value not in options:
        raise ValueError('{} must be one of {}, not "{}"'.format(name, ', '.join(options), value))


def read_stands(stand_file, source=DEFAULT_STAND_SOURCE, header=None, sheet_name=None):
    """
    Reads the stands of the Forvaltningsplan

    :param stand_file:
        str
        Full path name of the Forvaltningsplan Excel file
    :param source:
        str
        'data': the data sheet (header and sheet_name can be given, default FORVALTNINGSPLAN_HEADER_ROW and the
        first sheet). 'forvaltning': the Forvaltning sheet, see core/forvaltning.py (header and sheet_name are
        ignored)
    :param header:
        int
    :param sheet_name:
        str or int
    :return:
        pandas DataFrame with one row per stand, or None if the file is locked (open in Excel)
    """
    check_option(source, STAND_SOURCES, 'source')
    if source == 'forvaltning':
        return read_forvaltning_sheet(stand_file)
    if sheet_name is None:
        sheet_name = 0  # Reads only first sheet, opposite to pandas default were None reads all sheets.
    if header is None:
        header = FORVALTNINGSPLAN_HEADER_ROW
    return read_excel(stand_file, header, sheet_name)


def stand_weights(table, rows, weighting=DEFAULT_WEIGHTING):
    """
    The weight of each stand in 'rows' (row indexes of 'table') when averaging:
        'area':   active area ('Prod.areal')
        'volume': active volume ('Active volume' when the table has it (Forvaltning sheet), otherwise 'Total')
        'trees':  number of active trees, 'Antall trær pr mål' x active area
    """
    check_option(weighting, WEIGHTINGS, 'weighting')
    area = np.array([my_float(_x) for _x in table[ACTIVE_AREA_KEY].iloc[rows]])
    if weighting == 'area':
        return area
    if weighting == 'volume':
        volume_key = ACTIVE_VOLUME_KEY if ACTIVE_VOLUME_KEY in table.keys() else 'Total'
        return np.array([my_float(_x) for _x in table[volume_key].iloc[rows]])
    return area * np.array([my_float(_x) for _x in table[TREES_PER_DAA_KEY].iloc[rows]])


def weighted_mean(values, weights, geometric=False, label=''):
    """
    Weighted arithmetic mean sum(w * x) / sum(w), or weighted geometric mean exp(sum(w * ln(x)) / sum(w)).
    The geometric mean requires all values > 0; otherwise a ValueError naming 'label' is raised.
    """
    if not geometric:
        return np.sum(weights * values) / np.sum(weights)
    if np.any(~(values > 0)):
        raise ValueError('The geometric mean of {} needs values > 0, but got {}'.format(
            label, ', '.join(str(_x) for _x in values[~(values > 0)])))
    return np.exp(np.sum(weights * np.log(values)) / np.sum(weights))


def area_and_volume_summary(table, average_over, stand_id_key):
    """
    Areas and volumes of each group of stands, to compare the average stands with Excel's totals in the Forvaltning
    sheet. The stands are grouped by their dominant species, as in the Heureka csv file.

    :param table:
        pandas DataFrame
        Stands of the Forvaltning sheet, see read_stands()
    :param average_over:
        dict
        {'Spruce': [stand ids], ...} of the active stands, see get_active_forests_from_stand()
    :param stand_id_key:
        str
    :return:
        pandas DataFrame with one row per group and the row 'Total', and the columns
        'Full area [daa]':       productive area of the stands, Excel's Act.area.gran/furu/lauv
        'Harvested area [daa]':  the harvest adjusted area
        'ProdArea [ha]':         the same area, as exported to Heureka
        'Excel volume [<unit>]': active volume, Excel's Act.vol, in FORVALTNINGSPLAN_VOLUME_UNIT
        'Heureka volume [m3sk]': the same volume in Heureka's unit
    """
    rows = {}
    for group, stand_ids in average_over.items():
        stands = table[table[stand_id_key].isin(stand_ids)]
        rows[group] = [sum(my_float(_x) for _x in stands[key])
                       for key in (TOTAL_AREA_KEY, ACTIVE_AREA_KEY, ACTIVE_VOLUME_KEY)]
    sums = pd.DataFrame.from_dict(rows, orient='index', columns=['full', 'harvested', 'volume'])
    sums.loc['Total'] = sums.sum()
    return pd.DataFrame({
        'Full area [daa]': sums['full'],
        'Harvested area [daa]': sums['harvested'],
        'ProdArea [ha]': sums['harvested'] * 0.1,
        'Excel volume [{}]'.format(FORVALTNINGSPLAN_VOLUME_UNIT): sums['volume'],
        'Heureka volume [m3sk]': sums['volume'] * VOLUME_TO_M3SK[FORVALTNINGSPLAN_VOLUME_UNIT]})


def average_description(source=DEFAULT_STAND_SOURCE, weighting=DEFAULT_WEIGHTING, mean=DEFAULT_MEAN):
    """
    Short description of how the average stands were calculated, used in the Note column of the Heureka csv file.
    The original method gives 'Area weighted average', e.g. 'Volume weighted geometric average (Forvaltning sheet)'
    """
    text = '{} weighted {}average'.format(
        {'area': 'Area', 'volume': 'Volume', 'trees': 'Number of trees'}[weighting],
        'geometric ' if mean == 'geometric' else '')
    if source != DEFAULT_STAND_SOURCE:
        text += ' ({} sheet)'.format(source.capitalize())
    return text


def average_note(description, group, stand_ids, max_length=HEUREKA_MAX_NOTE_LENGTH):
    """
    The text in the Note column of an average stand, e.g. 'Area weighted average for Spruce of stands 1-1, 2-1'

    Heureka fails to simulate the trees when the note is too long. The list of stands is then cut after a whole
    stand id, and ends with the total number of stands, e.g. '... of stands 1-1, 2-1, ... (16 stands)'

    :param description:
        str
        How the average was calculated, see average_description()
    :param group:
        str
        Name of the group of stands, e.g. 'Spruce'
    :param stand_ids:
        list
    :param max_length:
        int
    """
    start = '{} for {} of stands '.format(description, group)
    ids = [str(_x) for _x in stand_ids]
    note = start + ', '.join(ids)
    n = len(ids)
    while len(note) > max_length and n > 0:
        n -= 1
        note = start + ', '.join(ids[:n] + ['... ({} stands)'.format(len(ids))])
    return note[:max_length]


def arrange_export_of_one_stand(row_index, table, extra_keywords_list=None, unique_id=None):
    """
    Collects, translates, and converts the Fossagrim data of one stand into the keys and units used by Heureka

    Unit conversions:
        ProdArea:       daa -> ha
        V:              FORVALTNINGSPLAN_VOLUME_UNIT/daa -> m3sk/ha
        N:              trees/daa -> trees/ha
        PlantDensity:   plants/daa -> plants/ha
        PropPine/PropSpruce/PropBirch: volume fraction of Furu/Gran/Lauv relative to Total
        CountyCode:     always 13

    :param row_index:
        int
        row index (beginning at 0) of table which we want to export
    :param table:
        pandas DataFrame
        Forvaltningsplan table (as read with read_excel, or the output of average_over_stands)
        Each row contains one stand
    :param extra_keywords_list:
        list
        List of non-default keywords from heureka_standdata_keys that we want to add
    :param unique_id:
        str
        When not None, this string is stored in the column "UniqueID" (column DA when opened in Excel).
        It is used as an identifier in the Woods platform to allow us to separate between different versions.
        Only used if 'UniqueID' is in extra_keywords_list.
    :return:
        dict
        Dictionary of keyword: value pairs that can be used by 'write_csv_file'
    """
    key_translation = translate_keys_from_fossagrim_to_heureka()
    keyword_arguments = {}

    if extra_keywords_list is None:
        extra_keywords_list = []

    # Collect the raw values (no unit conversion yet) for all keys that Heureka needs
    for key in heureka_mandatory_standdata_keys + extra_keywords_list:
        keyword_arguments[key] = ''
        if key in key_translation:
            keyword_arguments[key] = table[key_translation[key]][row_index]

    total_volume = table['Total'][row_index]

    # Convert from Fossagrim data and units to Heureka data and units
    for key, value in list(keyword_arguments.items()):
        if key == 'CountyCode':
            keyword_arguments[key] = 13
        elif key in ['InventoryYear', 'SoilMoistureCode', 'VegetationType', 'Peat']:
            try:
                keyword_arguments[key] = int(value)
            except ValueError as err_msg:
                print('For key {}: {}'.format(key, err_msg))
        elif key == 'ProdArea':
            keyword_arguments[key] = value * 0.1  # from daa to ha
        elif key == 'SiteIndexSpecies':
            if value not in HEUREKA_SITE_INDEX_SPECIES:
                raise NotImplementedError('Species "{}" is not recognized as one of {}'.format(
                    value, ', '.join(HEUREKA_SITE_INDEX_SPECIES.keys())))
            keyword_arguments[key] = HEUREKA_SITE_INDEX_SPECIES[value]
        elif key == 'V':
            keyword_arguments[key] = value * 10. * VOLUME_TO_M3SK[FORVALTNINGSPLAN_VOLUME_UNIT]  # to m3sk/ha
        elif key == 'N':
            keyword_arguments[key] = value * 10.  # trees/daa to trees/ha
        elif key == 'PlantDensity':
            keyword_arguments[key] = value * 10.  # plants/daa to plants/ha
        elif key == 'PropPine':
            keyword_arguments[key] = table['Furu'][row_index] / total_volume
        elif key == 'PropSpruce':
            keyword_arguments[key] = table['Gran'][row_index] / total_volume
        elif key == 'PropBirch':
            keyword_arguments[key] = table['Lauv'][row_index] / total_volume
        elif key == 'StandId':
            keyword_arguments[key] = table['Fossagrim ID'][row_index]
        elif key == 'UniqueID':
            keyword_arguments[key] = unique_id

    return keyword_arguments


def _rows_in_group(table, stand_id_key, stand_ids):
    """Row indexes of 'table' whose 'stand_id_key' value is in the list 'stand_ids'"""
    return [i for i, stand_id in enumerate(table[stand_id_key]) if stand_id in stand_ids]


def matched_average_groups(average_over, table, stand_id_key):
    """
    The keys of 'average_over' that match at least one stand in 'table', in the same order as the rows
    that average_over_stands() creates.
    """
    return [group for group in average_over if len(_rows_in_group(table, stand_id_key, average_over[group])) > 0]


def average_over_stands(average_over, table, stand_id_key, average_name, verbose=False,
                        weighting=DEFAULT_WEIGHTING, mean=DEFAULT_MEAN):
    """
    Calculates one weighted "average stand" for each group of stands.

    How each column is treated is decided by the lists in utils/definitions.py:
        'Fossagrim ID', 'Bestand':           set to '<average_name><group name>'
        fossagrim_keys_to_sum_over, derived_keys_to_sum_over:
                                             sum over the stands
        fossagrim_keys_to_average_over, derived_keys_to_average_over:
                                             weighted average (see 'weighting'). With mean='geometric', the
                                             columns in fossagrim_keys_geometric_mean use the weighted geometric
                                             mean, all others the arithmetic mean
        fossagrim_keys_to_most_of:           the value of the stand that is closest to the weighted average
        all other columns:                   copied from the first stand in the group

    :param average_over:
        dict
        dictionary where each item contains a list of strings/int which determines which stands to use in calculating
        average stands. The key is the name of each individual average. eg.
        {
            'Spruce': [67, 68, 70, 72, 75],
            'Pine': [32, 56, 58]
        }
    :param table:
        pandas DataFrame
        Forvaltningsplan table as read with read_excel. Each row contains one stand
    :param stand_id_key:
        str
        Key that is used to identify the stands used in 'average_over'
    :param average_name:
        str
        Given main name of the calculated average stands. The key in 'average_over' is then added, e.g.
        '<average_name>Spruce'
    :param verbose:
        bool
    :param weighting:
        str
        What the averages are weighted by, one of WEIGHTINGS (see stand_weights()). Default 'area'
    :param mean:
        str
        'arithmetic' (default) or 'geometric'
    :return:
        pandas DataFrame
        Same columns as the input table, with one row for each group in 'average_over' that matched at least
        one stand (groups without any matching stands are skipped with a warning)
    """
    check_option(weighting, WEIGHTINGS, 'weighting')
    check_option(mean, MEANS, 'mean')
    avg_table = pd.DataFrame(columns=[_key.strip() for _key in table.keys()])

    for avg_group in average_over:
        if verbose:
            print('Averaging group {}, which contains stands {}'.format(avg_group, average_over[avg_group]))
        average_ind = _rows_in_group(table, stand_id_key, average_over[avg_group])

        if len(average_ind) == 0:
            print('WARNING, no match for average group {}'.format(avg_group))
            continue

        weights = stand_weights(table, average_ind, weighting)
        if not np.sum(weights) > 0:
            raise ValueError('The {} weights of the stands in group {} do not sum to a positive number'.format(
                weighting, avg_group))

        this_row_of_data = []
        for key in table.keys():
            column = table[key].iloc[average_ind]
            if key.strip() in ['Fossagrim ID', 'Bestand']:
                this_data = '{}{}'.format(average_name, avg_group)
                rule = 'Name'
            elif key.strip() in fossagrim_keys_to_sum_over + derived_keys_to_sum_over:
                this_data = np.sum([my_float(_x) for _x in column])
                rule = 'Sum over'
            elif key.strip() in fossagrim_keys_to_average_over + derived_keys_to_average_over:
                geometric = mean == 'geometric' and key.strip() in fossagrim_keys_geometric_mean
                this_data = weighted_mean(np.array([my_float(_x) for _x in column]), weights, geometric,
                                          label='"{}" in group {}'.format(key.strip().replace('\n', ' '), avg_group))
                rule = 'Geometric average over' if geometric else 'Average over'
            elif key.strip() in fossagrim_keys_to_most_of:
                # A weighted 'most of': pick the original value closest to the weighted average
                values = np.array([my_float(_x) for _x in column])
                weighted_average = weighted_mean(values, weights)
                ind = np.argmin((values - weighted_average) ** 2)
                this_data = column.iloc[ind]
                rule = 'Most of'
            else:
                this_data = column.iloc[0]
                rule = 'Copy first'
            if verbose:
                print(' {}: {}: {}'.format(rule, key, this_data))
            this_row_of_data.append(this_data)

        avg_table.loc[len(avg_table)] = this_row_of_data

    return avg_table


def export_fossagrim_stand_to_heureka(read_from_file, write_to_file, this_stand_only=None, average_over=None,
                                      stand_id_key=None, header=None, sheet_name=None, average_name=None,
                                      verbose=False, unique_id=None, source=DEFAULT_STAND_SOURCE,
                                      weighting=DEFAULT_WEIGHTING, mean=DEFAULT_MEAN):
    """
    Load a Fossagrim stand data file (Forvaltningsplan / Bestandsutvalg) and write a stand register csv file
    which Heureka can import.
    See https://www.heurekaslu.se/wiki/Import_of_stand_register for description of parameters used by Heureka

    Unproductive stands (see UNPRODUCTIVE_SPECIES in utils/definitions.py) are never exported.

    :param read_from_file:
        str
        Full path name of the Forvaltningsplan Excel file
    :param write_to_file:
        str
        Full path name of the csv file to write. Overwritten if it exists.
    :param this_stand_only:
        str
        Name of the only stand to export. Ignored when 'average_over' is given
    :param average_over:
        dict
        When given, the area weighted average stands are exported instead of the individual stands.
        See average_over_stands() for the format, eg.
        {
            'Spruce': [67, 68, 70, 72, 75],
            'Pine': [32, 56, 58]
        }
    :param stand_id_key:
        str
        Key that is used to identify the stands used in 'average_over' and 'this_stand_only'. Default 'Bestand'
    :param header:
        int
        Zero-based row index of the column names. Default FORVALTNINGSPLAN_HEADER_ROW. Only used with source='data'
    :param sheet_name:
        str or int
        Default: the first sheet. Only used with source='data'
    :param average_name:
        str
        Prefix of the names of the average stands, see average_over_stands(). Default 'Avg Stand'
    :param verbose:
        bool
    :param unique_id:
        str or int
        When not None, it is stored in column "UniqueID" (column DA when opened in Excel) for each exported stand.
        It is used as an identifier in the Woods platform to allow us to separate between different versions
    :param source:
        str
        Sheet the stands are read from, 'data' (default) or 'forvaltning', see read_stands()
    :param weighting:
        str
        What the average stands are weighted by, see average_over_stands(). Default 'area'
    :param mean:
        str
        'arithmetic' (default) or 'geometric', see average_over_stands()
    :return:
        int
        Number of stands written, or None if the Forvaltningsplan could not be read
    """
    if stand_id_key is None:
        stand_id_key = 'Bestand'
    if average_name is None:
        average_name = DEFAULT_AVERAGE_NAME

    table = read_stands(read_from_file, source, header=header, sheet_name=sheet_name)
    if table is None:
        print('WARNING, stands could not be loaded from {}'.format(read_from_file))
        return None

    notes = [''] * len(table[stand_id_key])

    if isinstance(average_over, dict):  # export averaged stands
        this_stand_only = None
        # The notes must be built from the groups that actually ended up in the averaged table
        groups = matched_average_groups(average_over, table, stand_id_key)
        table = average_over_stands(average_over, table, stand_id_key, average_name, verbose=verbose,
                                    weighting=weighting, mean=mean)
        description = average_description(source, weighting, mean)
        notes = [average_note(description, _key, average_over[_key]) for _key in groups]

    extra_keywords_list = list(EXTRA_EXPORT_KEYS)
    if unique_id is not None:
        extra_keywords_list.append('UniqueID')

    append = False
    number_of_stands_written = 0
    for i, stand_id in enumerate(table[stand_id_key]):
        if table[SPECIES_KEY][i] in UNPRODUCTIVE_SPECIES:
            if verbose:
                print('Skipping unproductive stand {}'.format(stand_id))
            continue
        if (this_stand_only is not None) and (this_stand_only != stand_id):
            continue
        if verbose:
            print('Attempting to write {} to {}'.format(stand_id, write_to_file))
        keyword_arguments = arrange_export_of_one_stand(i, table, extra_keywords_list, unique_id=unique_id)
        write_csv_file(
            write_to_file,
            heureka_standdata_keys,
            heureka_standdata_desc,
            append=append,
            Note=notes[i],
            **keyword_arguments
        )
        number_of_stands_written += 1
        append = True

    if number_of_stands_written == 0:
        print('WARNING: No stands written to {}'.format(write_to_file))

    return number_of_stands_written


def get_active_forests_from_stand(stand_file, stand_id_key=None, header=None, sheet_name=None,
                                  source=DEFAULT_STAND_SOURCE):
    """
    Reads the Forvaltningsplan and finds the active stands (column 'Volum status' == 1), groups them by their
    dominant tree species, and calculates the active area of each species group

    :param stand_file:
        str
        Full path name of the Forvaltningsplan Excel file
    :param stand_id_key:
        str
        Column used to identify the stands. Default 'Bestand'
    :param header:
        int
        Default FORVALTNINGSPLAN_HEADER_ROW. Only used with source='data'
    :param sheet_name:
        str or int
        Default: the first sheet. Only used with source='data'
    :param source:
        str
        Sheet the stands are read from, 'data' (default) or 'forvaltning', see read_stands(). With 'forvaltning',
        the active areas include the harvest share
    :return:
        dict, dict, dict   (or None if the file could not be read)
        active_forests:              {'Spruce': [stand ids], 'Pine': [...], ...}
        active_prod_areal:           {'Spruce': [active area (daa) of each stand], ...}
        active_prod_areal_fractions: {'Spruce': fraction of total active area, ...}
        Species without any active stands are left out.
    """
    if stand_id_key is None:
        stand_id_key = 'Bestand'

    table = read_stands(stand_file, source, header=header, sheet_name=sheet_name)
    if table is None:
        print('WARNING, stands could not be loaded from {}'.format(stand_file))
        return None
    return active_forests_from_table(table, stand_id_key, stand_file)


def active_forests_from_table(table, stand_id_key, name='the stand table'):
    """
    The active stands of a stand table (as read with read_stands()), see get_active_forests_from_stand().
    'name' (e.g. the file name) is only used in error messages.
    """
    active_forests = {species: [] for species in SPECIES_NAMES}
    active_prod_areal = {species: [] for species in SPECIES_NAMES}  # Unit daa in Forvaltningsplan

    for i, stand_id in enumerate(table[stand_id_key]):
        if table['Volum status'][i] != 1:
            continue
        this_wood_species = None
        for species, names in SPECIES_NAMES.items():
            if table[SPECIES_KEY][i] in names:
                this_wood_species = species
        if this_wood_species is None:
            raise ValueError('Active stand {} has an unrecognized tree species "{}" in column "{}"'.format(
                stand_id, table[SPECIES_KEY][i], SPECIES_KEY.replace('\n', ' ')))
        active_forests[this_wood_species].append(stand_id)
        active_prod_areal[this_wood_species].append(my_float(table[ACTIVE_AREA_KEY][i]))

    # Remove wood species without active stands
    for key in list(active_forests.keys()):
        if len(active_forests[key]) == 0:
            active_forests.pop(key)
            active_prod_areal.pop(key)

    tot_area_per_species = {key: sum(value) for key, value in active_prod_areal.items()}
    tot_area = sum(tot_area_per_species.values())
    if tot_area <= 0:
        raise ValueError('No active stands with a positive productive area found in {}'.format(name))
    active_prod_areal_fractions = {key: value / tot_area for key, value in tot_area_per_species.items()}

    return active_forests, active_prod_areal, active_prod_areal_fractions
