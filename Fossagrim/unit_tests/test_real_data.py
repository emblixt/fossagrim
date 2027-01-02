"""
Tests against the real FHF23-0007 files in Fossagrim/test_data: the Forvaltningsplan, and the Heureka results
simulated from it. They are skipped automatically when the files are not available.
"""
import os

import numpy as np
import openpyxl
import pytest

from Fossagrim.core.common import read_excel, read_csv_file
from Fossagrim.core.stands import get_active_forests_from_stand, average_over_stands
from Fossagrim.utils.definitions import fossagrim_standdata_keys
from Fossagrim.unit_tests.conftest import REAL_PROJECT_NAME

ID = 'Fossagrim ID'


def test_real_file_has_all_expected_columns(real_forvaltningsplan):
    table = read_excel(real_forvaltningsplan, 7, 'data')
    missing = [key for key in fossagrim_standdata_keys if key not in table.keys()]
    assert missing == []


def test_real_active_forests(real_forvaltningsplan):
    active, areas, fractions = get_active_forests_from_stand(real_forvaltningsplan, stand_id_key=ID,
                                                             sheet_name='data')
    assert set(active.keys()) == {'Spruce', 'Pine', 'Birch'}
    assert sum(fractions.values()) == pytest.approx(1.)
    assert sum(len(stands) for stands in active.values()) == 162
    # Values printed by earlier runs of the scripts on this file
    assert sum(areas['Spruce']) == pytest.approx(1099.6)
    assert fractions['Pine'] == pytest.approx(0.648, abs=1e-3)


def test_real_average_over_stands(real_forvaltningsplan):
    active, areas, _ = get_active_forests_from_stand(real_forvaltningsplan, stand_id_key=ID, sheet_name='data')
    table = read_excel(real_forvaltningsplan, 7, 'data')
    avg = average_over_stands(active, table, ID, 'FHF23-0007 ')
    assert list(avg[ID]) == ['FHF23-0007 ' + key for key in active]
    for i, key in enumerate(active):
        assert avg['Prod.areal'][i] == pytest.approx(sum(areas[key]))


def test_real_project_settings(real_forvaltningsplan, tmp_path):
    from Fossagrim.create_heureka_input_files import project_settings

    _, _, average_over, _, result_file, result_sheets, combine_sheets, csv_file = \
        project_settings('FHF23-0007 v01', str(tmp_path), real_forvaltningsplan, create_output=True)

    assert openpyxl.load_workbook(result_file).sheetnames == result_sheets
    assert len(result_sheets) == 6
    assert len(combine_sheets) == 2
    data, _ = read_csv_file(csv_file)
    assert data['StandId'] == ['FHF23-0007 v01 Spruce', 'FHF23-0007 v01 Pine', 'FHF23-0007 v01 Birch']
    assert data['SiteIndexSpecies'] == ['G', 'T', 'B']
    for key in ['PropPine', 'PropSpruce', 'PropBirch']:
        assert all(0 <= value <= 1 for value in data[key])
    assert os.path.isfile(csv_file)


# ---------------------------------------------------------------------------------------------------------------
# Real Heureka results (FHF23-0007 v01_1), simulated from the average stands of the Forvaltningsplan above
# ---------------------------------------------------------------------------------------------------------------

def test_real_read_raw_heureka_results(real_heureka_results):
    from Fossagrim.core.heureka_results import read_raw_heureka_results, TOTAL_CARBON

    # The BAU sheets start with sub-periods (years 0, 1, 2) for FinalFelling, SoilPreparation and Planting
    bau = read_raw_heureka_results(real_heureka_results, REAL_PROJECT_NAME + ' Spruce BAU')
    years = [float(year) for year in bau['Year']]
    assert years[:4] == [0., 5., 10., 15.]
    assert all(year % 5 == 0 for year in years)
    assert len(years) == 31
    assert bau[TOTAL_CARBON].iloc[0] == pytest.approx(158.153)
    assert bau[TOTAL_CARBON].iloc[1] == pytest.approx(101.832)
    assert bau.attrs[TOTAL_CARBON] == 'ton C/ha'
    assert bau['Treatment'].iloc[0] == 'FinalFelling'

    pres = read_raw_heureka_results(real_heureka_results, REAL_PROJECT_NAME + ' Spruce PRES')
    assert [float(year) for year in pres['Year']] == years


def test_real_sheet_names_match_project_settings(real_forvaltningsplan, real_heureka_results, tmp_path):
    """The sheet names created by create_heureka_input_files.py must be the ones used in the real results file"""
    from Fossagrim.create_heureka_input_files import project_settings

    _, _, _, _, _, result_sheets, _, _ = project_settings(
        REAL_PROJECT_NAME, str(tmp_path), real_forvaltningsplan, create_output=False)
    assert openpyxl.load_workbook(real_heureka_results).sheetnames == result_sheets


def test_real_rearrange_heureka_results(real_forvaltningsplan, real_heureka_results, tmp_path):
    from Fossagrim.create_heureka_input_files import project_settings
    from Fossagrim.core.heureka_results import (read_raw_heureka_results, rearrange_raw_heureka_results,
                                              read_rearranged_heureka_results, TOTAL_CARBON)
    from Fossagrim.utils.monetization_parameters import variables_used_in_monetization

    _, _, _, _, _, result_sheets, combine_sheets, _ = project_settings(
        REAL_PROJECT_NAME, str(tmp_path), real_forvaltningsplan, create_output=False)
    rearrange_raw_heureka_results(real_heureka_results, result_sheets, combine_sheets)

    result = read_rearranged_heureka_results(real_heureka_results)
    assert list(result.keys()) == result_sheets + list(combine_sheets.keys())
    for table in result.values():
        assert len(table) == 31
        # all monetization variables except the UniqueID, which is not in this (older) result file
        assert set(table.keys()) == set(variables_used_in_monetization) - {'UserDefined8 : UniqueID'}

    # The rearranged tables contain the same values as the raw sheets
    raw = read_raw_heureka_results(real_heureka_results, REAL_PROJECT_NAME + ' Pine PRES')
    rearranged = result[REAL_PROJECT_NAME + ' Pine PRES']
    assert [float(x) for x in rearranged[TOTAL_CARBON]] == pytest.approx([float(x) for x in raw[TOTAL_CARBON]])

    # The combined tables are the area weighted sums of the three species
    for combined_name, sheets_and_fractions in combine_sheets.items():
        sheets, fractions = sheets_and_fractions[0::2], sheets_and_fractions[1::2]
        assert sum(fractions) == pytest.approx(1.)
        expected = sum(fraction * np.array([float(x) for x in result[sheet][TOTAL_CARBON]])
                       for sheet, fraction in zip(sheets, fractions))
        combined = result[combined_name]
        assert [float(x) for x in combined[TOTAL_CARBON]] == pytest.approx(list(expected))
        assert [float(x) for x in combined['Year']] == [float(x) for x in result[sheets[0]]['Year']]


def test_real_nature_and_climate_effect(real_heureka_results):
    from Fossagrim.core.heureka_results import get_nature_and_climate_effect

    # Regression values: 30 year sums of PRES - BAU, as calculated when this test was written
    carbon, dead_wood, recreation = get_nature_and_climate_effect(real_heureka_results, REAL_PROJECT_NAME + ' Spruce')
    assert carbon == pytest.approx(469.904)
    assert dead_wood == pytest.approx(56.572)
    assert recreation == pytest.approx(2.863)

    for species in ['Pine', 'Birch']:
        effects = get_nature_and_climate_effect(real_heureka_results, '{} {}'.format(REAL_PROJECT_NAME, species))
        assert None not in effects


# ---------------------------------------------------------------------------------------------------------------
# create_heureka_input_files.py: the average stands are correct area weighted averages of the active stands.
# The expected values are calculated directly from the Excel file with pandas, without any Fossagrim functions,
# so that a bug in the averaging or unit conversion can not hide itself.
# ---------------------------------------------------------------------------------------------------------------

DAA_PER_HA = 10.  # 1 ha = 10 daa, so a value per daa is multiplied by 10 to get the value per ha
M3FUB_TO_M3SK = 1.19  # Forvaltningsplan volumes are m3fub (under bark), Heureka volumes are m3sk (standing, over bark)
CSV_TOLERANCE = 0.006  # the csv file stores floats with two decimals
VOLUME_DESCRIPTION = 'Volym (m3sk/ha. produktiv areal)'  # description (line 1) of the volume column in the csv file
FOREST_TYPES = {'Spruce': 'Gran', 'Pine': 'Furu', 'Birch': 'Bjørk'}  # name in output: name in Forvaltningsplan


@pytest.fixture(scope='module')
def real_averaged_stand_csv(tmp_path_factory):
    """Runs create_heureka_input_files.py on the real Forvaltningsplan, and returns the csv file it creates"""
    from Fossagrim.unit_tests.conftest import REAL_FORVALTNINGSPLAN, run_script

    if not os.path.isfile(REAL_FORVALTNINGSPLAN):
        pytest.skip('Real test data {} is not available'.format(os.path.basename(REAL_FORVALTNINGSPLAN)))
    folder = str(tmp_path_factory.mktemp('FHF23-0007'))
    created = run_script('create_heureka_input_files.py', 'FHF23-0007 v01', folder, REAL_FORVALTNINGSPLAN,
                         cwd=folder)
    assert created.returncode == 0, created.stderr
    return os.path.join(folder, 'FHF23-0007 v01 Averaged stand data.csv')


@pytest.mark.parametrize('forest_type', list(FOREST_TYPES.keys()))
def test_real_average_volume_is_area_weighted(real_averaged_stand_csv, forest_type):
    import pandas as pd
    from Fossagrim.unit_tests.conftest import REAL_FORVALTNINGSPLAN

    # Volume of the average stand in the csv file, found through the column description in line 1
    with open(real_averaged_stand_csv, encoding='cp1252') as f:
        descriptions = f.readline().rstrip('\n').split(';')
    output = pd.read_csv(real_averaged_stand_csv, sep=';', header=1, encoding='cp1252')
    volume_column = output.columns[descriptions.index(VOLUME_DESCRIPTION)]
    row = output[output['StandId'] == 'FHF23-0007 v01 {}'.format(forest_type)]
    assert len(row) == 1, 'Average stand for {} not found in the csv file'.format(forest_type)
    csv_volume = float(row[volume_column].iloc[0])

    # Area weighted average of 'Vol / daa' over the active stands of this forest type in the Forvaltningsplan
    stands = pd.read_excel(REAL_FORVALTNINGSPLAN, sheet_name='data', header=7)
    stands.columns = [c.strip() if isinstance(c, str) else c for c in stands.columns]
    active = stands[(stands['Volum status'] == 1) &
                    (stands['Bonitering\ntreslag'] == FOREST_TYPES[forest_type])]
    assert len(active) > 0, 'No active {} stands in the Forvaltningsplan'.format(FOREST_TYPES[forest_type])
    area = active['Prod.areal']
    weighted_volume_per_daa = (area * active['Vol\n/\ndaa']).sum() / area.sum()  # m3fub/daa
    expected = weighted_volume_per_daa * DAA_PER_HA * M3FUB_TO_M3SK  # m3sk/ha

    assert csv_volume == pytest.approx(expected, abs=CSV_TOLERANCE), (
        '{}: {} active stands, area weighted volume {:.4f} m3fub/daa -> expected {:.3f} m3sk/ha, '
        'but the csv file has {:.3f}'.format(forest_type, len(active), weighted_volume_per_daa, expected, csv_volume))


# ---------------------------------------------------------------------------------------------------------------
# rearrange_heureka_results.py: the combined results are the area weighted sums of the forest types.
# The expected values are calculated directly from the Excel files with pandas/openpyxl, without any Fossagrim
# functions:
#   fraction of a forest type = sum of 'Prod.areal' of its active stands / sum of 'Prod.areal' of all active stands
#   combined value            = sum over forest types of (fraction x value in the raw Heureka sheet)
# for every variable and every 5 year period (Heureka sub-periods, years that are not a multiple of 5, are dropped)
# ---------------------------------------------------------------------------------------------------------------

COMBINED_FOREST_TYPES = ['Spruce', 'Pine', 'Birch']  # order used in the sheet names of the combined results
COPIED_VARIABLES = ['Treatment', 'Year']  # copied, not area weighted, in the combined results


@pytest.fixture(scope='module')
def real_rearranged_results(tmp_path_factory):
    """
    Runs rearrange_heureka_results.py on a copy of the real Heureka results, and returns the copy.
    The copy is REAL_REARRANGED_RESULTS in test_data, which is kept after the tests for visual inspection.
    """
    import shutil
    from Fossagrim.unit_tests.conftest import (REAL_FORVALTNINGSPLAN, REAL_HEUREKA_RESULTS, REAL_PROJECT_NAME,
                                               REAL_REARRANGED_RESULTS, run_script)

    for f in [REAL_FORVALTNINGSPLAN, REAL_HEUREKA_RESULTS]:
        if not os.path.isfile(f):
            pytest.skip('Real test data {} is not available'.format(os.path.basename(f)))
    folder = str(tmp_path_factory.mktemp('FHF23-0007 rearrange'))  # working folder of the script (log files etc.)
    results_file = REAL_REARRANGED_RESULTS
    try:
        # Start from a fresh copy every run, as the script does not overwrite an existing 'Rearranged results' sheet
        shutil.copy(REAL_HEUREKA_RESULTS, results_file)
    except PermissionError:
        pytest.fail('Can not overwrite {}, close it in Excel and run the tests again'.format(results_file))
    rearranged = run_script('rearrange_heureka_results.py', REAL_PROJECT_NAME, folder, REAL_FORVALTNINGSPLAN,
                            results_file, cwd=folder)
    assert rearranged.returncode == 0, rearranged.stderr
    return results_file


def independent_area_fractions():
    """Fraction of the total active productive area of each forest type, straight from the Forvaltningsplan"""
    import pandas as pd
    from Fossagrim.unit_tests.conftest import REAL_FORVALTNINGSPLAN

    stands = pd.read_excel(REAL_FORVALTNINGSPLAN, sheet_name='data', header=7)
    stands.columns = [c.strip() if isinstance(c, str) else c for c in stands.columns]
    active = stands[stands['Volum status'] == 1]
    total_area = active['Prod.areal'].sum()
    return {forest_type: active.loc[active['Bonitering\ntreslag'] == norwegian, 'Prod.areal'].sum() / total_area
            for forest_type, norwegian in FOREST_TYPES.items()}


def independent_raw_sheet(workbook, sheet_name):
    """
    The values of a raw Heureka sheet (Result type | Variable | Unit | Period ...) at the 5 year periods,
    as {variable: [value per period]}, read cell by cell with openpyxl
    """
    rows = {row[1]: list(row[3:]) for row in workbook[sheet_name].iter_rows(min_row=2, values_only=True)}
    keep = [i for i, year in enumerate(rows['Year']) if year is not None and float(year) % 5 == 0]
    return {variable: [values[i] for i in keep] for variable, values in rows.items()}


def rearranged_table(workbook, title):
    """
    One table in the 'Rearranged results' sheet: the title is in row 1, the variable names in row 3 (after the
    index column) and the values from row 4. Returns {variable: [value per period]}
    """
    ws = workbook['Rearranged results']
    start = [c for c in range(1, ws.max_column + 1) if ws.cell(1, c).value == title]
    assert len(start) == 1, 'Table "{}" not found in the Rearranged results sheet'.format(title)
    table = {}
    col = start[0] + 1  # skip the index column
    while ws.cell(3, col).value is not None:
        table[ws.cell(3, col).value] = [ws.cell(r, col).value for r in range(4, ws.max_row + 1)]
        col += 1
    return table


def test_real_area_fractions_sum_to_one():
    from Fossagrim.unit_tests.conftest import REAL_FORVALTNINGSPLAN

    if not os.path.isfile(REAL_FORVALTNINGSPLAN):
        pytest.skip('Real test data is not available')
    fractions = independent_area_fractions()
    assert all(fraction > 0 for fraction in fractions.values())
    assert sum(fractions.values()) == pytest.approx(1.)


@pytest.mark.parametrize('method', ['BAU', 'PRES'])
def test_real_combined_results_are_area_weighted(real_rearranged_results, method):
    from Fossagrim.unit_tests.conftest import REAL_HEUREKA_RESULTS, REAL_PROJECT_NAME

    fractions = independent_area_fractions()
    raw_workbook = openpyxl.load_workbook(REAL_HEUREKA_RESULTS)  # the original, untouched, results
    raw = {forest_type: independent_raw_sheet(raw_workbook, '{} {} {}'.format(REAL_PROJECT_NAME, forest_type, method))
           for forest_type in COMBINED_FOREST_TYPES}

    combined_title = '{} Combined Stands {} {}'.format(REAL_PROJECT_NAME, '-and-'.join(COMBINED_FOREST_TYPES), method)
    combined = rearranged_table(openpyxl.load_workbook(real_rearranged_results), combined_title)

    # The combined table must contain the important carbon variables, so the test can not pass on an empty table
    for variable in ['Total Carbon Stock (dead wood, soil, trees, stumps and roots)', 'Soil Carbon Stock',
                     'Total Extracted Volume Fub (m³fub)', 'Year']:
        assert variable in combined, '{} is missing in the combined results'.format(variable)

    n_periods = len(raw['Spruce']['Year'])
    assert all(len(values) == n_periods for values in combined.values())

    # Year and Treatment are copied from the first forest type
    assert [float(x) for x in combined['Year']] == [float(x) for x in raw['Spruce']['Year']]
    assert [x if x not in [None, 'None'] else None for x in combined['Treatment']] == \
        [x if x not in [None, 'None'] else None for x in raw['Spruce']['Treatment']]

    for variable, values in combined.items():
        if variable in COPIED_VARIABLES:
            continue
        expected = [sum(fractions[forest_type] * float(raw[forest_type][variable][period])
                        for forest_type in COMBINED_FOREST_TYPES)
                    for period in range(n_periods)]
        assert [float(x) for x in values] == pytest.approx(expected, rel=1e-9), \
            '{} {}: combined values differ from the area weighted sum of {}'.format(
                method, variable, ', '.join(COMBINED_FOREST_TYPES))


# ---------------------------------------------------------------------------------------------------------------
# The Forvaltning sheet as source of the stands: the same active stands as the data sheet, but with the active area
# scaled by the harvest share of the dominant species. Excel's own totals do not include the harvest share.
# ---------------------------------------------------------------------------------------------------------------
HARVEST_COLUMNS = {'Spruce': 'Gran hogst%', 'Pine': 'Furu hogst%', 'Birch': 'Lauv hogst%'}


def test_real_forvaltning_sheet_matches_excel_totals(real_forvaltningsplan):
    from Fossagrim.core.forvaltning import read_forvaltning_sheet, read_excel_totals, unadjusted_active_area

    table = read_forvaltning_sheet(real_forvaltningsplan)
    excel = read_excel_totals(real_forvaltningsplan)
    assert excel['active_area'] == pytest.approx(3203.62)
    assert unadjusted_active_area(table).sum() == pytest.approx(excel['active_area'])
    assert table['Active volume'].sum() == pytest.approx(excel['active_volume'])
    for norwegian in ['Gran', 'Furu', 'Bjørk']:
        rows = table['Bonitering\ntreslag'] == norwegian
        assert unadjusted_active_area(table[rows]).sum() == pytest.approx(excel['active_area_per_species'][norwegian])


def test_real_forvaltning_source_applies_the_harvest_share(real_forvaltningsplan):
    from Fossagrim.core.stands import get_active_forests_from_stand, read_stands

    data_active, data_areas, _ = get_active_forests_from_stand(real_forvaltningsplan, stand_id_key=ID,
                                                               sheet_name='data')
    active, areas, fractions = get_active_forests_from_stand(real_forvaltningsplan, stand_id_key=ID,
                                                             source='forvaltning')
    assert active == data_active
    assert sum(fractions.values()) == pytest.approx(1.)

    table = read_stands(real_forvaltningsplan, 'forvaltning').set_index(ID)
    for species, stands in active.items():
        harvest = [float(table.loc[stand, HARVEST_COLUMNS[species]]) for stand in stands]
        assert areas[species] == pytest.approx([a * h for a, h in zip(data_areas[species], harvest)])
        assert sum(areas[species]) < sum(data_areas[species])  # some stands are only partly harvested


@pytest.mark.parametrize('weighting', ['area', 'volume', 'trees'])
@pytest.mark.parametrize('mean', ['arithmetic', 'geometric'])
@pytest.mark.parametrize('source', ['data', 'forvaltning'])
def test_real_average_options_give_valid_stands(real_forvaltningsplan, source, weighting, mean):
    from Fossagrim.core.stands import active_forests_from_table, average_over_stands, read_stands

    table = read_stands(real_forvaltningsplan, source, sheet_name='data')
    active, _, _ = active_forests_from_table(table, ID)
    avg = average_over_stands(active, table, ID, '', weighting=weighting, mean=mean)
    assert list(avg[ID]) == list(active.keys())
    for key in ['År', 'Vol\n/\ndaa', 'Antall trær pr mål', 'Gjennomsnitts diameter', 'Middelhøyde']:
        values = [float(x) for x in avg[key]]
        assert all(np.isfinite(values)) and all(v > 0 for v in values), key


# ---------------------------------------------------------------------------------------------------------------
# The 2026 template of the Forvaltning sheet (FHF-0094), with other column names than FHF23-0007
# ---------------------------------------------------------------------------------------------------------------
def test_real_2026_forvaltning_sheet_matches_excel_totals(real_forvaltningsplan_2026):
    from Fossagrim.core.forvaltning import read_forvaltning_sheet, read_excel_totals, unadjusted_active_area

    table = read_forvaltning_sheet(real_forvaltningsplan_2026)
    excel = read_excel_totals(real_forvaltningsplan_2026)
    assert excel['active_area'] == pytest.approx(469.3)
    assert excel['active_volume'] == pytest.approx(8639.5)
    assert excel['volume_weighted_bonitet'] == 'G14'
    assert unadjusted_active_area(table).sum() == pytest.approx(excel['active_area'])
    assert table['Active volume'].sum() == pytest.approx(excel['active_volume'])
    assert excel['active_area_per_species'] == pytest.approx({'Gran': 312.01, 'Furu': 60.06, 'Bjørk': 97.23})
    for norwegian, area in excel['active_area_per_species'].items():
        rows = table['Bonitering\ntreslag'] == norwegian
        assert unadjusted_active_area(table[rows]).sum() == pytest.approx(area)
    # The stand ids ('GBTBestand') are the same as the data sheet's 'Fossagrim ID', e.g. '617-1-1-1'
    assert table[ID].iloc[0] == '617-1-1-1'
    assert (table['Volum status'] == 1).sum() == 22


def test_real_2026_forvaltning_source_applies_the_harvest_share(real_forvaltningsplan_2026):
    from Fossagrim.core.stands import get_active_forests_from_stand

    _, areas, fractions = get_active_forests_from_stand(real_forvaltningsplan_2026, stand_id_key=ID,
                                                        source='forvaltning')
    assert sum(fractions.values()) == pytest.approx(1.)
    assert sum(sum(a) for a in areas.values()) == pytest.approx(367.3432, abs=1e-4)  # 469.3 daa without it


def test_real_2026_harvest_share_from_volume_when_the_dominant_species_is_not_harvested(real_forvaltningsplan_2026):
    """620-3-1-14 is dominated by Pine (Furu hogst% empty), but 52 of its 457 m3 (the Spruce) are harvested"""
    from Fossagrim.core.forvaltning import read_forvaltning_sheet

    table = read_forvaltning_sheet(real_forvaltningsplan_2026).set_index(ID)
    stand = table.loc['620-3-1-14']
    assert bool(stand['Harvest share from volume'])
    assert stand['Harvest fraction'] == pytest.approx(52. / 457.)
    assert stand['Prod.areal'] == pytest.approx(19.24 * 52. / 457.)
    assert stand['Vol\n/\ndaa'] == pytest.approx(457. / 19.24)  # the standing volume per daa
    assert table['Harvest share from volume'].sum() == 1


@pytest.mark.parametrize('fixture', ['real_forvaltningsplan', 'real_forvaltningsplan_2026'])
def test_real_exported_volume_is_the_active_volume(fixture, request):
    """With the Forvaltning sheet, V x ProdArea (and the species proportions) in the Heureka csv file are those of
    the harvested volume of the active stands"""
    from Fossagrim.core.stands import (
        active_forests_from_table, average_over_stands, read_stands, arrange_export_of_one_stand)
    from Fossagrim.utils.definitions import m3fub_to_m3sk

    stand_file = request.getfixturevalue(fixture)
    table = read_stands(stand_file, 'forvaltning')
    active, _, _ = active_forests_from_table(table, ID)
    avg = average_over_stands(active, table, ID, '')
    indexed = table.set_index(ID)
    for i, species in enumerate(active):
        rows = indexed.loc[list(active[species])]
        kwargs = arrange_export_of_one_stand(i, avg)
        # ProdArea in ha, V in m3sk/ha
        assert kwargs['ProdArea'] * kwargs['V'] == pytest.approx(rows['Active volume'].sum() * m3fub_to_m3sk)
        harvested = {key: rows[key].sum() for key in ['Gran', 'Furu', 'Lauv']}
        assert kwargs['PropSpruce'] == pytest.approx(harvested['Gran'] / rows['Active volume'].sum())
        assert kwargs['PropPine'] == pytest.approx(harvested['Furu'] / rows['Active volume'].sum())
        assert kwargs['PropBirch'] == pytest.approx(harvested['Lauv'] / rows['Active volume'].sum())


def test_real_2026_area_and_volume_summary(real_forvaltningsplan_2026, tmp_path):
    """The printed summary agrees with Excel's totals, and with the Heureka csv file"""
    from Fossagrim.core.stands import area_and_volume_summary, read_stands
    from Fossagrim.unit_tests.conftest import run_script

    active, _, _ = get_active_forests_from_stand(real_forvaltningsplan_2026, stand_id_key=ID, source='forvaltning')
    summary = area_and_volume_summary(read_stands(real_forvaltningsplan_2026, 'forvaltning'), active, ID)
    assert list(summary.index) == ['Spruce', 'Pine', 'Birch', 'Total']
    # Excel: Act.area.gran, Act.areal.furu, Act.area.lauv and Active.areal
    assert list(summary['Full area [daa]']) == pytest.approx([312.01, 60.06, 97.23, 469.30])
    assert list(summary['Harvested area [daa]']) == pytest.approx([254.714, 34.8452, 77.784, 367.3432], abs=1e-4)
    assert list(summary['Volume [m3fub]']) == pytest.approx([6110.7, 729.0, 1799.8, 8639.5])  # Excel: Act.vol
    assert summary['Volume [m3sk]']['Total'] == pytest.approx(10281.005)

    folder = str(tmp_path)
    created = run_script('create_heureka_input_files.py', 'P', folder, real_forvaltningsplan_2026,
                         '--sheet', 'forvaltning', cwd=folder)
    assert created.returncode == 0, created.stderr
    for text in ['312.01', '254.71', '25.47', '8639.50', '10281.0']:
        assert text in created.stdout
    data, _ = read_csv_file(os.path.join(folder, 'P Averaged stand data.csv'))
    assert data['ProdArea'] == pytest.approx(list(summary['ProdArea [ha]'])[:-1], abs=0.0051)
    assert sum(a * v for a, v in zip(data['ProdArea'], data['V'])) == pytest.approx(10281.005, rel=1e-3)


@pytest.mark.parametrize('weighting', ['area', 'volume', 'trees'])
@pytest.mark.parametrize('mean', ['arithmetic', 'geometric'])
def test_real_2026_average_options_give_valid_stands(real_forvaltningsplan_2026, weighting, mean):
    from Fossagrim.core.stands import active_forests_from_table, average_over_stands, read_stands

    table = read_stands(real_forvaltningsplan_2026, 'forvaltning')
    active, _, _ = active_forests_from_table(table, ID)
    assert set(active) == {'Spruce', 'Pine', 'Birch'}
    avg = average_over_stands(active, table, ID, '', weighting=weighting, mean=mean)
    for key in ['År', 'Vol\n/\ndaa', 'Antall trær pr mål', 'Gjennomsnitts diameter', 'Middelhøyde']:
        values = [float(x) for x in avg[key]]
        assert all(np.isfinite(values)) and all(v > 0 for v in values), key


# ---------------------------------------------------------------------------------------------------------------
# The command line options on the real data: --sheet forvaltning in both scripts
# ---------------------------------------------------------------------------------------------------------------

def test_real_create_heureka_input_with_forvaltning_sheet(real_forvaltningsplan, tmp_path):
    from Fossagrim.core.common import read_csv_file
    from Fossagrim.core.stands import get_active_forests_from_stand
    from Fossagrim.unit_tests.conftest import run_script

    folder = str(tmp_path)
    created = run_script('create_heureka_input_files.py', 'FHF23-0007 v01', folder, real_forvaltningsplan,
                         '--sheet', 'forvaltning', '--weighting', 'volume', '--mean', 'geometric', cwd=folder)
    assert created.returncode == 0, created.stderr
    data, _ = read_csv_file(os.path.join(folder, 'FHF23-0007 v01 Averaged stand data.csv'))

    _, areas, _ = get_active_forests_from_stand(real_forvaltningsplan, stand_id_key=ID, source='forvaltning')
    assert data['StandId'] == ['FHF23-0007 v01 ' + species for species in areas]
    # ProdArea (ha) is the harvest adjusted active area (daa) / 10. The csv file stores two decimals
    assert data['ProdArea'] == pytest.approx([sum(a) / 10. for a in areas.values()], abs=CSV_TOLERANCE)
    assert all(note.startswith('Volume weighted geometric average (Forvaltning sheet) for ') for note in data['Note'])


def test_real_rearrange_with_forvaltning_sheet_uses_harvest_adjusted_fractions(real_forvaltningsplan, tmp_path):
    import shutil
    from Fossagrim.core.stands import get_active_forests_from_stand
    from Fossagrim.unit_tests.conftest import REAL_HEUREKA_RESULTS, REAL_PROJECT_NAME, run_script

    if not os.path.isfile(REAL_HEUREKA_RESULTS):
        pytest.skip('Real test data is not available')
    folder = str(tmp_path)
    results_file = os.path.join(folder, os.path.basename(REAL_HEUREKA_RESULTS))
    shutil.copy(REAL_HEUREKA_RESULTS, results_file)
    rearranged = run_script('rearrange_heureka_results.py', REAL_PROJECT_NAME, folder, real_forvaltningsplan,
                            results_file, '--sheet', 'forvaltning', cwd=folder)
    assert rearranged.returncode == 0, rearranged.stderr

    _, _, fractions = get_active_forests_from_stand(real_forvaltningsplan, stand_id_key=ID, source='forvaltning')
    _, _, data_fractions = get_active_forests_from_stand(real_forvaltningsplan, stand_id_key=ID, sheet_name='data')
    assert fractions != pytest.approx(data_fractions)  # the harvest share changes the fractions

    raw_workbook = openpyxl.load_workbook(REAL_HEUREKA_RESULTS)
    variable = 'Total Carbon Stock (dead wood, soil, trees, stumps and roots)'
    raw = {species: independent_raw_sheet(raw_workbook, '{} {} BAU'.format(REAL_PROJECT_NAME, species))[variable]
           for species in COMBINED_FOREST_TYPES}
    title = '{} Combined Stands {} BAU'.format(REAL_PROJECT_NAME, '-and-'.join(COMBINED_FOREST_TYPES))
    combined = rearranged_table(openpyxl.load_workbook(results_file), title)[variable]
    expected = [sum(fractions[species] * float(raw[species][period]) for species in COMBINED_FOREST_TYPES)
                for period in range(len(combined))]
    assert [float(x) for x in combined] == pytest.approx(expected, rel=1e-9)
