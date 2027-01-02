import math

import pytest

from Fossagrim.core.common import read_excel, read_csv_file
from Fossagrim.core.stands import (arrange_export_of_one_stand, average_over_stands, export_fossagrim_stand_to_heureka,
                                 get_active_forests_from_stand, matched_average_groups, average_description,
                                 average_note, weighted_mean, EXTRA_EXPORT_KEYS)
from Fossagrim.unit_tests.conftest import DEFAULT_STANDS, stand_row, write_forvaltningsplan

ID = 'Fossagrim ID'


@pytest.fixture
def stand_table(forvaltningsplan_file):
    return read_excel(forvaltningsplan_file, 7, 'data')


def test_average_over_stands(stand_table):
    avg = average_over_stands({'Spruce': ['1-1', '2-1'], 'Pine': ['3-1']}, stand_table, ID, 'Avg ')
    assert len(avg) == 2
    spruce = avg.iloc[0]
    assert spruce[ID] == 'Avg Spruce'
    assert spruce['Bestand'] == 'Avg Spruce'
    # sums
    assert spruce['Prod.areal'] == pytest.approx(40.)
    assert spruce['Gran'] == pytest.approx(680.)
    assert spruce['Total'] == pytest.approx(800.)
    # area weighted averages: (10 * 60 + 30 * 80) / 40
    assert spruce['År'] == pytest.approx(75.)
    assert spruce['Altitude'] == pytest.approx(300.)
    # 'most of': area weighted averages 13.75 and 2.75 -> closest original values
    assert spruce['Markslag'] == 14
    assert spruce['SoilMoistureCode'] == 3
    # copied from the first stand
    assert spruce['Tetthet'] == 'Middels'
    assert spruce['Bonitering\ntreslag'] == 'Gran'

    pine = avg.iloc[1]
    assert pine[ID] == 'Avg Pine'
    assert pine['År'] == pytest.approx(100.)


def test_average_over_stands_accepts_decimal_comma(tmp_path):
    stands = [stand_row(1, '1-1', 'Gran', 1, prod_areal='10,0', gran=100., furu=0., lauv=0., alder='60,0'),
              stand_row(2, '2-1', 'Gran', 1, prod_areal=30., gran=100., furu=0., lauv=0., alder=80.)]
    table = read_excel(write_forvaltningsplan(str(tmp_path / 'f.xlsx'), stands), 7, 'data')
    avg = average_over_stands({'Spruce': ['1-1', '2-1']}, table, ID, '')
    assert avg.iloc[0]['Prod.areal'] == pytest.approx(40.)
    assert avg.iloc[0]['År'] == pytest.approx(75.)


def test_average_over_stands_skips_groups_without_match(stand_table, capsys):
    average_over = {'Spruce': ['1-1'], 'Birch': ['does not exist'], 'Pine': ['3-1']}
    avg = average_over_stands(average_over, stand_table, ID, '')
    assert list(avg[ID]) == ['Spruce', 'Pine']
    assert 'no match for average group Birch' in capsys.readouterr().out
    assert matched_average_groups(average_over, stand_table, ID) == ['Spruce', 'Pine']


def test_arrange_export_of_one_stand_converts_units(stand_table):
    avg = average_over_stands({'Spruce': ['1-1', '2-1']}, stand_table, ID, 'Avg ')
    kwargs = arrange_export_of_one_stand(0, avg, EXTRA_EXPORT_KEYS + ['UniqueID'], unique_id='v7')
    assert kwargs['StandId'] == 'Avg Spruce'
    assert kwargs['CountyCode'] == 13
    assert kwargs['SiteIndexSpecies'] == 'G'
    assert kwargs['InventoryYear'] == 2023
    assert kwargs['ProdArea'] == pytest.approx(4.0)  # daa -> ha
    assert kwargs['V'] == pytest.approx(20. * 10)  # m3sk/daa -> m3sk/ha
    assert kwargs['N'] == pytest.approx(800.)  # trees/daa -> trees/ha
    assert kwargs['PlantDensity'] == pytest.approx(2000.)
    assert kwargs['PropSpruce'] == pytest.approx(680. / 800.)
    assert kwargs['PropPine'] == pytest.approx(70. / 800.)
    assert kwargs['PropBirch'] == pytest.approx(50. / 800.)
    assert kwargs['MeanAge'] == pytest.approx(75.)
    assert kwargs['UserDefinedVariable2_RotationPeriod'] == pytest.approx(70.)
    assert kwargs['UniqueID'] == 'v7'
    assert kwargs['PropOak'] == ''


def test_volume_is_converted_when_the_forvaltningsplan_is_in_m3fub(stand_table, monkeypatch):
    monkeypatch.setattr('Fossagrim.core.stands.FORVALTNINGSPLAN_VOLUME_UNIT', 'm3fub')
    avg = average_over_stands({'Spruce': ['1-1', '2-1']}, stand_table, ID, 'Avg ')
    assert arrange_export_of_one_stand(0, avg)['V'] == pytest.approx(20. * 10 * 1.19)


def test_arrange_export_rejects_unknown_species(stand_table):
    stand_table.loc[0, 'Bonitering\ntreslag'] = 'Eik'
    with pytest.raises(NotImplementedError):
        arrange_export_of_one_stand(0, stand_table)


def test_export_averaged_stands(forvaltningsplan_file, tmp_path):
    csv_file = str(tmp_path / 'Averaged stand data.csv')
    # Birch has no matching stands and sits between the other groups, so the notes must not be shifted
    average_over = {'Spruce': ['1-1', '2-1'], 'Birch': ['none'], 'Pine': ['3-1']}
    n = export_fossagrim_stand_to_heureka(forvaltningsplan_file, csv_file, average_over=average_over,
                                          stand_id_key=ID, sheet_name='data', average_name='P1 ', unique_id=42)
    assert n == 2
    data, _ = read_csv_file(csv_file)
    assert data['StandId'] == ['P1 Spruce', 'P1 Pine']
    assert data['SiteIndexSpecies'] == ['G', 'T']
    assert data['Note'] == ['Area weighted average for Spruce of stands 1-1, 2-1',
                            'Area weighted average for Pine of stands 3-1']
    assert data['UniqueID'] == [42, 42]
    assert data['ProdArea'] == [4, 2]


def test_export_single_stand_skips_unproductive(forvaltningsplan_file, tmp_path):
    csv_file = str(tmp_path / 'stands.csv')
    n = export_fossagrim_stand_to_heureka(forvaltningsplan_file, csv_file, stand_id_key=ID, sheet_name='data')
    assert n == 4  # the unproductive stand is skipped
    data, _ = read_csv_file(csv_file)
    assert '5-1' not in data['StandId']
    assert 'UniqueID' in data and data['UniqueID'] == [''] * 4

    n = export_fossagrim_stand_to_heureka(forvaltningsplan_file, csv_file, stand_id_key=ID, sheet_name='data',
                                          this_stand_only='3-1')
    assert n == 1


def test_get_active_forests_from_stand(forvaltningsplan_file):
    active, areas, fractions = get_active_forests_from_stand(forvaltningsplan_file, stand_id_key=ID,
                                                             sheet_name='data')
    assert active == {'Spruce': ['1-1', '2-1'], 'Pine': ['3-1']}  # inactive stands are left out, no Birch
    assert areas == {'Spruce': [10., 30.], 'Pine': [20.]}
    assert fractions['Spruce'] == pytest.approx(40. / 60.)
    assert fractions['Pine'] == pytest.approx(20. / 60.)


def test_get_active_forests_unknown_species(tmp_path):
    stands = DEFAULT_STANDS + [stand_row(6, '6-1', 'Eik', 1, prod_areal=5., gran=0., furu=0., lauv=10.)]
    f = write_forvaltningsplan(str(tmp_path / 'f.xlsx'), stands)
    with pytest.raises(ValueError, match='6-1'):
        get_active_forests_from_stand(f, stand_id_key=ID, sheet_name='data')


def test_get_active_forests_without_active_stands(tmp_path):
    f = write_forvaltningsplan(str(tmp_path / 'f.xlsx'), [DEFAULT_STANDS[3]])
    with pytest.raises(ValueError, match='No active stands'):
        get_active_forests_from_stand(f, stand_id_key=ID, sheet_name='data')


# ---------------------------------------------------------------------------------------------------------------
# Weighting and mean options. The two active spruce stands of DEFAULT_STANDS are
#   1-1: Prod.areal 10, Total 200, År 60, Antall trær pr mål 80
#   2-1: Prod.areal 30, Total 600, År 80, Antall trær pr mål 80
# ---------------------------------------------------------------------------------------------------------------
SPRUCE = {'Spruce': ['1-1', '2-1']}


def test_default_options_are_the_original_method(stand_table):
    default = average_over_stands(SPRUCE, stand_table, ID, '')
    explicit = average_over_stands(SPRUCE, stand_table, ID, '', weighting='area', mean='arithmetic')
    assert default.equals(explicit)


def test_volume_weighting(stand_table):
    stand_table.loc[0, 'Total'] = 600.  # equal volumes -> plain average of the two stands
    avg = average_over_stands(SPRUCE, stand_table, ID, '', weighting='volume').iloc[0]
    assert avg['År'] == pytest.approx((60. + 80.) / 2)
    assert avg['Prod.areal'] == pytest.approx(40.)  # sums are not weighted


def test_trees_weighting(stand_table):
    stand_table.loc[0, 'Antall trær pr mål'] = 160.  # weights 10 * 160 = 1600 and 30 * 80 = 2400
    avg = average_over_stands(SPRUCE, stand_table, ID, '', weighting='trees').iloc[0]
    assert avg['År'] == pytest.approx((1600. * 60 + 2400. * 80) / 4000.)


def test_most_of_uses_the_weighting(stand_table):
    # Area weighted Markslag is 13.75 -> 14, but with equal volumes it is 13.5 -> the first closest value, 13
    stand_table.loc[0, 'Total'] = 600.
    assert average_over_stands(SPRUCE, stand_table, ID, '').iloc[0]['Markslag'] == 14
    assert average_over_stands(SPRUCE, stand_table, ID, '', weighting='volume').iloc[0]['Markslag'] == 13


def test_geometric_mean_only_for_listed_columns(stand_table):
    stand_table.loc[1, 'Middelhøyde'] = 32.  # heights 18 and 32, area weights 10 and 30
    avg = average_over_stands(SPRUCE, stand_table, ID, '', mean='geometric').iloc[0]
    assert avg['Middelhøyde'] == pytest.approx(math.exp((10 * math.log(18.) + 30 * math.log(32.)) / 40.))
    assert avg['År'] == pytest.approx(75.)  # not in fossagrim_keys_geometric_mean: arithmetic
    arithmetic = average_over_stands(SPRUCE, stand_table, ID, '').iloc[0]
    assert arithmetic['Middelhøyde'] == pytest.approx((10 * 18. + 30 * 32.) / 40.)
    assert avg['Middelhøyde'] < arithmetic['Middelhøyde']


def test_geometric_mean_needs_positive_values(stand_table):
    stand_table.loc[0, 'Gjennomsnitts diameter'] = 0.
    with pytest.raises(ValueError, match='Gjennomsnitts diameter'):
        average_over_stands(SPRUCE, stand_table, ID, '', mean='geometric')
    # The arithmetic mean accepts it
    assert average_over_stands(SPRUCE, stand_table, ID, '').iloc[0]['Gjennomsnitts diameter'] == \
        pytest.approx(30. * 25. / 40.)


def test_weighted_mean():
    import numpy as np
    assert weighted_mean(np.array([2., 8.]), np.array([1., 1.])) == pytest.approx(5.)
    assert weighted_mean(np.array([2., 8.]), np.array([1., 1.]), geometric=True) == pytest.approx(4.)


@pytest.mark.parametrize('option', [{'weighting': 'height'}, {'mean': 'harmonic'}])
def test_unknown_options_are_rejected(stand_table, option):
    with pytest.raises(ValueError, match='must be one of'):
        average_over_stands(SPRUCE, stand_table, ID, '', **option)


def test_average_description():
    assert average_description() == 'Area weighted average'
    assert average_description('forvaltning', 'volume', 'geometric') == \
        'Volume weighted geometric average (Forvaltning sheet)'
    assert average_description('data', 'trees') == 'Number of trees weighted average'


# The 16 active spruce stands of FHF-0094. Heureka accepted the 231 characters long note of the default method, but
# not the 251 characters long note with '(Forvaltning sheet)'
FHF_0094_SPRUCE = ['620-1-1-1', '620-1-1-3', '620-1-1-10', '620-3-1-11', '620-1-1-12', '620-3-1-13', '620-1-1-15',
                   '620-3-1-19', '620-1-1-20', '620-1-1-23', '620-1-1-26', '620-3-1-27', '620-3-1-29', '620-3-1-34',
                   '620-1-1-36', '620-3-1-37']


def test_average_note_within_the_limit_is_not_changed():
    note = average_note(average_description(), 'Spruce', FHF_0094_SPRUCE)
    assert note == 'Area weighted average for Spruce of stands ' + ', '.join(FHF_0094_SPRUCE)
    assert len(note) == 231


def test_average_note_is_cut_after_a_whole_stand_id():
    start = average_description('forvaltning') + ' for Spruce of stands '
    note = average_note(average_description('forvaltning'), 'Spruce', FHF_0094_SPRUCE)
    assert note == start + ', '.join(FHF_0094_SPRUCE[:12]) + ', ... (16 stands)'
    assert len(note) <= 231
    # One more stand id would not fit
    assert len(start + ', '.join(FHF_0094_SPRUCE[:13]) + ', ... (16 stands)') > 231


def test_export_limits_the_length_of_the_note(tmp_path):
    ids = ['long-stand-id-{}'.format(i) for i in range(30)]
    stands = [stand_row(i, _id, 'Gran', 1, prod_areal=10., gran=100., furu=0., lauv=0.) for i, _id in enumerate(ids)]
    csv_file = str(tmp_path / 'Averaged stand data.csv')
    export_fossagrim_stand_to_heureka(write_forvaltningsplan(str(tmp_path / 'f.xlsx'), stands), csv_file,
                                      average_over={'Spruce': ids}, stand_id_key=ID, sheet_name='data')
    note = read_csv_file(csv_file)[0]['Note'][0]
    assert len(note) <= 231
    assert note.endswith(', ... (30 stands)')


def test_export_with_options_writes_the_method_in_the_note(forvaltningsplan_file, tmp_path):
    csv_file = str(tmp_path / 'Averaged stand data.csv')
    export_fossagrim_stand_to_heureka(forvaltningsplan_file, csv_file, average_over=SPRUCE, stand_id_key=ID,
                                      sheet_name='data', average_name='P1 ', weighting='trees', mean='geometric')
    data, _ = read_csv_file(csv_file)
    assert data['Note'] == ['Number of trees weighted geometric average for Spruce of stands 1-1, 2-1']
