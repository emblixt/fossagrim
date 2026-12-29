"""Tests of the sheet/file naming conventions and of the two command line scripts"""
import os

import openpyxl
import pytest

from Fossagrim.core.common import read_csv_file
from Fossagrim.utils.project_setup import build_result_sheets, build_combine_sheets, sheet_name_prefix
from Fossagrim.unit_tests.conftest import raw_heureka_rows, write_heureka_results, run_script


def test_build_result_sheets():
    assert build_result_sheets('P1', ['Spruce', 'Pine']) == [
        'P1 Spruce BAU', 'P1 Spruce PRES', 'P1 Pine BAU', 'P1 Pine PRES']


def test_long_project_names_are_truncated_in_sheet_names(capsys):
    name = 'FHF24-0047-01 Long name'
    assert sheet_name_prefix(name) == 'FHF24-0047'
    assert 'too long' in capsys.readouterr().out
    assert all(len(sheet) <= 31 for sheet in build_result_sheets(name, ['Spruce', 'Pine', 'Birch']))
    assert sheet_name_prefix('FHF23-007 v01') == 'FHF23-007 v01'


def test_build_combine_sheets():
    sheets = build_result_sheets('P1', ['Spruce', 'Pine'])
    combine = build_combine_sheets('P1', ['Spruce', 'Pine'], [0.3, 0.7], sheets)
    assert combine == {
        'P1 Combined Stands Spruce-and-Pine BAU': ['P1 Spruce BAU', 0.3, 'P1 Pine BAU', 0.7],
        'P1 Combined Stands Spruce-and-Pine PRES': ['P1 Spruce PRES', 0.3, 'P1 Pine PRES', 0.7]}


def test_build_combine_sheets_single_forest_type():
    sheets = build_result_sheets('P1', ['Pine'])
    combine = build_combine_sheets('P1', ['Pine'], [0.99], sheets)
    assert combine == {'P1 Combined Stands Pine BAU': ['P1 Pine BAU', 1.],
                       'P1 Combined Stands Pine PRES': ['P1 Pine PRES', 1.]}


def test_project_settings_creates_input_files(forvaltningsplan_file, tmp_path):
    from Fossagrim.create_heureka_input_files import project_settings

    folder, _, average_over, stand_id_key, result_file, result_sheets, combine_sheets, csv_file = \
        project_settings('P1', str(tmp_path), forvaltningsplan_file, create_output=True, _unique_id='7')

    assert average_over == {'Spruce': ['1-1', '2-1'], 'Pine': ['3-1']}
    assert stand_id_key == 'Fossagrim ID'
    assert result_file == os.path.join(str(tmp_path), 'P1 Heureka results.xlsx')
    assert openpyxl.load_workbook(result_file).sheetnames == result_sheets
    assert list(combine_sheets.values())[0] == ['P1 Spruce BAU', pytest.approx(2 / 3), 'P1 Pine BAU',
                                                pytest.approx(1 / 3)]

    data, _ = read_csv_file(csv_file)
    assert data['StandId'] == ['P1 Spruce', 'P1 Pine']
    assert data['UniqueID'] == [7, 7]


def test_project_settings_without_output(forvaltningsplan_file, tmp_path):
    from Fossagrim.create_heureka_input_files import project_settings

    project_settings('P1', str(tmp_path), forvaltningsplan_file, create_output=False)
    assert os.listdir(str(tmp_path)) == [os.path.basename(forvaltningsplan_file)]


def test_command_line_scripts_end_to_end(forvaltningsplan_file, tmp_path):
    folder = str(tmp_path)
    created = run_script('create_heureka_input_files.py', 'P1', folder, forvaltningsplan_file, cwd=folder)
    assert created.returncode == 0, created.stderr
    result_file = os.path.join(folder, 'P1 Heureka results.xlsx')
    assert os.path.isfile(os.path.join(folder, 'P1 Averaged stand data.csv'))

    # "Run Heureka" and paste the results into the results file
    years = [2025, 2030, 2035]
    sheets = {}
    for sheet in openpyxl.load_workbook(result_file).sheetnames:
        sheets[sheet] = raw_heureka_rows(years, {
            'Treatment': ('', ['None'] * 3),
            'Total Carbon Stock (dead wood, soil, trees, stumps and roots)': ('ton C/ha', [100, 110, 120]),
        })
    write_heureka_results(result_file, sheets)

    rearranged = run_script('rearrange_heureka_results.py', 'P1', folder, forvaltningsplan_file, result_file,
                            cwd=folder)
    assert rearranged.returncode == 0, rearranged.stderr
    assert 'Rearranged results' in openpyxl.load_workbook(result_file).sheetnames


def test_command_line_averaging_options(forvaltningsplan_file, tmp_path):
    folder = str(tmp_path)
    created = run_script('create_heureka_input_files.py', 'P1', folder, forvaltningsplan_file, '7',
                         '--weighting', 'trees', '--mean', 'geometric', cwd=folder)
    assert created.returncode == 0, created.stderr
    assert 'Number of trees weighted geometric average' in created.stdout
    data, _ = read_csv_file(os.path.join(folder, 'P1 Averaged stand data.csv'))
    assert data['Note'][0] == 'Number of trees weighted geometric average for Spruce of stands 1-1, 2-1'
    assert data['UniqueID'] == [7, 7]  # the optional unique_id still works together with the options


def test_command_line_defaults_are_the_original_method(forvaltningsplan_file, tmp_path):
    default_folder, explicit_folder = str(tmp_path / 'default'), str(tmp_path / 'explicit')
    os.makedirs(default_folder)
    os.makedirs(explicit_folder)
    assert run_script('create_heureka_input_files.py', 'P1', default_folder, forvaltningsplan_file,
                      cwd=default_folder).returncode == 0
    assert run_script('create_heureka_input_files.py', 'P1', explicit_folder, forvaltningsplan_file,
                      '--sheet', 'data', '--weighting', 'area', '--mean', 'arithmetic',
                      cwd=explicit_folder).returncode == 0
    with open(os.path.join(default_folder, 'P1 Averaged stand data.csv'), 'rb') as f1, \
            open(os.path.join(explicit_folder, 'P1 Averaged stand data.csv'), 'rb') as f2:
        assert f1.read() == f2.read()


@pytest.mark.parametrize('option', [['--weighting', 'height'], ['--mean', 'harmonic'], ['--sheet', 'StandBasket']])
def test_command_line_rejects_unknown_options(forvaltningsplan_file, tmp_path, option):
    created = run_script('create_heureka_input_files.py', 'P1', str(tmp_path), forvaltningsplan_file, *option,
                         cwd=str(tmp_path))
    assert created.returncode != 0
    assert 'invalid choice' in created.stderr
