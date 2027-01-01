"""
Tests of qc_averages.py on the real FHF23-0007 Forvaltningsplan (skipped when it is not available). The
Forvaltningsplan is never modified: the tests work on copies in a temporary folder.
"""
import os

import openpyxl
import pytest

from Fossagrim.unit_tests.conftest import REAL_FORVALTNINGSPLAN, REAL_FORVALTNINGSPLAN_2026, run_script

PROJECT = 'FHF23-0007 v01_1'


@pytest.fixture(scope='module')
def qc_output(tmp_path_factory):
    """Runs qc_averages.py once on the real Forvaltningsplan, and returns the output folder"""
    if not os.path.isfile(REAL_FORVALTNINGSPLAN):
        pytest.skip('Real test data {} is not available'.format(os.path.basename(REAL_FORVALTNINGSPLAN)))
    folder = str(tmp_path_factory.mktemp('qc_averages'))
    qc = run_script('qc_averages.py', REAL_FORVALTNINGSPLAN, PROJECT, '--output-folder', folder, '--write-csv',
                    cwd=folder)
    assert qc.returncode == 0, qc.stderr
    return folder


def log_text(folder):
    with open(os.path.join(folder, 'qc_averages_log {}.txt'.format(PROJECT)), encoding='utf-8') as f:
        return f.read()


def test_real_data_passes_all_checks(qc_output):
    assert not os.path.isfile(os.path.join(qc_output, 'WARNING qc_averages {}.txt'.format(PROJECT)))
    text = log_text(qc_output)
    assert 'DIFFERS' not in text
    assert 'Active stands: 162 in the data sheet, 162 in the Forvaltning sheet, the same' in text
    # 12 versions x 3 species x 14 columns, except Tilvekst/daa, which the Forvaltning sheet does not have (6 x 3)
    assert '486 values compared, all the same' in text


def test_qc_workbook(qc_output):
    wb = openpyxl.load_workbook(os.path.join(qc_output, '{} QC averages.xlsx'.format(PROJECT)))
    assert wb.sheetnames == ['Versions', 'Averages', 'Stands', 'Checks']
    averages = wb['Averages']
    assert averages.max_row == 2 + 12 * 3  # two header rows, 12 versions x 3 species
    formulas = [c.value for row in averages.iter_rows(min_row=3) for c in row
                if isinstance(c.value, str) and c.value.startswith(('=SUMPRODUCT', '=EXP'))]
    assert len(formulas) == 486
    assert any(f.startswith('=EXP(') for f in formulas)  # the geometric means
    assert all(row[3].value == 'OK' for row in wb['Checks'].iter_rows(min_row=2))


def test_old_version_csv_is_the_same_as_create_heureka_input_files(qc_output, tmp_path):
    """The 'old' version of the QC script is exactly what create_heureka_input_files.py writes by default"""
    folder = str(tmp_path)
    created = run_script('create_heureka_input_files.py', PROJECT, folder, REAL_FORVALTNINGSPLAN, cwd=folder)
    assert created.returncode == 0, created.stderr
    csv_files = [f for f in os.listdir(qc_output) if f.endswith('.csv')]
    assert len(csv_files) == 12
    with open(os.path.join(folder, '{} Averaged stand data.csv'.format(PROJECT)), 'rb') as f1, \
            open(os.path.join(qc_output, '{} Averaged stand data data area arithmetic.csv'.format(PROJECT)), 'rb') as f2:
        assert f1.read() == f2.read()


def test_inconsistencies_are_reported(tmp_path):
    """A stand parameter that differs between the sheets, and a wrong Excel total, give warnings"""
    if not os.path.isfile(REAL_FORVALTNINGSPLAN):
        pytest.skip('Real test data is not available')
    # Saving the values only (no formulas) keeps the values Excel calculated, so the copy can be edited
    wb = openpyxl.load_workbook(REAL_FORVALTNINGSPLAN, data_only=True)
    ws = wb['Forvaltning']
    assert ws['AP8'].value == 'Trees pr mål' and ws['AE9'].value == 1  # the first stand is active
    ws['AP9'] = ws['AP9'].value + 10  # trees per daa of the first stand, in the Forvaltning sheet only
    ws['AG8'] = ws['AG8'].value + 1.  # Excel's total active area
    stand_file = str(tmp_path / 'Edited Forvaltningsplan.xlsx')
    wb.save(stand_file)

    qc = run_script('qc_averages.py', stand_file, 'P1', cwd=str(tmp_path))
    assert qc.returncode == 0, qc.stderr
    with open(str(tmp_path / 'WARNING qc_averages P1.txt'), encoding='utf-8') as f:
        warnings = f.read()
    assert 'Antall trær pr mål differs between the data and Forvaltning sheets for stands 1-1' in warnings
    assert 'Active area (daa): Python 3203.6200 differs from Excel 3204.6200' in warnings


def test_2026_template_flags_stands_where_only_other_species_are_harvested(tmp_path):
    """
    FHF-0094 (2026 template): stand 620-3-1-14 is dominated by Pine, but only its Spruce is harvested. It is the only
    warning, and the volume exported to Heureka is still the active volume
    """
    if not os.path.isfile(REAL_FORVALTNINGSPLAN_2026):
        pytest.skip('Real test data is not available')
    folder = str(tmp_path)
    qc = run_script('qc_averages.py', REAL_FORVALTNINGSPLAN_2026, 'P2', '--output-folder', folder, cwd=folder)
    assert qc.returncode == 0, qc.stderr
    with open(os.path.join(folder, 'WARNING qc_averages P2.txt'), encoding='utf-8') as f:
        warnings = [line for line in f.read().splitlines() if line.strip()]
    assert len(warnings) == 1
    assert 'the dominant species is not harvested, but other species are' in warnings[0]
    assert '620-3-1-14 (Furu, Furu hogst% = 0, harvest share of the volume 0.114)' in warnings[0]
    with open(os.path.join(folder, 'qc_averages_log P2.txt'), encoding='utf-8') as f:
        text = f.read()
    assert 'DIFFERS' not in text
    assert 'Exported volume, all species (m3 ub) against the active volume: Python 8639.5000, Excel 8639.5000 OK' \
        in text
