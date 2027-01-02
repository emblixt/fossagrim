"""
Command line script that creates the input files to Heureka, and an empty Excel file for the Heureka results.

Usage:
    python create_heureka_input_files.py <project_name> <project_folder> <stand_file> [<unique_id>]
                                         [--sheet {data,forvaltning}] [--weighting {area,volume,trees}]
                                         [--mean {arithmetic,geometric}]

    project_name:    Name that identifies the current project, e.g. "FHF23-007 v01"
    project_folder:  Full path name to the folder where the inputs and outputs should be stored
    stand_file:      Full path file name of the "Forvaltningsplan" file (aka "Bestandsutvalg")
    unique_id:       Optional. Stored in the column "UniqueID" (column DA when opened in Excel) of the
                     averaged stand data. It is used as an identifier in the Woods platform to allow us to
                     separate between different versions
    --sheet:         Sheet of the Forvaltningsplan the stands are read from. 'data' (default): the original method,
                     the active area is the productive area. 'forvaltning': the active area is scaled with the
                     harvest share of each stand's dominant species
    --weighting:     What the average stands are weighted by: 'area' (default, the active area), 'volume' (the
                     active volume) or 'trees' (the number of active trees)
    --mean:          'arithmetic' (default) or 'geometric' (only for the columns in fossagrim_keys_geometric_mean
                     in utils/definitions.py)
    The defaults give the original method. See core/stands.py: average_over_stands()

Creates, in project_folder:
    "<project_name> Averaged stand data.csv"   The stand register to import into Heureka. One weighted
                                               average stand per tree species, over the active stands. The Note
                                               column says how the averages were calculated
    "<project_name> Heureka results.xlsx"      Empty Excel file with one sheet per tree species and method
                                               (BAU / PRES), where the Heureka results are pasted

After the simulations, run rearrange_heureka_results.py with the same arguments (and the same --sheet).
The script can be called from any folder.
"""
import argparse
import os
import sys

# Make the Fossagrim package importable when this file is run as a script
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import Fossagrim.core.fossagrim_io as fio  # noqa: E402
from Fossagrim.utils.definitions import (  # noqa: E402
    DEFAULT_STAND_ID_KEY, FORVALTNINGSPLAN_DATA_SHEET, STAND_SOURCES, WEIGHTINGS, MEANS, DEFAULT_STAND_SOURCE,
    DEFAULT_WEIGHTING, DEFAULT_MEAN, FORVALTNINGSPLAN_VOLUME_UNIT, VOLUME_TO_M3SK)
from Fossagrim.utils.project_setup import (  # noqa: E402
    averaged_stand_csv_file, heureka_results_file, build_result_sheets, build_combine_sheets,
    create_empty_results_file)


def add_sheet_argument(parser):
    """The --sheet option, shared with rearrange_heureka_results.py"""
    parser.add_argument('--sheet', choices=STAND_SOURCES, default=DEFAULT_STAND_SOURCE,
                        help='Sheet of the Forvaltningsplan the stands are read from (default: %(default)s). '
                             '"forvaltning" scales the active area with the harvest share of each stand')


def print_area_and_volume_summary(_stand_file, _average_over, _stand_id_key, _weighting, _mean):
    """Prints how the areas and volumes of the Forvaltning sheet relate to those in the Heureka csv file"""
    summary = fio.area_and_volume_summary(
        fio.read_stands(_stand_file, 'forvaltning'), _average_over, _stand_id_key)
    print('\nAreas and volumes of the active stands, grouped by the dominant species of each stand:')
    print(summary.to_string(float_format='{:.2f}'.format))
    print('Harvested area = full area x harvest share. Heureka volume = {} x Excel volume, as the Forvaltningsplan is '
          'assumed to be in {}'.format(VOLUME_TO_M3SK[FORVALTNINGSPLAN_VOLUME_UNIT], FORVALTNINGSPLAN_VOLUME_UNIT))
    if _weighting == 'area' and _mean == 'arithmetic':
        print('V x ProdArea in the csv file is the Heureka volume, apart from rounding\n')
    else:
        print('V x ProdArea in the csv file differs from the Heureka volume with this weighting and mean\n')


def project_settings(_project_name, _project_folder, _stand_file, create_output=True, _unique_id=None,
                     _source=DEFAULT_STAND_SOURCE, _weighting=DEFAULT_WEIGHTING, _mean=DEFAULT_MEAN):
    """
    Works out the stands, file names and sheet names of a project, and optionally creates the input
    file for Heureka and the empty results file (see the module doc string).

    :param _project_name:
        str
        Name that identifies the current project, e.g. "FHF23-007 v01"
    :param _project_folder:
        str
        Full path name to the folder where the inputs and outputs should be stored
    :param _stand_file:
        str
        Full path file name of the "Forvaltningsplan" file (aka "Bestandsutvalg")
    :param create_output:
        bool
        When True the output files are created (existing files are overwritten)
    :param _unique_id:
        str or int
        When not None, it is stored in column "UniqueID" (column DA when opened in Excel) for each averaged stand.
        It is used as an identifier in the Woods platform to allow us to separate between different versions
    :param _source:
        str
        Sheet the stands are read from, 'data' (default) or 'forvaltning'. It also decides the active areas used
        to combine the tree species in rearrange_heureka_results.py
    :param _weighting:
        str
        What the average stands are weighted by, 'area' (default), 'volume' or 'trees'
    :param _mean:
        str
        'arithmetic' (default) or 'geometric'
    :return:
        tuple of
        _project_folder:  str
        _stand_file:      str
        _average_over:    dict, {'Spruce': [stand ids], 'Pine': [...]} of the active stands
        _stand_id_key:    str
        _result_file:     str, full path name of the Heureka results file
        _result_sheets:   list of str, sheet names in the results file
        _combine_sheets:  dict, see project_setup.build_combine_sheets()
        _csv_stand_file:  str, full path name of the stand register csv file
    """
    _stand_id_key = DEFAULT_STAND_ID_KEY
    _csv_stand_file = averaged_stand_csv_file(_project_folder, _project_name)
    _result_file = heureka_results_file(_project_folder, _project_name)

    _average_over, _active_prod_areas, _active_prod_areas_fract = fio.get_active_forests_from_stand(
        _stand_file, stand_id_key=_stand_id_key, sheet_name=FORVALTNINGSPLAN_DATA_SHEET, source=_source)

    forest_types = list(_active_prod_areas_fract.keys())
    _result_sheets = build_result_sheets(_project_name, forest_types)

    for key, value in _active_prod_areas.items():
        print('{} stands have a total area of {} daa, which corresponds to a fraction of {:.3} of the total area'.format(
            key, sum(value), _active_prod_areas_fract[key]))

    _combine_sheets = build_combine_sheets(
        _project_name, forest_types, list(_active_prod_areas_fract.values()), _result_sheets)

    if create_output:
        create_empty_results_file(_result_file, _result_sheets)
        fio.export_fossagrim_stand_to_heureka(
            _stand_file,
            _csv_stand_file,
            average_over=_average_over,
            stand_id_key=_stand_id_key,
            average_name='{} '.format(_project_name),
            sheet_name=FORVALTNINGSPLAN_DATA_SHEET,
            verbose=False,
            unique_id=_unique_id,
            source=_source,
            weighting=_weighting,
            mean=_mean
        )
        print('Average stands: {}'.format(fio.average_description(_source, _weighting, _mean)))
        if _source == 'forvaltning':
            print_area_and_volume_summary(_stand_file, _average_over, _stand_id_key, _weighting, _mean)

    return _project_folder, _stand_file, _average_over, _stand_id_key, _result_file, _result_sheets, _combine_sheets, \
        _csv_stand_file


def main(argv=None):
    parser = argparse.ArgumentParser(description='Create the input files to Heureka, and an empty results file')
    parser.add_argument("project_name", help='Name that identifies the project, e.g. "FHF23-007 v01"')
    parser.add_argument("project_folder", help='Folder where the inputs and outputs are stored')
    parser.add_argument("stand_file", help='Full path name of the Forvaltningsplan Excel file')
    parser.add_argument("unique_id", nargs='?', help='Optional version identifier used by the Woods platform')
    add_sheet_argument(parser)
    parser.add_argument('--weighting', choices=WEIGHTINGS, default=DEFAULT_WEIGHTING,
                        help='What the average stands are weighted by (default: %(default)s)')
    parser.add_argument('--mean', choices=MEANS, default=DEFAULT_MEAN,
                        help='Arithmetic or geometric mean (default: %(default)s)')
    args = parser.parse_args(argv)

    project_settings(args.project_name, args.project_folder, args.stand_file, True, _unique_id=args.unique_id,
                     _source=args.sheet, _weighting=args.weighting, _mean=args.mean)


if __name__ == '__main__':
    main()
