"""
Shared constants for the Fossagrim <-> Heureka workflow.

Contents
--------
* Column names and layout of the Fossagrim "Forvaltningsplan" (a.k.a. "Bestandsutvalg") Excel file
* Column names (and descriptions) of the Heureka stand register import file ("StandData.csv"), see
  https://www.heurekaslu.se/wiki/Import_of_stand_register
* Rules for how each Forvaltningsplan column is treated when stands are averaged
* Colors, line styles and line widths used in plots and in the monetization Excel file
"""

# Unit conversion: cubic meter solid volume under bark (m3fub) -> cubic meter standing volume over bark (m3sk)
m3fub_to_m3sk = 1.19
VOLUME_TO_M3SK = {'m3sk': 1., 'm3fub': m3fub_to_m3sk}  # factor from each volume unit to m3sk, which Heureka uses for V
# Unit of the volumes in the Forvaltningsplan, one of VOLUME_TO_M3SK. ASSUMED to be gross volume (Jan 2027), until it is
# verified. Before that they were taken to be 'm3fub'
FORVALTNINGSPLAN_VOLUME_UNIT = 'm3sk'

# ---------------------------------------------------------------------------------------------------------------
# Layout of the Fossagrim "Forvaltningsplan" Excel file
# ---------------------------------------------------------------------------------------------------------------
FORVALTNINGSPLAN_DATA_SHEET = 'data'  # Sheet with one row per stand
FORVALTNINGSPLAN_HEADER_ROW = 7  # Zero-based row index of the column headers in the data sheet
FORVALTNINGSPLAN_QC_SHEET = 'Forvaltning'  # Sheet used by the pdf consistency checks (qc_input_pdfs.py)
FORVALTNINGSPLAN_QC_HEADER_ROW = 6
DEFAULT_STAND_ID_KEY = 'Fossagrim ID'  # Column that uniquely identifies a stand
SPECIES_KEY = 'Bonitering\ntreslag'  # Column with the dominant tree species of a stand
UNPRODUCTIVE_SPECIES = ['Uproduktiv', '-']  # Values in SPECIES_KEY that mark stands which are never exported
SPECIES_NAMES = {
    # English species name used in file/sheet names: values in SPECIES_KEY that map to it
    'Spruce': ['Gran', 'G', 'Spruce'],
    'Pine': ['Furu', 'F', 'Pine'],
    'Birch': ['Bjørk', 'B', 'Birch'],
}
HEUREKA_SITE_INDEX_SPECIES = {'Gran': 'G', 'Furu': 'T', 'Bjørk': 'B'}  # Norwegian name -> Heureka species code
# Column of the Forvaltning sheet with the harvest share (0 - 1) of each species. The active area of a stand is
# scaled with the harvest share of its dominant species (SPECIES_KEY). Adding a species to SPECIES_NAMES requires
# an entry here, and its Norwegian name in HEUREKA_SITE_INDEX_SPECIES (checked by validate_key_definitions())
SPECIES_HARVEST_COLUMN = {'Spruce': 'Gran hogst%', 'Pine': 'Furu hogst%', 'Birch': 'Lauv hogst%'}

# ---------------------------------------------------------------------------------------------------------------
# Options for calculating the average stands (see core/stands.py: average_over_stands())
# ---------------------------------------------------------------------------------------------------------------
# Which sheet of the Forvaltningsplan the stands are read from:
#   'data':        the 'data' sheet. Active area = Prod.areal, the harvest share is ignored (the original method)
#   'forvaltning': the 'Forvaltning' sheet. Active area = Prod.areal x harvest share of the dominant species
STAND_SOURCES = ['data', 'forvaltning']
# What the averages are weighted by:
#   'area':   active area
#   'volume': active volume ('Active volume' in the Forvaltning sheet, which includes the harvest share;
#             'Total' in the data sheet)
#   'trees':  number of active trees, 'Antall trær pr mål' x active area
WEIGHTINGS = ['area', 'volume', 'trees']
# 'arithmetic': sum(w * x) / sum(w)
# 'geometric':  exp(sum(w * ln(x)) / sum(w)), only for the columns in fossagrim_keys_geometric_mean
MEANS = ['arithmetic', 'geometric']
# The original method, used by default everywhere
DEFAULT_STAND_SOURCE, DEFAULT_WEIGHTING, DEFAULT_MEAN = 'data', 'area', 'arithmetic'

# ---------------------------------------------------------------------------------------------------------------
# Layout of the 'Forvaltning' sheet of the Forvaltningsplan, used when the stands are read from it
# (core/forvaltning.py). The headers of the stand list are in row FORVALTNINGSPLAN_QC_HEADER_ROW + 1 (Excel row 7),
# but the headers of the per stand parameters (Fossagrim ID, Trees pr mål, ...) are in the row below (Excel row 8),
# which also holds Excel's totals of the stand list. The stands start in the row after that.
# ---------------------------------------------------------------------------------------------------------------
# Name in the returned table (the same names as in the data sheet): accepted header names in the Forvaltning sheet.
# Headers are compared after stripping white space, ignoring case. When a header occurs more than once (e.g. 'Total',
# 'Gran'), the left most is used.
FORVALTNING_STAND_COLUMNS = {
    'Gnr': ['Gnr'],
    'Bnr': ['Bnr'],
    'Teig': ['Teig'],
    'Bestand': ['Bestand'],
    'Miljøfig': ['Miljøfig'],
    'Bonitering\ntreslag': ['Bonitering\ntreslag', 'Bonitering treslag'],
    'Markslag': ['Markslag'],
    'H.kl': ['H.kl'],
    'Tetthet': ['Tetthet'],
    'År': ['År'],
    'Prod.areal': ['Prod.areal'],
    'Gran': ['Gran'],
    'Furu': ['Furu'],
    'Lauv': ['Lauv'],
    'Total': ['Total', 'Total volum', 'Prod.vol'],
    'Bonitet': ['Bonitet'],
    'Gran hogst%': ['Gran hogst%'],
    'Furu hogst%': ['Furu hogst%'],
    'Lauv hogst%': ['Lauv hogst%'],
    # The harvested volume of each species: its volume x its hogst%. 'Act.vol.<species>' (2026 template) also
    # includes (Hogstår > 0)
    'Gran hogst': ['Gran hogst', 'Act.vol.gran'],
    'Furu hogst': ['Furu hogst', 'Act.vol.furu'],
    'Lauv hogst': ['Lauv hogst', 'Act.vol.lauv'],
    # 'Active.vol' (2026 template): Σ species volume x hogst% x (Hogstår > 0), the same as 'Total hogst'
    'Total hogst': ['Total hogst', 'Active.vol'],
    'Areal status': ['Proj area', 'Proj areal'],
    # 'i' (2026 template): 1 if Hogstår > 0 and Proj areal = 1, the same role as 'Proj vol'
    'Volum status': ['Proj vol', 'i'],
    'Fossagrim ID': ['Fossagrim ID', 'GBTBestand'],
    'Antall trær pr mål': ['Trees pr mål', 'Trees pr daa', 'Antall trær pr mål'],
    'Gjennomsnitts diameter': ['Avg diameter [cm]', 'Gjennomsnitts diameter'],
    'Middelhøyde': ['Mean height [m]', 'Middelhøyde'],
    'Grunnflatesum': ['grunnflatesum [m2/ha]', 'Grunnflatesum'],
    'Svensk bonitet': ['Svensk bonitet'],
    'Plantetetthet': ['Plantetetthet pr daa', 'Plantetetthet'],
    'Rotasjonsperiode': ['Rotasjonsperiode'],
    'Tynnings år': ['Tynnings år'],
}
# Project wide values at the top of the Forvaltning sheet: a label, with the value in the first non-empty cell to
# its right. Name in the returned table: label
FORVALTNING_PROJECT_VALUES = {
    'InventoryYear': 'Inventory yr',
    'Altitude': 'Altitude [m]',
    'Latitude': 'Latitude [deg]',
    'Peat': 'Peat',
    'SoilMoistureCode': 'SoilMoisturecode',
    'VegetationType': 'Volume weighted veg type',
}
FORVALTNING_VOLUME_WEIGHTED_BONITET = 'Volume weighted bonitet'  # Excel's value, only used by qc_averages.py
# Headers of Excel's own totals in the Forvaltning sheet (row 8), only used by qc_averages.py. The first name is that
# of the older templates (e.g. FHF23-0007), the others those of the 2026 template (e.g. FHF-0094). The active volume
# column is the first match to the right of the active area column, and the area per species lies between them.
FORVALTNING_EXCEL_ACTIVE_AREA = ['Active', 'Active.areal']  # Proj area x Proj vol x Prod.areal (no harvest share)
FORVALTNING_EXCEL_ACTIVE_VOLUME = ['Active', 'Act.vol']  # Total hogst x Proj area x Proj vol
FORVALTNING_EXCEL_SPECIES_AREA = {  # Norwegian name (HEUREKA_SITE_INDEX_SPECIES) -> headers
    'Gran': ['Gran', 'Act.area.gran', 'Act.areal.gran'],
    'Furu': ['Furu', 'Act.area.furu', 'Act.areal.furu'],
    'Bjørk': ['Bjørk', 'Act.area.lauv', 'Act.areal.lauv'],
}
# Columns that are calculated when reading the Forvaltning sheet (see core/forvaltning.py)
ACTIVE_AREA_KEY = 'Prod.areal'  # replaced by the harvest adjusted active area
TOTAL_AREA_KEY = 'Prod.areal (total)'  # the original productive area of the stand
ACTIVE_VOLUME_KEY = 'Active volume'  # Total hogst x Proj area x Proj vol, same as Excel's 'Active' volume column
HARVEST_FRACTION_KEY = 'Harvest fraction'  # harvest share of the dominant species
# True when the dominant species is not harvested, but other species are. The harvest share of the stand's volume
# (Total hogst / Total) is then used as harvest share of the area, so that the active volume is not lost
HARVEST_FALLBACK_KEY = 'Harvest share from volume'
# With the Forvaltning sheet, the volume columns hold the harvested (active) volumes: 'Gran', 'Furu' and 'Lauv' are
# '<species> hogst' x Proj area x Proj vol, 'Total' is the active volume, and 'Vol/daa' is active volume / active
# area. So the volume exported to Heureka (V x ProdArea) is the active volume. The standing volumes are kept here:
HARVESTED_VOLUME_COLUMNS = {'Gran': 'Gran hogst', 'Furu': 'Furu hogst', 'Lauv': 'Lauv hogst'}
STANDING_VOLUME_KEYS = {'Gran': 'Gran (standing)', 'Furu': 'Furu (standing)', 'Lauv': 'Lauv (standing)',
                        'Total': 'Total (standing)'}

# ---------------------------------------------------------------------------------------------------------------
# Heureka simulations and result files
# ---------------------------------------------------------------------------------------------------------------
METHODS = ['BAU', 'PRES']  # "Business as usual" and "Preservation"
HEUREKA_PERIOD_LENGTH = 5  # Years per Heureka simulation period
REARRANGED_RESULTS_SHEET = 'Rearranged results'
# Encoding of the semicolon separated csv files that are imported into Heureka. Heureka is a Windows program,
# and these files have always been written with the Windows default (cp1252) encoding.
HEUREKA_CSV_ENCODING = 'cp1252'
# Longest text in the Note column. Heureka imported a note of 231 characters, but failed on one of 251 with "String or
# binary data would be truncated" when simulating the trees. The exact limit is not known.
HEUREKA_MAX_NOTE_LENGTH = 231
EXCEL_MAX_SHEET_NAME_LENGTH = 31

standard_colors = {
    'time_1': '#D9E1F2',
    'products_0': '#A5A5A5',
    'products_1': '#D1D1D1',
    'products_2': '#E8E8E8',
    'substitution_0': '#ED7D31',
    'substitution_1': '#F7C5A3',
    'substitution_2': '#FCE7D8',
    'bau_0': '#FFC000',
    'bau_1': '#FFD85B',
    'bau_2': '#FFEFBD',
    'project_case_0': '#70AD47',
    'project_case_1': '#BBDAA6',
    'project_case_2': '#E0EED6',
    'climate_benefit_0': '#5B9BD5',
    'climate_benefit_1': '#A9CBE9',
    'climate_benefit_2': '#E1EDF7',
    'table_1': '#FCE4D6',
    'cbo_1': '#FFF2CC',
    'buffer_1': '#9BC2E6'
}

standard_linestyles = {
    'time_1': '-',
    'products_0': '--',
    'products_1': '--',
    'products_2': '--',
    'substitution_0': ':',
    'substitution_1': ':',
    'substitution_2': ':',
    'bau_0': '-',
    'bau_1': '-',
    'bau_2': '-',
    'project_case_0': '-.',
    'project_case_1': '-.',
    'project_case_2': '-.',
    'climate_benefit_0': '-',
    'climate_benefit_1': '-',
    'climate_benefit_2': '-',
    'table_1': '-',
    'cbo_1': '-',
    'buffer_1': '-'
}

standard_linewidths = {
    'time_1': 1,
    'products_0': 2,
    'products_1': 1,
    'products_2': 0.5,
    'substitution_0': 2,
    'substitution_1': 1,
    'substitution_2': 0.5,
    'bau_0': 2,
    'bau_1': 1,
    'bau_2': 0.5,
    'project_case_0': 2,
    'project_case_1': 1,
    'project_case_2': 0.5,
    'climate_benefit_0': 2,
    'climate_benefit_1': 1,
    'climate_benefit_2': 0.5,
    'table_1': 1,
    'cbo_1': 1,
    'buffer_1': 1
}

heureka_mandatory_standdata_keys = [
    'StandId',
    'TotalArea',
    'ProdArea',
    'CountyCode',
    'Altitude',
    'Latitude',
    'SiteIndexSpecies',
    'SIS',
    'SoilMoistureCode',
    'VegetationType',
    'Peat',
    'InventoryYear',
    'DGV',
    'DG',
    'H',
    'MeanAge',
    'N',
    'G',
    'V',
    'PropPine',
    'PropSpruce',
    'PropBirch',
    'PropAspen',
    'PropOak',
    'PropBeech',
    'PropSouthernBroadleaf',
    'PropContorta',
    'PropOtherBroadleaf'
]

heureka_standdata_keys = heureka_mandatory_standdata_keys + [
    'AreaLevel2',
    'AreaLevel3',
    'ParentStandId',
    'ImpArea',
    'NCArea',
    'Layer',
    'Register',
    'CoordEast',
    'CoordNorth',
    'DistanceToCoast',
    'RoadId1',
    'RoadId2',
    'ClimateCode',
    'SKSManagementClass',
    'MaturityClass',
    'BlueTargetClass',
    'SIH',
    'SI_Management',
    'BottomLayer',
    'SoilDepth',
    'SoilWater',
    'Texture',
    'SlopeDirectionNorthEast',
    'Ditch',
    'SoilBearingCapacity',
    'Surface',
    'SlopeType',
    'TerrRoadSlope',
    'OwnerType',
    'EvenAgedCode',
    'CAI',
    'DiameterType',
    'DGPine',
    'DGSpruce',
    'DGBirch',
    'DGAspen',
    'DGOak',
    'DGBeech',
    'DGSouthernBroadleaf',
    'DGContorta',
    'DGOtherBroadleaf',
    'HPine',
    'HSpruce',
    'HBirch',
    'HAspen',
    'HOak',
    'HBeech',
    'HSouthernBroadleaf',
    'HContorta',
    'HOtherBroadleaf',
    'SpeciesUser',
    'ProportionSpeciesUser',
    'MeanDiameterSpeciesUser',
    'MeanHeightSpeciesUser',
    'DeadWoodTotal',
    'DeadWoodDecayClass1',
    'DeadWoodDecayClass2',
    'DeadWoodDecayClass3',
    'DeadWoodDecayClass4',
    'DeadWoodDecayClass5',
    'TerrainTransportDistance',
    'LastClearcutYear',
    'LastThinningYear',
    'LastFertilizationYear',
    'LastRegenerationYear',
    'RegenerationMethod',
    'RegenerationSpecies',
    'RegenerationBreeded',
    'Note',
    'UserDefinedVariable1_TaxType',
    'UserDefinedVariable2_RotationPeriod',
    'UserDefinedVariable3_ThinningYear',
    # 'UserDefinedVariable4_PlantDensity',
    'PlantDensity',
    'UserDefinedVariable5_ClimateEffect',
    'UserDefinedVariable6_DeadWoodEffect',
    'UserDefinedVariable7_RecreationEffect',
    'UniqueID',
    'UserDefinedVariable9',
    'UserDefinedVariable10',
    'SetAsideType'
]

heureka_standdata_desc = [
    '','','','','','','','','','','','',
    'Grundytevägd medeldiameter (cm)',
    'Grundytemedelstammens diameter (cm)',
    'Medelhöjd (grundytevägd alt. huvudstammarnas aritmetiska medelhöjd i ungskog)',
    'Medelålder (grundytevägd totalålder. år)',
    'Stamantal (träd per ha. produktiv areal)',
    'Grundyta (m2/ha. produktiv areal)',
    'Volym (m3sk/ha. produktiv areal)',
    '','','','','','','','','','','','','','','','','','','','','','','','','','', '','','','',
    '','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','','',
    '','','','','','','','','','','','År','År','Planter/ha',
    '30 yrs sum of diff. in Total carbon (PRES-BAU), ignoring Soil. ton C/ha',
    '30 yrs sum of diff. in Deadwood >= 20cm (PRES-BAU), m3/h',
    '30 yrs sum of diff. in Recreation Index After (PRES-BAU)','Unique version string','','',''
]

heureka_treatment_keys = [
    # https://www.heurekaslu.se/wiki/Import_of_stand_register
    # https://www.heurekaslu.se/help/index.htm?importera_atgardsforslag.htm
    'AreaLevel2',
    'AreaLevel3',
    'StandId',
    'Treatment',
    'Year',
    'Species',
    'ThinningForm',
    'ThinningGrade',
    'PlantDensity',
    'Note'
]

heureka_treatment_desc = [
    '',
    '',
    '',
    '',
    '',
    '',
    '',
    '',
    'Plants/ha',
    'Description'
]

fossagrim_standdata_keys = [
    'HovedNr',
    'Gnr',
    'Bnr',
    'Teig',
    'Bestand',
    'Miljøfig',
    'Bonitering\ntreslag',
    'Markslag',
    'H.kl',
    'Tetthet',
    'År',
    'Prod.areal',
    'Gran',
    'Furu',
    'Lauv',
    'Total',
    'Vol\n/\ndaa',
    'Tilvekst\n/\ndaa',
    'Fossagrim ID',
    'InventoryYear',
    'CountyCode',
    'Altitude',
    'Latitude',
    'SoilMoistureCode',
    'VegetationType',
    'Peat',
    'Antall trær pr mål',
    'Gjennomsnitts diameter',
    'Middelhøyde',
    'Grunnflatesum',
    'Tretype_Alder_høyde',
    'Svensk bonitet',
    'Plantetetthet',
    'Rotasjonsperiode',
    'Tynnings år'
]

fossagrim_keys_to_average_over = [
    'År',
    'Vol\n/\ndaa',
    'Tilvekst\n/\ndaa',
    'Altitude',
    'Latitude',
    'Antall trær pr mål',
    'Gjennomsnitts diameter',
    'Middelhøyde',
    'Grunnflatesum',
    'Svensk bonitet',
    'Plantetetthet',
    'Rotasjonsperiode',
    'Tynnings år'
]

fossagrim_keys_to_sum_over = [
    'Prod.areal',
    'Gran',
    'Furu',
    'Lauv',
    'Total'
]

fossagrim_keys_to_most_of = [
    'Markslag',
    'SoilMoistureCode',
    'VegetationType',
    'Peat'
]

# Columns that use the geometric mean when mean='geometric' (must be in fossagrim_keys_to_average_over).
# All other averaged columns keep the arithmetic mean. The values must be > 0
fossagrim_keys_geometric_mean = [
    'Vol\n/\ndaa',
    'Antall trær pr mål',
    'Gjennomsnitts diameter',
    'Middelhøyde',
    'Grunnflatesum',
]

# Calculated columns of the Forvaltning sheet (core/forvaltning.py), and how they are treated when averaging
derived_keys_to_sum_over = ['Prod.areal (total)', 'Active volume']
derived_keys_to_average_over = ['Harvest fraction']


def translate_keys_from_fossagrim_to_heureka():
    translation = {}
    for key in fossagrim_standdata_keys:
        if key == 'Bonitering\ntreslag':
            translation['SiteIndexSpecies'] = key
        if key == 'År':
            translation['MeanAge'] = key
        if key == 'Prod.areal':
            translation['ProdArea'] = key
        if key == 'Vol\n/\ndaa':
            translation['V'] = key
        if key in ['InventoryYear', 'CountyCode', 'Altitude', 'Latitude', 'SoilMoistureCode', 'VegetationType', 'Peat']:
            translation[key] = key
        if key == 'Antall trær pr mål':
            translation['N'] = key
        if key == 'Gjennomsnitts diameter':
            translation['DGV'] = key
        if key == 'Middelhøyde':
            translation['H'] = key
        if key == 'Grunnflatesum':
            translation['G'] = key
        if key == 'Svensk bonitet':
            translation['SIS'] = key
        if key == 'Plantetetthet':
            translation['PlantDensity'] = key
        if key == 'Rotasjonsperiode':
            translation['UserDefinedVariable2_RotationPeriod'] = key
        if key == 'Tynnings år':
            translation['UserDefinedVariable3_ThinningYear'] = key
    return translation


def validate_key_definitions():
    """
    Sanity check of the key lists in this module. Raises ValueError if they are inconsistent.
    Called from the unit tests.
    """
    if len(heureka_standdata_keys) != len(heureka_standdata_desc):
        raise ValueError('Length of heureka keys ({}) is not same as description ({})'.format(
            len(heureka_standdata_keys), len(heureka_standdata_desc)))

    for key, desc in [('DGV', 'Grundytevägd medeldiameter (cm)'), ('V', 'Volym (m3sk/ha. produktiv areal)')]:
        if heureka_standdata_keys.index(key) != heureka_standdata_desc.index(desc):
            raise ValueError('Position of {} ({}) does not match with position of its description ({})'.format(
                key, heureka_standdata_keys.index(key), heureka_standdata_desc.index(desc)))

    if len(heureka_treatment_keys) != len(heureka_treatment_desc):
        raise ValueError('Length of heureka treatment keys and descriptions differ')

    for key_list in [fossagrim_keys_to_average_over, fossagrim_keys_to_sum_over, fossagrim_keys_to_most_of]:
        for key in key_list:
            if key not in fossagrim_standdata_keys:
                raise ValueError('Key "{}" is not among default Fossagrim keys'.format(key))

    for key in fossagrim_keys_geometric_mean:
        if key not in fossagrim_keys_to_average_over:
            raise ValueError('Geometric mean key "{}" is not in fossagrim_keys_to_average_over'.format(key))

    # Every tree species needs a harvest column and a Heureka site index species code
    for species, names in SPECIES_NAMES.items():
        if species not in SPECIES_HARVEST_COLUMN:
            raise ValueError('Species "{}" has no harvest column in SPECIES_HARVEST_COLUMN'.format(species))
        if SPECIES_HARVEST_COLUMN[species] not in FORVALTNING_STAND_COLUMNS:
            raise ValueError('Harvest column "{}" of {} is not in FORVALTNING_STAND_COLUMNS'.format(
                SPECIES_HARVEST_COLUMN[species], species))
        if not any(name in HEUREKA_SITE_INDEX_SPECIES for name in names):
            raise ValueError('None of the names {} of species "{}" is in HEUREKA_SITE_INDEX_SPECIES'.format(
                names, species))

    for options, default in [(STAND_SOURCES, DEFAULT_STAND_SOURCE), (WEIGHTINGS, DEFAULT_WEIGHTING),
                             (MEANS, DEFAULT_MEAN)]:
        if default not in options:
            raise ValueError('Default "{}" is not one of {}'.format(default, options))
