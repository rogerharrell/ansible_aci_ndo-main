from datasets.sync_datasets import *
from datasets.sync_datasets_ndo import *

'''
The below Block of code runs for vpc ports

'''

# builds the connection ifo for the ACI vars file
sync_excel_data_to_yaml('datasets/ndo-bd-vars.xlsx','datasets/temp_yaml/excel-to-yaml-ndo-bd-vars.yaml')
build_ndo_bd_vars('datasets/temp_yaml/excel-to-yaml-ndo-bd-vars.yaml', 'ndo_data/ndo_schema_bd_epg_vars.yaml')



