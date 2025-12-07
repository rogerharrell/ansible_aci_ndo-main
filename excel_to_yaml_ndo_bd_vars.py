from datasets.sync_datasets import *
from datasets.sync_datasets_ndo import *


# 2a,2b,2c,2d,2e ,2ea
# builds the connection ifo for the ACI vars file
sync_excel_data_to_yaml('datasets/ndo-bd-vars.xlsx','datasets/temp_yaml/excel-to-yaml-ndo-bd-vars.yaml')
build_ndo_bd_vars('datasets/temp_yaml/excel-to-yaml-ndo-bd-vars.yaml', 'ndo_data/ndo_schema_bd_epg_vars.yaml')
# 



