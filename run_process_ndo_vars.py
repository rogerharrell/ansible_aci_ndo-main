import os
import glob
from pathlib import Path
from data_tools import *

# TODO - revisit glob logic since it will match multiple files if they exist in this dir
input_dir = 'datasets/environment_inputs/'


xlsx_files = process_excel_files_in_directory(directory_path=input_dir, file_name_filter='ndo')




# bd_input = list(Path(input_dir).glob("*ndo-bd-vars.xlsx"))[0].resolve()
# epg_input = list(Path(input_dir).glob("*ndo-epg-vars.xlsx"))[0].resolve()
# l3out_input = list(Path(input_dir).glob("*ndo-l3out-vars.xlsx"))[0].resolve()




# BD_VARS
# 2a,2b,2c,2d,2e ,2ea
# builds the connection ifo for the ACI vars file

environment_objects=sync_multiple_excel_files_to_pyobj(xlsx_files)
yaml_out('datasets/environment_inputs/testout.yaml',environment_objects)


 
sync_excel_data_to_yaml(bd_input,'datasets/temp_yaml/excel-to-yaml-ndo-bd-vars.yaml')
build_ndo_bd_vars_v1('datasets/temp_yaml/excel-to-yaml-ndo-bd-vars.yaml', 'ndo_data/test/test_ndo_bd_vars.yaml')
# 


# EPG VARS
# builds the connection info for the NDO vars file
sync_excel_data_to_yaml(epg_input,'datasets/temp_yaml/excel-to-yaml-ndo-epg-vars.yaml')
build_ndo_epg_vars_v1('datasets/temp_yaml/excel-to-yaml-ndo-epg-vars.yaml', 'ndo_data/test/test_ndo_epg_vars.yaml')

#

#L3out EEPG
# builds the connection ifo for the ACI vars file
sync_excel_data_to_yaml(l3out_input,'datasets/temp_yaml/excel-to-yaml-ndo-l3out-vars.yaml')
build_ndo_l3out_vars_v1('datasets/temp_yaml/excel-to-yaml-ndo-l3out-vars.yaml', 'ndo_data/test/test_l3out_eepg_vars.yaml')



