from datasets.sync_datasets import *

'''
The below Block of code runs for switch details

'''

# builds the connection ifo for the ACI vars file
sync_excel_data_to_yaml('datasets/aci-switch-details.xlsx','datasets/temp_yaml/excel-to-yaml-switch-details.yaml','Infra')
build_aci_vars_switches('datasets/temp_yaml/excel-to-yaml-switch-details.yaml', 'aci_data/aci_switch_vars.yaml')


'''
The below Block of code runs for switch details

'''