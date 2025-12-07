from datasets.sync_datasets import *

'''
The below Block of code runs for vpc ports

'''

# builds the connection ifo for the ACI vars file
sync_excel_data_to_yaml('datasets/build-lpl-connections.xlsx','datasets/temp_yaml/excel-to-yaml-vpc-interfaces.yaml')
build_aci_vars_interface_selectors_vpc('datasets/temp_yaml/excel-to-yaml-vpc-interfaces.yaml', 'aci_data/aci-interface_selectors_vpc.yaml')
print('the output file you need to work with is aci-interface_selectors_vpc.yaml')

'''
The above Block of code runs for vpc ports

'''