from datasets.sync_datasets import *



'''
The below Block of code runs for static ports

'''

# builds the connection ifo for the ACI vars file
sync_excel_data_to_yaml('datasets/build-lpl-connections.xlsx','datasets/temp_yaml/excel-to-yaml-aci-static-ports.yaml')
build_aci_vars_interface_selectors('datasets/temp_yaml/excel-to-yaml-aci-static-ports.yaml', 'aci_data/aci-interface_selectors.yaml')
print("your working file will be aci-interface_selectors.yaml ")

'''
The above Block of code runs for static ports

'''