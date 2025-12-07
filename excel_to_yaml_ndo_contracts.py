from datasets.sync_datasets import *
from datasets.sync_datasets_ndo import *

'''
The below Block of code runs for vpc ports

'''

# builds the connection ifo for the ACI vars file
sync_excel_data_to_yaml('datasets/contracts.xlsx','datasets/temp_yaml/excel-to-yaml-ndo-contracts.yaml')
build_mso_contract_vars('datasets/temp_yaml/excel-to-yaml-ndo-contracts.yaml', 'ndo_data/ndo_contract_vars.yaml')




# builds the connection ifo for the ACI vars file
#sync_excel_data_to_yaml('datasets/Contracts_filters.xlsx','datasets/excel-to-yaml-ndo-contracts_filters.yaml')
#build_mso_contract_vars('datasets/excel-to-yaml-ndo-contracts_filters.yaml', 'datasets/mso-contracts-filters.yaml')
