from datasets.sync_datasets import *
from datasets.sync_datasets_ndo import *

'''
The below Block of code runs for l3outs

'''

# builds the connection ifo for the ACI vars file
sync_excel_data_to_yaml('datasets/ndo-l3out-vars.xlsx','datasets/temp_yaml/excel-to-yaml-ndo-l3out-vars.yaml')
build_ndo_l3out_vars('datasets/temp_yaml/excel-to-yaml-ndo-l3out-vars.yaml', 'ndo_data/ndo_schema_l3out_vars.yaml')

print('VARs file: ndo_data/ndo_schema_l3out_vars.yaml')
print('ansible-playbook  --ask-vault-pass 2f-NDO-AddL3out.yaml -vvv -i <ndo_hosts> --check')
print('ansible-playbook  --ask-vault-pass 2fa-NDO-AddL3out-EEPG.yaml -vvv -i <ndo_hosts> --check')
print('ansible-playbook  --ask-vault-pass 2fb-NDO-AddL3out-EEPG-subnet.yaml -vvv -i <ndo_hosts> --check')
