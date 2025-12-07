from datasets.sync_datasets import *
from datasets.sync_datasets_ndo import *

# builds the connection info for the NDO vars file
sync_excel_data_to_yaml('datasets/ndo-epg-vars.xlsx','datasets/temp_yaml/excel-to-yaml-ndo-epg-vars.yaml')
build_ndo_epg_vars('datasets/temp_yaml/excel-to-yaml-ndo-epg-vars.yaml', 'ndo_data/ndo_schema_bd_epg_vars.yaml')

#
print('VARs file: ndo_data/ndo_schema_bd_epg_vars.yaml')
print('ansible-playbook  --ask-vault-pass 2a-NDO-CreateTenant.yaml -vvv -i <ndo_hosts> --check')
print('ansible-playbook  --ask-vault-pass 2b-NDO-AddSchema.yaml -vvv -i <ndo_hosts> --check')
print('ansible-playbook  --ask-vault-pass 2e-NDO-AddEPG.yaml -vvv -i <ndo_hosts> --check')
print('ansible-playbook  --ask-vault-pass 2ea-NDO-AddDomainEPG.yaml -vvv -i <ndo_hosts> --check')