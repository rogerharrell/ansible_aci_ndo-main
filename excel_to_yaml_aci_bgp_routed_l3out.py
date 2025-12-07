from datasets.sync_datasets import *

#

'''
The below Block of code runs for building routed link DATA for ACI

'''
sync_excel_data_to_yaml('datasets/ndo-l3out-vars.xlsx','datasets/temp_yaml/excel-to-yaml-routed-links.yaml')
build_aci_l3outs('datasets/temp_yaml/excel-to-yaml-routed-links.yaml', 'aci_data/aci-routed-link.yaml')

print('ansible-playbook  --ask-vault-pass 1ga-ACI-bgp-routed-l3out.yaml -vvv -i aci_hosts_lwr --check')
