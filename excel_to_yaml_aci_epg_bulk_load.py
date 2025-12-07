from datasets.sync_datasets import *

#

'''
The below Block of code runs for building epg DATA

'''
sync_excel_data_to_yaml('datasets/epg-interface-aci_bulk_load_data.xlsx','datasets/temp_yaml/excel-to-yaml-aci-epg-bulk-load-data.yaml')


epg_bulk_load('datasets/temp_yaml/excel-to-yaml-aci-epg-bulk-load-data.yaml', 'aci_data/aci-epg_bulk_load_data.yaml')
print('the file you need to use is aci_data/aci-epg_bulk_load_data.yaml ')
'''
The above Block of code runs for building epg DATA

'''