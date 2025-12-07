# This is a WIP, use at your own risk

from datasets.sync_datasets import *

#

'''
The below Block of code runs to convert the EPG SoT to yaml data.

The goal would be to build a complete sync from a real SoT(not excel) to the fabrics.

'''

# sync_excel_data_to_yaml has an optional value to specify the sheet, but will default to Sheet1 for backwards compatibility

do_not_touch_epg_list = ['esx-mgmt-epg','vcenter-epg','vmotion-epg','kvm-epg','esxmgmt-epg']
sync_excel_data_to_yaml('datasets/epg-SoT-from-Box.xlsx','datasets/temp_yaml/epg-SoT-from-Box.yaml', excel_sheet='EPG Data')
build_epg_sot_environments('datasets/temp_yaml/epg-SoT-from-Box.yaml','datasets/SoT/', do_not_touch_epg_list)

#build_aci_l3outs('datasets/temp_yaml/excel-to-yaml-routed-links.yaml', 'aci_data/aci-routed-link.yaml')
#print('the file you need to use is /aci-routed-link.yaml')
'''
The above Block of code runs for building epg DATA
'''
