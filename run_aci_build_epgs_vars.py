from datasets.sync_datasets import *
import os
from pprint import pprint

'''
Parses prepared interface to EPG outputs ending in '-EPG-Assignments' into YAML VARs to run EPG configuration playbook against.
'''

# Build list of XL files to process from a the port_cfg_inputs/ directory ending in -EPG-Assignments
input_dir = 'datasets/port_cfg_xl_inputs/'
output_dir = 'aci_data/port_cfg_ansible_vars/'

xlsx_files = process_excel_files_in_directory(directory_path=input_dir, file_name_filter='-EPG-Assignments')

print('Ansible playbook command to run:')
# Build Ansible VAR input for each file in the xlsx_files list
for file in xlsx_files:
    ansible_var_output_path = os.path.join(output_dir, "ansible-var-" + os.path.basename(file).replace('.xlsx', '.yaml'))
    
    # Generate list from Excel file used to build Ansible VARs.
    # YAML is generated as an artifact but is not used to generate the ansible output. 
    epg_assignment_list = sync_excel_data_to_yaml(file, 'datasets/temp_yaml/' + os.path.basename(file).replace('.xlsx', '.yaml'))    

    #Build Ansible VARs for the XL file in this loop.
    epg_bulk_load_from_list(epg_assignment_list, ansible_var_output_path)

    print(f"ansible-playbook --ask-vault-pass 1d-runbook-aci-add-interfaces-to-epg.yaml -e '@{ansible_var_output_path}' -vvv -i <INVENTORY FILE> --check")

print("remove '--check' flag to arm.")
