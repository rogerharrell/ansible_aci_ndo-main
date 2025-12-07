from openpyxl import Workbook, load_workbook
from pprint import pprint
import os
import glob
import yaml
import json
import csv
import re

debug = 1
#These are EGs modules that i am adapting.
#import yamlModules

# Dictionary to hold translations for site names and other identifiers
translation_dict = {'DC11': 'Ashburn DC11',
                    'CH3': 'Chicago CH3',
                    'DC11:01:011202': 'Ashburn DC11:01:011202 Prod Cage',
                    'DC11:01:011121': 'Ashburn DC11:01:011121 QA Cage',
                    'CH3:03:033165' : 'Chicago CH3:03:033165 Prod Cage',
                    'CH3:03:033515' : 'Chicago CH3:03:033515 Old Cage',
                    'DC11:01:011347': 'Ashburn DC11:01:011347 Old Cage',
}

# Function to sync Excel data to YAML format
# This function reads an Excel file, extracts data from a specified sheet,
# and writes it to a YAML file in a structured format. Credit to Eric Gregg for original code.
def sync_excel_data_to_yaml(workbook_file_in, yaml_file_output, excel_sheet='Sheet1'):
    workbook = load_workbook(workbook_file_in, data_only=True)
    #sheet = "Sheet1"
    ws = workbook[excel_sheet]

    row_1_headers = 1
    flag = 1

    # output is a list of dictionaries yaml_list
    yaml_list = []

    # sets max column for building lists
    for colNum in range(1, ws.max_column + 1):
        if ws.cell(row=row_1_headers, column=colNum).value is None:
            flag = 0
            if debug == 2:print(f"The first empty cell in row {row_1_headers} is:", ws.cell(row=1, column=colNum), f" at column {colNum}")
            break
    if flag and debug == 2: print('No Empty column found in row')

    # builds a list that will be used for Key values in yaml_out
    for row1 in ws.iter_rows(min_row=1, max_row=1, max_col=colNum):
        #print(row1)
        temp_list = []
        for cell1 in row1:
            if debug == 2: print(cell1.value)
            if cell1.value is not None:
                transformed_value = str(cell1.value).replace(' ', '_').lower()
                temp_list.append(transformed_value)

        #At this point we have a list of keys built from the XLSX headers for the YAML output ['national_pokedex_number', 'pokemon_name', 'type_1', 'type_2', 'height', 'weight']
        for row in ws.iter_rows(min_row=2, max_col=colNum):
            #stops at the first empty cell in the first column
            if row[0].value is not None:
                row_list = []
                for cell1 in row:
                    value = cell1.value
                    if isinstance(value, str):
                        value = value.strip()#fix leading and trailing spaces if for string values
                    row_list.append(value)
                temp_dict = dict(zip(temp_list, row_list))
                yaml_list.append(temp_dict)
                # At this point we have a list of dictionaries for the YAML output.
                # Zip combines the keys and values into a dictionary for each row.
        yaml_out(yaml_file_output, yaml_list)
        return yaml_list #ACP - This is actually the list of dictionaries from the called function that gets used to build the YAML file output.
    
def sync_multiple_excel_data_to_yaml(workbook_file_list_in, yaml_file_output, excel_sheet='Sheet1'):
    '''
    Function to process multiple Excel files and convert them into a single YAML file.
    
    Parameters:
    workbook_file_list_in (list): List of Excel files to process.
    yaml_file_output (str): Output YAML file path.
    excel_sheet (str): The name of the sheet to read from each Excel file. Defaults to 'Sheet1'.
    
    Returns:
    list: A list of dictionaries containing the processed data.
    '''
    # output is a list of dictionaries yaml_list
    yaml_list = []
    if debug == 1: print(workbook_file_list_in)

    for workbook_file in workbook_file_list_in:
        print(f"Adding workbook file: {os.path.basename(workbook_file)} to {yaml_file_output}")

        workbook = load_workbook(workbook_file, data_only=True)
        #sheet = "Sheet1"
        ws = workbook[excel_sheet]

        row_1_headers = 1
        flag = 1


        # sets max column for building lists
        for colNum in range(1, ws.max_column + 1):
            if ws.cell(row=row_1_headers, column=colNum).value is None:
                flag = 0
                if debug == 2: print(f"The first empty cell in row {row_1_headers} is:", ws.cell(row=1, column=colNum), f" at column {colNum}")
                break
        if flag: print('No Empty column found in row')

        # builds a list that will be used for Key values in yaml_out
        for row1 in ws.iter_rows(min_row=1, max_row=1, max_col=colNum):
            #print(row1)
            temp_list = []
            for cell1 in row1:
                if debug == 2: print(cell1.value)
                if cell1.value is not None:
                    transformed_value = str(cell1.value).replace(' ', '_').lower()
                    temp_list.append(transformed_value)

            #At this point we have a list of keys built from the XLSX headers for the YAML output ['national_pokedex_number', 'pokemon_name', 'type_1', 'type_2', 'height', 'weight']
            for row in ws.iter_rows(min_row=2, max_col=colNum):
                #stops at the first empty cell in the first column
                if row[0].value is not None:
                    row_list = []
                    for cell1 in row:
                        value = cell1.value
                        if isinstance(value, str):
                            value = value.strip()#fix leading and trailing spaces if for string values
                        row_list.append(value)
                    temp_dict = dict(zip(temp_list, row_list))
                    yaml_list.append(temp_dict)
                    # At this point we have a list of dictionaries for the YAML output.
                    # Zip combines the keys and values into a dictionary for each row.
    yaml_out(yaml_file_output, yaml_list)
    return yaml_list #ACP - This is actually the list of dictionaries from the called function that gets used to build the YAML file output.

def sync_multiple_excel_files_to_pyobj(workbook_file_list_in, excel_sheet='Sheet1'):
    '''
    work in prog 8/20
    Function to process multiple Excel files and convert them into a single python object
    
    Parameters:
    workbook_file_list_in (list): List of Excel files to process.
    yaml_file_output (str): Output YAML file path.
    excel_sheet (str): The name of the sheet to read from each Excel file. Defaults to 'Sheet1'.
    
    Returns:
    list: A list of dictionaries containing the processed data.
    '''
    # output is a list of dictionaries yaml_list

    
    sheet_list = []
    output_list = []
    if debug == 1: print(workbook_file_list_in)

    for workbook_file in workbook_file_list_in if isinstance(workbook_file_list_in, list) else [workbook_file_list_in]:
        #print(f"Adding workbook file: {os.path.basename(workbook_file)} to {yaml_file_output}")

        workbook = load_workbook(workbook_file, data_only=True)
        #sheet = "Sheet1"
        #ws = workbook[excel_sheet]

        row_1_headers = 1
        flag = 1
        

        for ws in workbook.worksheets:
            sheet_list = []  # Reset sheet_list for each worksheet

            print(f"Processing sheet: {ws.title}")


            # sets max column for building lists
            for colNum in range(1, ws.max_column + 1):
                if ws.cell(row=row_1_headers, column=colNum).value is None:
                    flag = 0
                    if debug == 2: print(f"The first empty cell in row {row_1_headers} is:", ws.cell(row=1, column=colNum), f" at column {colNum}")
                    break
            if flag: print('No Empty column found in row')

            # builds a list that will be used for Key values in yaml_out
            for row1 in ws.iter_rows(min_row=1, max_row=1, max_col=colNum):
                #print(row1)
                temp_list = []
                for cell1 in row1:
                    if debug == 2: print(cell1.value)
                    if cell1.value is not None:
                        transformed_value = str(cell1.value).replace(' ', '_').lower()
                        temp_list.append(transformed_value)

                #At this point we have a list of keys built from the XLSX headers for the YAML output ['national_pokedex_number', 'pokemon_name', 'type_1', 'type_2', 'height', 'weight']
                for row in ws.iter_rows(min_row=2, max_col=colNum):
                    #stops at the first empty cell in the first column
                    if row[0].value is not None:
                        row_list = []
                        for cell1 in row:
                            value = cell1.value
                            if isinstance(value, str):
                                value = value.strip()#fix leading and trailing spaces if for string values
                            row_list.append(value)
                        temp_dict = dict(zip(temp_list, row_list))
                        #sheet_list.append(temp_dict)
                        # At this point we have a list of dictionaries for the YAML output.
                        # Zip combines the keys and values into a dictionary for each row.            
                        sheet_list.append(temp_dict)  
            output_list.append({ws.title: sheet_list})  # Append the processed sheet to yaml_list
            pprint(output_list, sort_dicts=False)
    return output_list #ACP - This is actually the list of dictionaries from the called function that gets used to build the YAML file output.

def process_excel_files_in_directory(directory_path, file_name_filter=''):
    '''
    Function to locate .xlsx files in a given directory returning only files matching the provided string filter.
    
    Parameters:
    directory_path (str): The path to the directory containing Excel files.
    file_name_filter (str): A string to filter the Excel files by their names.
                            If empty, all files will be processed.
    
    Returns:
    list of files for further processing
    '''
 
    if not file_name_filter:
        print("No file name filter provided.")
        return

    # match all Excel files in the specified directory that are not temporary files and are in teh list of sites to process
    xlsx_files = [
        f for f in glob.glob(os.path.join(directory_path, '*.xlsx'))
        if not os.path.basename(f).startswith('~$')
        and file_name_filter in os.path.basename(f)
    ]

    print(f"Found {len(xlsx_files)} Excel files to process.")

    if not xlsx_files:
        print("No Excel files found to process.")
        return
    
    return(xlsx_files)


def xl_devices_to_netbox_yaml(xl_infra_file, yaml_file):
    print(f"Processing Excel inventory YAML file {xl_infra_file} to Netbox YAML file {yaml_file}")
    #initialize a list to hold rack data dictionaries.
    xl_inventory = read_yaml_in(xl_infra_file)
    all_data = {}
    racks = []
    devices = []
    pdu = []
    status_translation = {
        'active': 'active',
        'null': 'planned',
        'yes': 'active',
        }

    for item in xl_inventory:
        dcnode_id = item.get('dcnode-id', '')
        # only read in racks that have a dcnode_id that ends with -00 and have a rack name.
        # TODO move like dict items here and add device specific fields in elif blocks
        if item['device_type'] == 'Rack':
            location_full = item.get('cage') #collect Full location value from excel 'cage' field for further processing
            site = location_full.split(':', 2)[0]
            if debug == 1: print(f'processing rack {item.get('rack')}')
            # as we read in this data, we will build a dictionary for each rack using NB native keys and init default values for those that are required.
            # Extract only the characters before the first colon for 'site' and 'location'
            # pprint(rack, sort_dicts=False)
            # location_full = item.get('cage') #collect Full location value from excel 'cage' field for further processing
            # site = location_full.split(':', 2)[0]
            #print(f" translating {site} to {translation_dict[site]}")
            #TODO add rack specs width/depth/etc
            rack_dict = {
                'name': item.get('rack'),
                'site': translation_dict[site],
                'location': location_full,
                'rack-role': item.get('device_role', 'Unknown Role'),
                'description': translation_dict[location_full],
                'tenant': 'LPLF',  # Assuming tenant is constant, adjust as needed
            }

            racks.append(rack_dict)
            if debug == 1: print(f'adding {rack_dict['name']} to racks list')
        elif item['device_type'] == 'PDU':
            if debug == 1: print(f'adding {item['device_type']} to pdu list')
        elif item['device_type'] == 'PNL':
            if debug == 1: print(f'adding {item['device_type']} to pnl list')

        # Process all other device types
        elif item['model'] is not None and item['device_type'] is not None:


            if item['hostname']== 'N/A':
                print(f"Removing device placeholder hostname from {item['dcnode-id']} ")
            # Remove '-A' or '-E' at the end of the model if it starts with 'C'
            # for Catalyst models, we will remove the last two characters if they are -A or -E
            # This is to normalize the model number for NetBox compatibility.
            # Example: C9500-24Y4C-A becomes C9500-24Y4C
            model = item.get('model')
            if isinstance(model, str) and model.startswith('C') and (model.endswith('-A') or model.endswith('-E')):
                part_number = model[:-2]
                print(f"Normalizing model {model} to {part_number}")
            elif isinstance(model, str) and model.startswith('UCSX-9508'):
                part_number = 'UCS-X9508'
                print(f"Normalizing model {model} to {part_number}")
            elif isinstance(model, str) and model.startswith('UCS-FI-6454'):
                part_number = 'UCS-FI-6454'
                print(f"Normalizing model {model} to {part_number}")
            elif isinstance(model, str) and model.startswith('TE-'): #Normalize Infoblox Models to match netbox device types
                part_number = 'TE-' + model.split('-')[1]  # Assuming TE- models have a part number after the first hyphen
                print(f"Normalizing model {model} to {part_number}")
            elif isinstance(model, str) and model.startswith('FPR-'): #Normalize Infoblox Models to match netbox device types
                part_number = 'FPR-' + model.split('-')[1]  # Assuming FPR- models have a part number after the first hyphen
                print(f"Normalizing model {model} to {part_number}")
            elif isinstance(model, str) and model.startswith('Radware'):
                part_number = model.split(' ')[1]  # Assuming Radware models have a part number after the first space. 
                print(f"Normalizing model {model} to {part_number}")
            elif isinstance(model, str) and model.startswith('UCSX-')and model.endswith('-M6')or model.endswith('-M7'):
                print(f"skipping compute blade model {model}")
                continue
            else:
                part_number = model

            swc_dict = {
                'name': item.get('hostname'),
                'site': translation_dict[site],
                'location': location_full,
                'part_number': part_number,
                'serial': item.get('serial'),
                'rack': item.get('rack'),
                # Extract the number from a string like "RU##"
                'position': int(item.get('ru', '').replace('RU', '')) if item.get('ru', '').startswith('RU') else None,
                'device_type': item.get('device_type'),
                #'status': item.get('installed?'),
                'status': status_translation[item.get('installed?')] if item.get('installed?') in status_translation else 'inventory',
                'asset_tag': item.get('asset_tag'),
                'oob_mgmt': item.get('mgmt_ip_address'),
                'cimc_ip': item.get('cimc_ip'),
                'nickname': item.get('nickname'),
                'managing_team': item.get('team'),
                'dc_node_id': item.get('dcnode-id'),
                'console_ssh': item.get('console_address'),
                'description': item.get('nickname'),
                'role': item.get('device_role'),  # Placeholder for device role, needs to be defined
                'custom_fields': {'po_number': item.get('BPO#'),
                                  'chassis_mgmt_ip': item.get('oob_mgmt'),
                                  "managing_team": item.get('managing_team'),
                                  "dc_node_id": item.get('dcnode-id'),
                                  "console_ssh": item.get('console_ssh'),
                                  'nickname': item.get('nickname'),}
            }
            
            devices.append(swc_dict)
            if debug == 1: print(f'adding {item['device_type']} {item['model']} {item['hostname']}to devices list')
        else:
            if debug == 1: print(f'unhandled device {item['dcnode-id']}')

    if debug == 2: pprint(racks)
    if debug == 2: pprint(devices)

    all_data['racks'] = racks
    all_data['devices'] = devices
    all_data['pdus'] = pdu

    #pprint(all_data["switches"])

    yaml_out('test_outputs_netbox/xl2nb_inventory.yaml', all_data)
    return all_data  # Return the dictionary containing all data for further processing



def excel_to_dict_v0(workbook_file_list_in, yaml_file_output):
    '''
    Function to process multiple Excel files and convert them into a single YAML file.
    Credit to Eric Gregg for sheet parsing locic.
    
    Parameters:
    workbook_file_list_in (list): List of Excel files to process.
    yaml_file_output (str): Output YAML file path.
    
    Returns:
    list: A list of dictionaries containing the processed data.
    '''
    # output is a list of dictionaries yaml_list

    sheet_list = []
    yaml_list = []
    if debug == 1: print(workbook_file_list_in)

    for workbook_file in workbook_file_list_in if isinstance(workbook_file_list_in, list) else [workbook_file_list_in]:
        print(f"Adding workbook file: {os.path.basename(workbook_file)} to {yaml_file_output}")

        workbook = load_workbook(workbook_file, data_only=True)
        #sheet = "Sheet1"
        #ws = workbook[excel_sheet]

        row_1_headers = 1
        flag = 1

        for ws in workbook.worksheets:
            sheet_list = []  # Reset sheet_list for each worksheet

            print(f"Processing sheet: {ws.title}")


            # sets max column for building lists
            for colNum in range(1, ws.max_column + 1):
                if ws.cell(row=row_1_headers, column=colNum).value is None:
                    flag = 0
                    if debug == 2: print(f"The first empty cell in row {row_1_headers} is:", ws.cell(row=1, column=colNum), f" at column {colNum}")
                    break
            if flag: print('No Empty column found in row')

            # builds a list that will be used for Key values in yaml_out
            for row1 in ws.iter_rows(min_row=1, max_row=1, max_col=colNum):
                #print(row1)
                temp_list = []
                for cell1 in row1:
                    if debug == 2: print(cell1.value)
                    if cell1.value is not None:
                        transformed_value = str(cell1.value).replace(' ', '_').lower()
                        temp_list.append(transformed_value)

                #At this point we have a list of keys built from the XLSX headers for the YAML output ['national_pokedex_number', 'pokemon_name', 'type_1', 'type_2', 'height', 'weight']
                for row in ws.iter_rows(min_row=2, max_col=colNum):
                    #stops at the first empty cell in the first column
                    if row[0].value is not None:
                        row_list = []
                        for cell1 in row:
                            value = cell1.value
                            if isinstance(value, str):
                                value = value.strip()#fix leading and trailing spaces if for string values
                            row_list.append(value)
                        temp_dict = dict(zip(temp_list, row_list))
                        #sheet_list.append(temp_dict)
                        # At this point we have a list of dictionaries for the YAML output.
                        # Zip combines the keys and values into a dictionary for each row.            
                        sheet_list.append(temp_dict)  
            yaml_list.append({ws.title: sheet_list})  # Append the processed sheet to yaml_list
            pprint(yaml_list, sort_dicts=False)
    yaml_out(yaml_file_output, yaml_list)
    return yaml_list


############################
## Start Simple Functions ##
############################

def process_excel_input_files_in_directory(directory_path='', file_name_filter=''):
    ''' 
    Function to process all Excel files in a directory that match a given filter 
    
    Parameters:
    directory_path (str): The path to the directory containing Excel files.
    file_name_filter (str): A string to filter the Excel files by their names. 
                            If empty, all files will be processed.
    
    Returns:
    None: The function processes the files and generates output YAML files.
    '''
    
    if not file_name_filter:
        print("No file name filter provided.")
        return []

    # match all Excel files in the specified directory that are not temporary files and match the filter
    xlsx_files = [
        f for f in glob.glob(os.path.join(directory_path, '*.xlsx'))
        if not os.path.basename(f).startswith('~$')
        and file_name_filter in os.path.basename(f)
    ]

    print(f"Found {len(xlsx_files)} Excel files to process.")

    if not xlsx_files:
        print("No Excel files found to process.")
        return []

    return xlsx_files

def excel_to_dict(file_path):
    '''
    Function to convert an Excel file into a dictionary format. No data transformation is applied to the headers.
    
    Parameters:
    file_path (str): The path to the Excel file.

    Returns:
    dict: A dictionary where keys are sheet names and values are lists of dictionaries representing rows.
    '''

    wb = load_workbook(filename=file_path, data_only=True)
    result = {}
    # Iterate through each sheet in the workbook
    for sheet in wb.sheetnames:
        ws = wb[sheet]
        rows = list(ws.iter_rows(values_only=True))
        # Skip empty sheets
        if not rows:
            result[sheet] = []
            continue

        # Process the first row as headers and the rest as data
        # Extract headers from the first row, replacing spaces with underscores and converting to lowercase
        headers = []
        for header in rows[0]:
            if header is not None:
                headers.append(str(header))

        # Skip the first row (headers) and process the rest of the rows
        data_rows = rows[1:]
        sheet_data = []

        # Convert each row into a dictionary using headers
        for row in data_rows:
            if any(cell is not None for cell in row):  # skip empty rows
                # Create a dictionary for the row, mapping each header to its corresponding cell value (as string)
                row_dict = {}
                for i in range(len(headers)):
                    row_dict[headers[i]] = str(row[i])
                sheet_data.append(row_dict)

        result[sheet] = sheet_data

    return result #Returns a dictionary with sheet names as keys and lists of dictionaries as values


def translate_nested_dict(data, translation_dict):
    """
    Recursively translate keys in nested dictionaries. 
    Only translates keys that are in the translation_dict.
    """
    if isinstance(data, dict):
        translated = {}
        for k, v in data.items():
            if k in translation_dict:
                new_key = translation_dict.get(k, k)
                translated[new_key] = translate_nested_dict(v, translation_dict)
        return translated
    elif isinstance(data, list):
        # Recursively translate each item in the list
        translated_list = []
        for item in data:
            translated_item = translate_nested_dict(item, translation_dict)
            translated_list.append(translated_item)
        return translated_list
    else:
        return data

def yaml_out(yFile,dict_in):
    #yaml.Dumper.ignore_aliases = lambda *args: True
    with open( yFile,'w' ) as file:
        document = yaml.dump(dict_in, file,sort_keys=False)
        #pprint.pprint((controllers))
        return ()

def read_yaml_in(yFile):
    import yaml
    import pprint

    with open( yFile ) as file:
        yaml_results = yaml.load(file, Loader=yaml.FullLoader)
        #pprint.pprint((controllers))
        return (yaml_results)
    
def lod_to_csv(dict_in, csv_out):
    data=dict_in
    
    fieldnames = data[0].keys()

    with open(csv_out, 'w', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(data)
    print(f'CSV exported to {csv_out}')





def remove_dups(list_in):
    # get rid of the duplicate entries in schema

    seen = set()
    output_list = []
   
    for d in list_in:
        t = tuple(d.items())
        if t not in seen:
            seen.add(t)
            output_list.append(d)
    return(output_list)
    
def build_ndo_bd_vars_v1(yaml_file_in, yaml_file_output):
    # call yaml module to read in the data
    yaml_list = (read_yaml_in(yaml_file_in))

    # output dictionaries

    schema_vars = {}
    bd_ip_vars = {}
    bd_vars = {}



    final_dict = {}

    # output lists
    schema_list = []
    bd_list = []
    bd_ip_list = []


    for each_yaml_dict in yaml_list:
        # various dictionaries as needed or each line
        temp_dict1 = {}
        temp_dict2 = {}
        

        # start Building the dictionaries for ansible consummption

        temp_dict1['schema_name'] = each_yaml_dict['bd_schema']
        temp_dict1['template_name'] = each_yaml_dict['bd_template']
        temp_dict1['tenant'] = 'common'
        temp_dict1['state'] = 'present'
        schema_list.append(temp_dict1)

        temp_dict2['bd_schema_name'] = each_yaml_dict['bd_schema']
        temp_dict2['bd_template_name'] = each_yaml_dict['bd_template']
        temp_dict2['bd_name'] = each_yaml_dict['new_bd_name']
        temp_dict2['layer2_stretch'] = each_yaml_dict['layer2_stretch']
        temp_dict2['state'] = each_yaml_dict['state']
        temp_dict2['vrf_name'] = each_yaml_dict['vrf_name']
        temp_dict2['vrf_schema'] = each_yaml_dict['vrf_schema']
        temp_dict2['vrf_template'] = each_yaml_dict['vrf_template']
        temp_dict2['tenant'] = 'common'
   
        bd_list.append(temp_dict2)        


        for site_key in each_yaml_dict.keys():
            temp_dict3 = {}
            if "ASH" in site_key:
                temp_dict3['site'] = "ash"
                subnet = each_yaml_dict['ASH BD Subnet']

                ip,mask = subnet.split('/')
                octets = ip.split('.')
                octets[-1] = '1'
                dg_value = '.'.join(octets)

                dg_value_full = f"{dg_value}/{mask}"

                temp_dict3['bd_schema_name'] = each_yaml_dict['bd_schema']
                temp_dict3['dg_ip'] = dg_value_full
                temp_dict3['bd_name'] = each_yaml_dict['new_bd_name']
                temp_dict3['bd_template_name'] = each_yaml_dict['bd_template']
                temp_dict3['state'] = each_yaml_dict['state']
                bd_ip_list.append(temp_dict3)


            if "CHI" in site_key:
                temp_dict3['site'] = "chi"
                subnet = each_yaml_dict['CHI BD Subnet']

                ip,mask = subnet.split('/')
                octets = ip.split('.')
                octets[-1] = '1'
                dg_value = '.'.join(octets)

                dg_value_full = f"{dg_value}/{mask}"

                temp_dict3['bd_schema_name'] = each_yaml_dict['bd_schema']
                temp_dict3['dg_ip'] = dg_value_full
                temp_dict3['bd_name'] = each_yaml_dict['new_bd_name']
                temp_dict3['bd_template_name'] = each_yaml_dict['bd_template']
                temp_dict3['state'] = each_yaml_dict['state']
                bd_ip_list.append(temp_dict3)
            if "QPA-A" in site_key:
                temp_dict3['site'] = "qap-ash"
                subnet = each_yaml_dict['QPA-A BD Subnet']

                ip,mask = subnet.split('/')
                octets = ip.split('.')
                octets[-1] = '1'
                dg_value = '.'.join(octets)

                dg_value_full = f"{dg_value}/{mask}"

                temp_dict3['bd_schema_name'] = each_yaml_dict['bd_schema']
                temp_dict3['dg_ip'] = dg_value_full
                temp_dict3['bd_name'] = each_yaml_dict['new_bd_name']
                temp_dict3['bd_template_name'] = each_yaml_dict['bd_template']
                temp_dict3['tenant'] = each_yaml_dict['tenant']
                temp_dict3['vrf_schema'] = each_yaml_dict['vrf_schema']
                temp_dict3['vrf_template'] = each_yaml_dict['vrf_template']
                temp_dict3['state'] = each_yaml_dict['state']
                bd_ip_list.append(temp_dict3)
            if "ash-q0a" in site_key:
                temp_dict3['site'] = "ash-q0a"
                subnet = each_yaml_dict['ash-q0a BD Subnet']
                if subnet == '#N/A':
                    dg_value_full = ""
                else:
                    ip,mask = subnet.split('/')
                    octets = ip.split('.')
                    octets[-1] = '1'
                    dg_value = '.'.join(octets)

                    dg_value_full = f"{dg_value}/{mask}"

                temp_dict3['bd_schema_name'] = each_yaml_dict['bd_schema']
                temp_dict3['dg_ip'] = dg_value_full
                temp_dict3['bd_name'] = each_yaml_dict['new_bd_name']
                temp_dict3['bd_template_name'] = each_yaml_dict['bd_template']
                temp_dict3['tenant'] = 'common'
                temp_dict3['vrf_schema'] = each_yaml_dict['vrf_schema']
                temp_dict3['vrf_template'] = each_yaml_dict['vrf_template']
                temp_dict3['state'] = each_yaml_dict['state']
                bd_ip_list.append(temp_dict3)

            if "ash-lda" in site_key:
                temp_dict3['site'] = "ash-lwr"
                subnet = each_yaml_dict['ash-lda_bd_subnet']
                if subnet == '#N/A':
                    dg_value_full = ""
                else:
                    ip,mask = subnet.split('/')
                    octets = ip.split('.')
                    octets[-1] = '1'
                    dg_value = '.'.join(octets)
                    dg_value_full = f"{dg_value}/{mask}"

                temp_dict3['bd_schema_name'] = each_yaml_dict['bd_schema']
                temp_dict3['dg_ip'] = dg_value_full
                temp_dict3['bd_name'] = each_yaml_dict['new_bd_name']
                temp_dict3['bd_template_name'] = each_yaml_dict['bd_template']
                temp_dict3['tenant'] = 'common'
                temp_dict3['vrf_schema'] = each_yaml_dict['vrf_schema']
                temp_dict3['vrf_template'] = each_yaml_dict['vrf_template']
                temp_dict3['state'] = each_yaml_dict['state']
                bd_ip_list.append(temp_dict3)


    final_dict['template_to_deploy'] = remove_dups(schema_list)
    final_dict['bds'] = bd_list
    final_dict['bd_ips'] = bd_ip_list

    yaml_out(yaml_file_output,final_dict)
    #pprint.pprint(final_dict)
    y = yaml.dump(final_dict)


def build_ndo_epg_vars_v1(yaml_file_in, yaml_file_output):
    # call yaml module to read in the data
    yaml_list = (read_yaml_in(yaml_file_in))

    # output dictionaries

    schema_vars = {}
    epg_vars = {}
    ap_vars = {}



    final_dict = {}

    # output lists
    schema_list = []
    epg_list = []
    ap_list = []
    template_list = []
    epg_phy_dom_list = []
    epg_vmm_dom_list = []


    for each_yaml_dict in yaml_list:
        # various dictionaries as needed or each line
        temp_dict1 = {}
        temp_dict2 = {}
        temp_dict3 = {}
        temp_dict4 = {}
        temp_dict5 = {}
        temp_dict6 = {}

        temp_dict1['schema_name'] = each_yaml_dict['epg_schema']
        temp_dict1['template_name'] = each_yaml_dict['epg_template']
        temp_dict1['tenant'] = each_yaml_dict['epg_template']
        temp_dict1['state'] = each_yaml_dict['state']
        schema_list.append(temp_dict1)

        temp_dict2['name'] = each_yaml_dict['epg_ap']
        temp_dict2['template_name'] = each_yaml_dict['epg_template']
        temp_dict2['schema_name'] = each_yaml_dict['epg_schema']
        temp_dict2['state'] = each_yaml_dict['state']
        ap_list.append(temp_dict2)
    
        temp_dict3['epg_name'] = each_yaml_dict['epg_name']
        temp_dict3['epg_anp'] = each_yaml_dict['epg_ap']
        temp_dict3['epg_schema'] = each_yaml_dict['epg_schema']
        temp_dict3['epg_template'] = each_yaml_dict['epg_template']
        temp_dict3['epg_desc'] = each_yaml_dict['epg_description']
        temp_dict3['bd'] = each_yaml_dict['epg_bd']
        temp_dict3['bd_schema'] = each_yaml_dict['bd_schema']
        temp_dict3['bd_template'] = each_yaml_dict['bd_template']
        temp_dict3['state'] = each_yaml_dict['state']
        epg_list.append(temp_dict3)

        #print(each_yaml_dict["epg_template"])

        tenant_site = [ten_site.strip() for ten_site in each_yaml_dict["epg_template"].split('-')]
        #print(tenant_site)
        
        qf_pattern = r'^qf\d+$'
        prod_pattern = r'^prd'
        qpa_pattern = r'^qpa'
        lda_pattern = r'^lda'
        
        for site in tenant_site:
            #print(site)
            if re.match(qf_pattern,site):
                
                temp_dict4['site_name'] = 'ash-q0a'
                temp_dict4['template_name'] = each_yaml_dict['epg_template']
                temp_dict4['schema_name'] = each_yaml_dict['epg_schema']
                temp_dict4['state'] = each_yaml_dict['state']
                template_list.append(temp_dict4)

            if re.match(prod_pattern,site):

       
                temp_dict4['site_name'] = 'ash'
                temp_dict4['template_name'] = each_yaml_dict['epg_template']
                temp_dict4['schema_name'] = each_yaml_dict['epg_schema']
                temp_dict4['state'] = each_yaml_dict['state']
                template_list.append(temp_dict4)

                temp_dict5['site_name'] = 'chi'
                temp_dict5['template_name'] = each_yaml_dict['epg_template']
                temp_dict5['schema_name'] = each_yaml_dict['epg_schema']
                temp_dict5['state'] = each_yaml_dict['state']
                template_list.append(temp_dict5)

            if re.match(qpa_pattern,site):

       
                temp_dict4['site_name'] = 'qap-ash'
                temp_dict4['template_name'] = each_yaml_dict['epg_template']
                temp_dict4['schema_name'] = each_yaml_dict['epg_schema']
                temp_dict4['state'] = each_yaml_dict['state']
                template_list.append(temp_dict4)



        domains = [domain.strip() for domain in each_yaml_dict["domain-association"].split(',')]

        if 'physical-nodes' in domains:
            #print(domains)
            temp_dom_ash = {}
            temp_dom_chi = {}

            temp_dom_ash['epg_name'] = each_yaml_dict['epg_name']
            temp_dom_ash['epg_schema'] = each_yaml_dict['epg_schema']
            temp_dom_ash['epg_template'] = each_yaml_dict['epg_template']                        
            temp_dom_ash['anp'] = each_yaml_dict['epg_ap']
            temp_dom_ash['domain'] = 'physical-nodes'
            temp_dom_ash['site'] = 'ash-q0a'
            temp_dom_ash['state'] = each_yaml_dict['state']            
            epg_phy_dom_list.append(temp_dom_ash)

            
            '''
            temp_dom_chi['epg_name'] = each_yaml_dict['epg_name']
            temp_dom_chi['epg_schema'] = each_yaml_dict['epg_schema']
            temp_dom_chi['epg_template'] = each_yaml_dict['epg_template']                        
            temp_dom_chi['anp'] = each_yaml_dict['epg_ap']
            temp_dom_chi['domain'] = 'physical-nodes'
            temp_dom_chi['state'] = each_yaml_dict['state']
            temp_dom_chi['site'] = 'chi'
            epg_phy_dom_list.append(temp_dom_chi)'''
        
        if 'PD-DVS-INFRA-VM' in domains:
            temp_dom_ash = {}
            temp_dom_chi = {}

            temp_dom_ash['epg_name'] = each_yaml_dict['epg_name']
            temp_dom_ash['epg_schema'] = each_yaml_dict['epg_schema']
            temp_dom_ash['epg_template'] = each_yaml_dict['epg_template']                 
            temp_dom_ash['anp'] = each_yaml_dict['epg_ap']
            temp_dom_ash['domain'] = 'PD-DVS-INFRA-VM'
            temp_dom_ash['site'] = 'ash'
            temp_dom_ash['state'] = each_yaml_dict['state']                 
            epg_vmm_dom_list.append(temp_dom_ash)

            temp_dom_chi['epg_name'] = each_yaml_dict['epg_name']
            temp_dom_chi['epg_schema'] = each_yaml_dict['epg_schema']
            temp_dom_chi['epg_template'] = each_yaml_dict['epg_template']                 
            temp_dom_chi['anp'] = each_yaml_dict['epg_ap']
            temp_dom_chi['domain'] = 'PD-DVS-INFRA-VM'
            temp_dom_chi['site'] = 'chi'
            temp_dom_chi['state'] = each_yaml_dict['state']            
            epg_vmm_dom_list.append(temp_dom_chi)

        if 'DVS-ASH-PD-PROD' in domains:
            temp_dom_ash = {}


            temp_dom_ash['epg_name'] = each_yaml_dict['epg_name']
            temp_dom_ash['epg_schema'] = each_yaml_dict['epg_schema']
            temp_dom_ash['epg_template'] = each_yaml_dict['epg_template']                 
            temp_dom_ash['anp'] = each_yaml_dict['epg_ap']
            temp_dom_ash['domain'] = 'DVS-ASH-PD-PROD'
            temp_dom_ash['site'] = 'ash'
            temp_dom_ash['state'] = each_yaml_dict['state']                 
            epg_vmm_dom_list.append(temp_dom_ash)
        
        if 'DVS-CHI-PD-PROD' in domains:
            temp_dom_chi = {}


            temp_dom_chi['epg_name'] = each_yaml_dict['epg_name']
            temp_dom_chi['epg_schema'] = each_yaml_dict['epg_schema']
            temp_dom_chi['epg_template'] = each_yaml_dict['epg_template']                 
            temp_dom_chi['anp'] = each_yaml_dict['epg_ap']
            temp_dom_chi['domain'] = 'DVS-CHI-PD-PROD'
            temp_dom_chi['site'] = 'chi'
            temp_dom_chi['state'] = each_yaml_dict['state']            
            epg_vmm_dom_list.append(temp_dom_chi)

        if 'DVS-ASH-PD-DMZ' in domains:
            temp_dom_ash = {}


            temp_dom_ash['epg_name'] = each_yaml_dict['epg_name']
            temp_dom_ash['epg_schema'] = each_yaml_dict['epg_schema']
            temp_dom_ash['epg_template'] = each_yaml_dict['epg_template']                 
            temp_dom_ash['anp'] = each_yaml_dict['epg_ap']
            temp_dom_ash['domain'] = 'DVS-ASH-PD-DMZ'
            temp_dom_ash['site'] = 'ash'
            temp_dom_ash['state'] = each_yaml_dict['state']                 
            epg_vmm_dom_list.append(temp_dom_ash)
        
        if 'DVS-CHI-PD-DMZ' in domains:
            temp_dom_chi = {}


            temp_dom_chi['epg_name'] = each_yaml_dict['epg_name']
            temp_dom_chi['epg_schema'] = each_yaml_dict['epg_schema']
            temp_dom_chi['epg_template'] = each_yaml_dict['epg_template']                 
            temp_dom_chi['anp'] = each_yaml_dict['epg_ap']
            temp_dom_chi['domain'] = 'DVS-CHI-PD-DMZ'
            temp_dom_chi['site'] = 'chi'
            temp_dom_chi['state'] = each_yaml_dict['state']            
            epg_vmm_dom_list.append(temp_dom_chi)

        if 'DVS-ASH-QPA' in domains:
            temp_dom_ash = {}


            temp_dom_ash['epg_name'] = each_yaml_dict['epg_name']
            temp_dom_ash['epg_schema'] = each_yaml_dict['epg_schema']
            temp_dom_ash['epg_template'] = each_yaml_dict['epg_template']                 
            temp_dom_ash['anp'] = each_yaml_dict['epg_ap']
            temp_dom_ash['domain'] = 'DVS-ASH-QPA'
            temp_dom_ash['site'] = 'qap-ash'
            temp_dom_ash['state'] = each_yaml_dict['state']            
            epg_vmm_dom_list.append(temp_dom_ash)

        if 'DVS-ASH-QFX' in domains:
            temp_dom_ash = {}


            temp_dom_ash['epg_name'] = each_yaml_dict['epg_name']
            temp_dom_ash['epg_schema'] = each_yaml_dict['epg_schema']
            temp_dom_ash['epg_template'] = each_yaml_dict['epg_template']                 
            temp_dom_ash['anp'] = each_yaml_dict['epg_ap']
            temp_dom_ash['domain'] = 'DVS-ASH-QFX'
            temp_dom_ash['site'] = 'ash-q0a'
            temp_dom_ash['state'] = each_yaml_dict['state']            
            epg_vmm_dom_list.append(temp_dom_ash)


        

        final_dict['template_to_deploy'] = remove_dups(schema_list)
        final_dict['anps'] = remove_dups(ap_list)
        final_dict['epgs'] = epg_list
        final_dict['templates'] = remove_dups(template_list)
        final_dict['epg_phys'] = epg_phy_dom_list
        final_dict['epg_vmm'] = epg_vmm_dom_list
    
        yaml_out(yaml_file_output,final_dict)
        #pprint.pprint(final_dict)
        y = yaml.dump(final_dict)


def build_ndo_l3out_vars_v1(yaml_file_in, yaml_file_output):
    # call yaml module to read in the data
    yaml_list = (read_yaml_in(yaml_file_in))

    # output dictionaries

    schema_vars = {}
    bd_ip_vars = {}
    bd_vars = {}



    final_dict = {}

    # output lists
    schema_list = []
    template_list = []
    l3out_list = []
    bd_ip_list = []
    l3out_eepg_policy = []
    l3out_eepg_routing = []
    filter_list = []
    contract_list = []



    for each_yaml_dict in yaml_list:
        # various dictionaries as needed or each line
        temp_dict1 = {}
        temp_dict2 = {}
        temp_dict3 = {}
        temp_dict4 = {}
        temp_dict5 = {}
        temp_dict6 = {}
        temp_dict7 = {}
        temp_dict8 = {}
        temp_dict9 = {}
        

        # start Building the dictionaries for ansible consummption

        temp_dict1['schema_name'] = each_yaml_dict['l3out_schema']
        temp_dict1['template_name'] = each_yaml_dict['l3out_template']
        temp_dict1['tenant'] = 'common'
        temp_dict1['state'] = each_yaml_dict['state']
        schema_list.append(temp_dict1)

        temp_dict2['l3out_name'] = each_yaml_dict['l3out']
        temp_dict2['l3out_template_name'] = each_yaml_dict['l3out_template']
        temp_dict2['l3out_schema_name'] = each_yaml_dict['l3out_schema']
        temp_dict2['vrf_name'] = each_yaml_dict['vrf_name']
        temp_dict2['vrf_template'] = each_yaml_dict['vrf_template']
        temp_dict2['vrf_schema'] = each_yaml_dict['vrf_schema']
        temp_dict2['state'] = each_yaml_dict['state']
        l3out_list.append(temp_dict2)

        l3out_site = [l3_site.strip() for l3_site in each_yaml_dict["l3out_policy_eepg_name"].split('-')]
        
        #print(tenant_site)
        
        qf_pattern = r'^qf\d+$'
        
        for site in l3out_site:
            if re.match(qf_pattern,site):
                temp_dict5['site_name'] = 'ash-q0a'
                temp_dict5['template_name'] = each_yaml_dict['l3out_policy_eepg_template']
                temp_dict5['schema_name'] = each_yaml_dict['l3out_policy_eepg_schema']
                temp_dict5['tenant'] = 'common'
                temp_dict5['state'] = each_yaml_dict['state']
                template_list.append(temp_dict5)

                temp_dict3['l3out_eepg_policy_name'] = each_yaml_dict['l3out_policy_eepg_name']
                temp_dict3['l3out_eepg_policy_schema'] = each_yaml_dict['l3out_policy_eepg_schema']
                temp_dict3['l3out_eepg_policy_template'] = each_yaml_dict['l3out_policy_eepg_template']
                
                temp_dict3['l3out_name'] = each_yaml_dict['l3out']
                temp_dict3['l3out_template_name'] = each_yaml_dict['l3out_template']
                temp_dict3['l3out_schema_name'] = each_yaml_dict['l3out_schema']
                temp_dict3['vrf_name'] = each_yaml_dict['vrf_name']
                temp_dict3['vrf_template'] = each_yaml_dict['vrf_template']
                temp_dict3['vrf_schema'] = each_yaml_dict['vrf_schema']
                temp_dict3['state'] = each_yaml_dict['state']
                l3out_eepg_policy.append(temp_dict3)

                temp_dict4['l3out_eepg_routing_name'] = each_yaml_dict['l3out_routing_eepg_name']
                temp_dict4['l3out_eepg_routing_schema'] = each_yaml_dict['l3out_routing_eepg_schema']
                temp_dict4['l3out_eepg_routing_template'] = each_yaml_dict['l3out_routing_eepg_template']
                temp_dict4['l3out_name'] = each_yaml_dict['l3out']
                temp_dict4['l3out_template_name'] = each_yaml_dict['l3out_template']
                temp_dict4['l3out_schema_name'] = each_yaml_dict['l3out_schema']
                temp_dict4['vrf_name'] = each_yaml_dict['vrf_name']
                temp_dict4['vrf_template'] = each_yaml_dict['vrf_template']
                temp_dict4['vrf_schema'] = each_yaml_dict['vrf_schema']
                temp_dict4['state'] = each_yaml_dict['state']
                l3out_eepg_routing.append(temp_dict4)


                temp_dict5['schema_name'] = each_yaml_dict['l3out_policy_eepg_schema']
                temp_dict5['template_name'] = each_yaml_dict['l3out_policy_eepg_template']
                temp_dict5['tenant'] = 'common'
                temp_dict5['state'] = each_yaml_dict['state']
                schema_list.append(temp_dict5)






                temp_dict6['schema_name'] = (each_yaml_dict['env'] + "-policy")
                temp_dict6['template_name'] = (each_yaml_dict['env'] + "-common-policy")
                temp_dict6['l3out_eepg_policy_filter_name'] = (each_yaml_dict['env'] + "-ip-any")
                temp_dict6['state'] = each_yaml_dict['state']
                filter_list.append(temp_dict6)

                contract_name = each_yaml_dict['l3out_policy_eepg_name']
                contract_split = contract_name[:-4]
                
                #print(contract_split +"p-ctr")

                temp_dict8['schema_name'] = (each_yaml_dict['env'] + "-policy")
                temp_dict8['template_name'] = (each_yaml_dict['env'] + "-common-policy")
                temp_dict8['l3out_eepg_policy_contract_name'] = contract_split +"p-ctr"
                temp_dict8['filter'] = (each_yaml_dict['env'] + "-ip-any")
                temp_dict8['state'] = each_yaml_dict['state']
                contract_list.append(temp_dict8)

                temp_dict7['schema_name'] = (each_yaml_dict['env'] + "-policy")
                temp_dict7['template_name'] = (each_yaml_dict['env'] + "-common-policy")
                temp_dict7['tenant'] = 'common'
                temp_dict7['state'] = each_yaml_dict['state']
                schema_list.append(temp_dict7)

                temp_dict8['site_name'] = 'ash-q0a'
                temp_dict8['schema_name'] = (each_yaml_dict['env'] + "-policy")
                temp_dict8['template_name'] = (each_yaml_dict['env'] + "-common-policy")
                temp_dict8['tenant'] = 'common'
                temp_dict8['state'] = each_yaml_dict['state']
                template_list.append(temp_dict8)



    final_dict['template_to_deploy'] = remove_dups(schema_list)
    final_dict['templates'] = remove_dups(template_list)
    final_dict['l3outs'] = remove_dups(l3out_list)
    final_dict['l3out_eepg_policy'] = remove_dups(l3out_eepg_policy)
    final_dict['l3out_eepg_routing'] = remove_dups(l3out_eepg_routing)
    final_dict['filter_list'] = remove_dups(filter_list)
    final_dict['contract_list'] = remove_dups(contract_list)
    #final_dict['bd_ips'] = bd_ip_list

    yaml_out(yaml_file_output,final_dict)
    #pprint.pprint(final_dict)
    y = yaml.dump(final_dict)


def build_mso_contract_vars_v1(yaml_file_in, yaml_file_output):
    epg_contracts = {}
    eepg_contracts = {}
    schema_deploy = []
    
    yaml_list = (read_yaml_in(yaml_file_in))
    temp_list_eepg = []
    temp_list_vzany = []
    temp_list = []
    final_dict = {}
    new_list = []
    for each_dict in yaml_list:
        if "EEPG" in (each_dict['epg_app profile'] ):
            temp_dict_eepg = {}
            temp_dict_eepg_schema = {}
            #print(each_dict)
            # get ACI switch name to set ifProf
            temp_dict_eepg['contract_direction'] =(each_dict['contract_direction'])
            temp_dict_eepg['contract_schema'] =(each_dict['contract_schema'])
            temp_dict_eepg['contract_description'] =(each_dict['contract_description'])
            temp_dict_eepg['contract_template'] =(each_dict['contract_template'])
            temp_dict_eepg['epg_app_profile'] =(each_dict['epg_app profile'])
            temp_dict_eepg['epg_schema'] =(each_dict['epg_schema'])
            temp_dict_eepg_schema['epg_schema'] =(each_dict['epg_schema'])
            temp_dict_eepg['epg_tenant_template'] =(each_dict['epg_tenant_template'])
            temp_dict_eepg_schema['epg_tenant_template'] =(each_dict['epg_tenant_template'])
            temp_dict_eepg['contract'] =(each_dict['contract'])
            temp_dict_eepg['src_epg'] =(each_dict['src epg'])
            temp_dict_eepg['state'] = (each_dict['state'])
            temp_list_eepg.append(temp_dict_eepg )
            schema_deploy.append(temp_dict_eepg_schema )
        if ("yes" in (each_dict['vzany']) and ("qpa-n" in each_dict['src epg']) ):
            temp_dict_vzany = {}
            temp_dict_vzany_schema = {}
            temp_dict_vzany['contract'] =(each_dict['contract'])
            temp_dict_vzany['vrf'] ='qpa-int'
            temp_dict_vzany['vzany_schema'] ='qpa-routing'
            temp_dict_vzany['vzany_template'] ='qpa-common-int-routing'
            temp_dict_vzany['contract_schema'] =(each_dict['contract_schema'])
            temp_dict_vzany['contract_template'] =(each_dict['contract_template'])
            temp_dict_vzany['state'] = (each_dict['state'])
            temp_dict_vzany_schema['epg_schema'] = 'qpa-routing'
            temp_dict_vzany_schema['epg_tenant_template'] = 'qpa-common-int-routing'
            schema_deploy.append(temp_dict_vzany_schema)
            temp_list_vzany.append(temp_dict_vzany) 

        if ("yes" in (each_dict['vzany']) and ("qpa-dmz" in each_dict['src epg']) ):
            temp_dict_vzany = {}
            temp_dict_vzany['contract'] =(each_dict['contract'])
            temp_dict_vzany['vrf'] ='qpa-dmz'
            temp_dict_vzany['vzany_schema'] ='qpa-routing'
            temp_dict_vzany['vzany_template'] ='qpa-common-dmz-routing'
            temp_dict_vzany['contract_schema'] =(each_dict['contract_schema'])
            temp_dict_vzany['contract_template'] =(each_dict['contract_template'])
            temp_dict_vzany['state'] = (each_dict['state'])
            temp_dict_vzany_schema['epg_schema'] = 'qpa-routing'
            temp_dict_vzany_schema['epg_tenant_template'] = 'qpa-common-dmz-routing'
            schema_deploy.append(temp_dict_vzany_schema)
            temp_list_vzany.append(temp_dict_vzany) 

        if ("yes" in (each_dict['vzany']) and ("prd-n" in each_dict['src epg']) ):
            temp_dict_vzany = {}
            temp_dict_vzany_schema = {}
            temp_dict_vzany['contract'] =(each_dict['contract'])
            temp_dict_vzany['vrf'] ='bgc-prod'
            temp_dict_vzany['vzany_schema'] ='blue-green-common-routing'
            temp_dict_vzany['vzany_template'] ='common-routing'
            temp_dict_vzany['contract_schema'] =(each_dict['contract_schema'])
            temp_dict_vzany['contract_template'] =(each_dict['contract_template'])
            temp_dict_vzany['state'] = (each_dict['state'])
            temp_dict_vzany_schema['epg_schema'] = 'blue-green-common-routing'
            temp_dict_vzany_schema['epg_tenant_template'] = 'common-routing'
            schema_deploy.append(temp_dict_vzany_schema)
            temp_list_vzany.append(temp_dict_vzany) 

        if ("yes" in (each_dict['vzany']) and ("prd-dmz" in each_dict['src epg']) ):
            temp_dict_vzany = {}
            temp_dict_vzany['contract'] =(each_dict['contract'])
            temp_dict_vzany['vrf'] ='dmz-prod'
            temp_dict_vzany['vzany_schema'] ='blue-green-common-routing'
            temp_dict_vzany['vzany_template'] ='dmz-routing'
            temp_dict_vzany['contract_schema'] =(each_dict['contract_schema'])
            temp_dict_vzany['contract_template'] =(each_dict['contract_template'])
            temp_dict_vzany['state'] = (each_dict['state'])
            temp_dict_vzany_schema['epg_schema'] = 'blue-green-common-routing'
            temp_dict_vzany_schema['epg_tenant_template'] = 'dmz-routing'
            schema_deploy.append(temp_dict_vzany_schema)
            temp_list_vzany.append(temp_dict_vzany) 

        if ("yes" in (each_dict['vzany']) and ("qf0-n" in each_dict['src epg']) ):
            temp_dict_vzany = {}
            temp_dict_vzany_schema = {}
            temp_dict_vzany['contract'] =(each_dict['contract'])
            temp_dict_vzany['vrf'] ='qf0-int'
            temp_dict_vzany['vzany_schema'] ='qf0-routing'
            temp_dict_vzany['vzany_template'] ='qf0-common-int-routing'
            temp_dict_vzany['contract_schema'] =(each_dict['contract_schema'])
            temp_dict_vzany['contract_template'] =(each_dict['contract_template'])
            temp_dict_vzany['state'] = (each_dict['state'])
            temp_dict_vzany_schema['epg_schema'] = 'qf0-routing'
            temp_dict_vzany_schema['epg_tenant_template'] = 'qf0-common-int-routing'
            schema_deploy.append(temp_dict_vzany_schema)
            temp_list_vzany.append(temp_dict_vzany) 

        if ("yes" in (each_dict['vzany']) and ("qf0-dmz" in each_dict['src epg']) ):
            temp_dict_vzany = {}
            temp_dict_vzany['contract'] =(each_dict['contract'])
            temp_dict_vzany['vrf'] ='qf0-dmz'
            temp_dict_vzany['vzany_schema'] ='qf0-routing'
            temp_dict_vzany['vzany_template'] ='qf0-common-dmz-routing'
            temp_dict_vzany['contract_schema'] =(each_dict['contract_schema'])
            temp_dict_vzany['contract_template'] =(each_dict['contract_template'])
            temp_dict_vzany['state'] = (each_dict['state'])
            temp_dict_vzany_schema['epg_schema'] = 'qf0-routing'
            temp_dict_vzany_schema['epg_tenant_template'] = 'qf0-common-dmz-routing'
            schema_deploy.append(temp_dict_vzany_schema)
            temp_list_vzany.append(temp_dict_vzany) 

        if ("yes" in (each_dict['vzany']) and ("qf1-n" in each_dict['src epg']) ):
            temp_dict_vzany = {}
            temp_dict_vzany_schema = {}
            temp_dict_vzany['contract'] =(each_dict['contract'])
            temp_dict_vzany['vrf'] ='qf1-int'
            temp_dict_vzany['vzany_schema'] ='qf1-routing'
            temp_dict_vzany['vzany_template'] ='qf1-common-int-routing'
            temp_dict_vzany['contract_schema'] =(each_dict['contract_schema'])
            temp_dict_vzany['contract_template'] =(each_dict['contract_template'])
            temp_dict_vzany['state'] = (each_dict['state'])
            temp_dict_vzany_schema['epg_schema'] = 'qf1-routing'
            temp_dict_vzany_schema['epg_tenant_template'] = 'qf1-common-int-routing'
            schema_deploy.append(temp_dict_vzany_schema)
            temp_list_vzany.append(temp_dict_vzany) 

        if ("yes" in (each_dict['vzany']) and ("qf1-dmz" in each_dict['src epg']) ):
            temp_dict_vzany = {}
            temp_dict_vzany['contract'] =(each_dict['contract'])
            temp_dict_vzany['vrf'] ='qf1-dmz'
            temp_dict_vzany['vzany_schema'] ='qf1-routing'
            temp_dict_vzany['vzany_template'] ='qf1-common-dmz-routing'
            temp_dict_vzany['contract_schema'] =(each_dict['contract_schema'])
            temp_dict_vzany['contract_template'] =(each_dict['contract_template'])
            temp_dict_vzany['state'] = (each_dict['state'])
            temp_dict_vzany_schema['epg_schema'] = 'qf1-routing'
            temp_dict_vzany_schema['epg_tenant_template'] = 'qf1-common-dmz-routing'
            schema_deploy.append(temp_dict_vzany_schema)
            temp_list_vzany.append(temp_dict_vzany) 

        if ("yes" in (each_dict['vzany']) and ("qf2-n" in each_dict['src epg']) ):
            temp_dict_vzany = {}
            temp_dict_vzany_schema = {}
            temp_dict_vzany['contract'] =(each_dict['contract'])
            temp_dict_vzany['vrf'] ='qf2-int'
            temp_dict_vzany['vzany_schema'] ='qf2-routing'
            temp_dict_vzany['vzany_template'] ='qf2-common-int-routing'
            temp_dict_vzany['contract_schema'] =(each_dict['contract_schema'])
            temp_dict_vzany['contract_template'] =(each_dict['contract_template'])
            temp_dict_vzany['state'] = (each_dict['state'])
            temp_dict_vzany_schema['epg_schema'] = 'qf2-routing'
            temp_dict_vzany_schema['epg_tenant_template'] = 'qf2-common-int-routing'
            schema_deploy.append(temp_dict_vzany_schema)
            temp_list_vzany.append(temp_dict_vzany) 

        if ("yes" in (each_dict['vzany']) and ("qf2-dmz" in each_dict['src epg']) ):
            temp_dict_vzany = {}
            temp_dict_vzany['contract'] =(each_dict['contract'])
            temp_dict_vzany['vrf'] ='qf2-dmz'
            temp_dict_vzany['vzany_schema'] ='qf2-routing'
            temp_dict_vzany['vzany_template'] ='qf2-common-dmz-routing'
            temp_dict_vzany['contract_schema'] =(each_dict['contract_schema'])
            temp_dict_vzany['contract_template'] =(each_dict['contract_template'])
            temp_dict_vzany['state'] = (each_dict['state'])
            temp_dict_vzany_schema['epg_schema'] = 'qf2-routing'
            temp_dict_vzany_schema['epg_tenant_template'] = 'qf2-common-dmz-routing'
            schema_deploy.append(temp_dict_vzany_schema)
            temp_list_vzany.append(temp_dict_vzany) 

        if ("yes" in (each_dict['vzany']) and ("qf3-n" in each_dict['src epg']) ):
            temp_dict_vzany = {}
            temp_dict_vzany_schema = {}
            temp_dict_vzany['contract'] =(each_dict['contract'])
            temp_dict_vzany['vrf'] ='qf3-int'
            temp_dict_vzany['vzany_schema'] ='qf3-routing'
            temp_dict_vzany['vzany_template'] ='qf3-common-int-routing'
            temp_dict_vzany['contract_schema'] =(each_dict['contract_schema'])
            temp_dict_vzany['contract_template'] =(each_dict['contract_template'])
            temp_dict_vzany['state'] = (each_dict['state'])
            temp_dict_vzany_schema['epg_schema'] = 'qf3-routing'
            temp_dict_vzany_schema['epg_tenant_template'] = 'qf3-common-int-routing'
            schema_deploy.append(temp_dict_vzany_schema)
            temp_list_vzany.append(temp_dict_vzany) 

        if ("yes" in (each_dict['vzany']) and ("qf3-dmz" in each_dict['src epg']) ):
            temp_dict_vzany = {}
            temp_dict_vzany['contract'] =(each_dict['contract'])
            temp_dict_vzany['vrf'] ='qf3-dmz'
            temp_dict_vzany['vzany_schema'] ='qf3-routing'
            temp_dict_vzany['vzany_template'] ='qf3-common-dmz-routing'
            temp_dict_vzany['contract_schema'] =(each_dict['contract_schema'])
            temp_dict_vzany['contract_template'] =(each_dict['contract_template'])
            temp_dict_vzany['state'] = (each_dict['state'])
            temp_dict_vzany_schema['epg_schema'] = 'qf3-routing'
            temp_dict_vzany_schema['epg_tenant_template'] = 'qf3-common-dmz-routing'
            schema_deploy.append(temp_dict_vzany_schema)
            temp_list_vzany.append(temp_dict_vzany) 
        else:
            temp_dict = {}
            temp_dict_schema = {}
            #print(each_dict)
            # get ACI switch name to set ifProf
            temp_dict['contract_direction'] =(each_dict['contract_direction'])
            temp_dict['contract_schema'] =(each_dict['contract_schema'])
            temp_dict['contract_description'] =(each_dict['contract_description'])
            temp_dict['contract_template'] =(each_dict['contract_template'])
            temp_dict['epg_app_profile'] =(each_dict['epg_app profile'])
            temp_dict['filter_schema'] =(each_dict['filter_schema'])
            temp_dict['filter_template'] =(each_dict['filter_template'])
            temp_dict['filter'] =(each_dict['filter'])
            temp_dict['epg_schema'] =(each_dict['epg_schema'])
            temp_dict_schema['epg_schema'] =(each_dict['epg_schema'])
            temp_dict['epg_tenant_template'] =(each_dict['epg_tenant_template'])
            temp_dict_schema['epg_tenant_template'] =(each_dict['epg_tenant_template'])
            temp_dict['contract'] =(each_dict['contract'])
            temp_dict['src_epg'] =(each_dict['src epg'])
            temp_dict['state'] = (each_dict['state'])
            temp_list.append(temp_dict)
            schema_deploy.append(temp_dict_schema)
    
    seen = set()
    final_list_of_schema = []
    for d in schema_deploy:
        t = tuple(d.items())
        if t not in seen:
            seen.add(t)
            final_list_of_schema.append(d) 



            #print((temp_dict.keys()))
        #print(temp_list)
    final_dict['epg_contracts'] = temp_list
    final_dict['eepg_contracts'] = temp_list_eepg
    final_dict['templates_to_deploy'] = final_list_of_schema
    final_dict['vzany'] = temp_list_vzany
    #print(epg_contracts)


    #pprint.pprint(final_dict)
    yaml_out(yaml_file_output, final_dict)

    y = yaml.dump(final_dict)
    #print(y)

def build_ndo_bd_vars_v2(yaml_file_in, yaml_file_output):    # call yaml module to read in the data
    yaml_list = (read_yaml_in(yaml_file_in))

    # output dictionaries

    schema_vars = {}
    bd_ip_vars = {}
    bd_vars = {}



    final_dict = {}

    # output lists
    schema_list = []
    bd_list = []
    bd_ip_list = []


    for each_yaml_dict in yaml_list:
        # various dictionaries as needed or each line
        temp_dict1 = {}
        temp_dict2 = {}
        

        # start Building the dictionaries for ansible consummption

        temp_dict1['schema_name'] = each_yaml_dict['bd_schema']
        temp_dict1['template_name'] = each_yaml_dict['bd_template']
        temp_dict1['tenant'] = 'common'
        temp_dict1['state'] = 'present'
        schema_list.append(temp_dict1)

        temp_dict2['bd_schema_name'] = each_yaml_dict['bd_schema']
        temp_dict2['bd_template_name'] = each_yaml_dict['bd_template']
        temp_dict2['bd_name'] = each_yaml_dict['new_bd_name']
        temp_dict2['layer2_stretch'] = each_yaml_dict['layer2_stretch']
        temp_dict2['state'] = each_yaml_dict['state']
        temp_dict2['vrf_name'] = each_yaml_dict['vrf_name']
        temp_dict2['vrf_schema'] = each_yaml_dict['vrf_schema']
        temp_dict2['vrf_template'] = each_yaml_dict['vrf_template']
        temp_dict2['tenant'] = 'common'
   
        bd_list.append(temp_dict2)        


        for site_key in each_yaml_dict.keys():
            temp_dict3 = {}
            if "ASH" in site_key:
                temp_dict3['site'] = "ash"
                subnet = each_yaml_dict['ASH BD Subnet']

                ip,mask = subnet.split('/')
                octets = ip.split('.')
                octets[-1] = '1'
                dg_value = '.'.join(octets)

                dg_value_full = f"{dg_value}/{mask}"

                temp_dict3['bd_schema_name'] = each_yaml_dict['bd_schema']
                temp_dict3['dg_ip'] = dg_value_full
                temp_dict3['bd_name'] = each_yaml_dict['new_bd_name']
                temp_dict3['bd_template_name'] = each_yaml_dict['bd_template']
                temp_dict3['state'] = each_yaml_dict['state']
                bd_ip_list.append(temp_dict3)


            if "CHI" in site_key:
                temp_dict3['site'] = "chi"
                subnet = each_yaml_dict['CHI BD Subnet']

                ip,mask = subnet.split('/')
                octets = ip.split('.')
                octets[-1] = '1'
                dg_value = '.'.join(octets)

                dg_value_full = f"{dg_value}/{mask}"

                temp_dict3['bd_schema_name'] = each_yaml_dict['bd_schema']
                temp_dict3['dg_ip'] = dg_value_full
                temp_dict3['bd_name'] = each_yaml_dict['new_bd_name']
                temp_dict3['bd_template_name'] = each_yaml_dict['bd_template']
                temp_dict3['state'] = each_yaml_dict['state']
                bd_ip_list.append(temp_dict3)
            if "QPA-A" in site_key:
                temp_dict3['site'] = "qap-ash"
                subnet = each_yaml_dict['QPA-A BD Subnet']

                ip,mask = subnet.split('/')
                octets = ip.split('.')
                octets[-1] = '1'
                dg_value = '.'.join(octets)

                dg_value_full = f"{dg_value}/{mask}"

                temp_dict3['bd_schema_name'] = each_yaml_dict['bd_schema']
                temp_dict3['dg_ip'] = dg_value_full
                temp_dict3['bd_name'] = each_yaml_dict['new_bd_name']
                temp_dict3['bd_template_name'] = each_yaml_dict['bd_template']
                temp_dict3['tenant'] = each_yaml_dict['tenant']
                temp_dict3['vrf_schema'] = each_yaml_dict['vrf_schema']
                temp_dict3['vrf_template'] = each_yaml_dict['vrf_template']
                temp_dict3['state'] = each_yaml_dict['state']
                bd_ip_list.append(temp_dict3)
            if "ash-q0a" in site_key:
                temp_dict3['site'] = "ash-q0a"
                subnet = each_yaml_dict['ash-q0a BD Subnet']
                if subnet == '#N/A':
                    dg_value_full = ""
                else:
                    ip,mask = subnet.split('/')
                    octets = ip.split('.')
                    octets[-1] = '1'
                    dg_value = '.'.join(octets)

                    dg_value_full = f"{dg_value}/{mask}"

                temp_dict3['bd_schema_name'] = each_yaml_dict['bd_schema']
                temp_dict3['dg_ip'] = dg_value_full
                temp_dict3['bd_name'] = each_yaml_dict['new_bd_name']
                temp_dict3['bd_template_name'] = each_yaml_dict['bd_template']
                temp_dict3['tenant'] = 'common'
                temp_dict3['vrf_schema'] = each_yaml_dict['vrf_schema']
                temp_dict3['vrf_template'] = each_yaml_dict['vrf_template']
                temp_dict3['state'] = each_yaml_dict['state']
                bd_ip_list.append(temp_dict3)

            if "ash-lda" in site_key:
                temp_dict3['site'] = "ash-lwr"
                subnet = each_yaml_dict['ash-lda_bd_subnet']
                if subnet == '#N/A':
                    dg_value_full = ""
                else:
                    ip,mask = subnet.split('/')
                    octets = ip.split('.')
                    octets[-1] = '1'
                    dg_value = '.'.join(octets)
                    dg_value_full = f"{dg_value}/{mask}"

                temp_dict3['bd_schema_name'] = each_yaml_dict['bd_schema']
                temp_dict3['dg_ip'] = dg_value_full
                temp_dict3['bd_name'] = each_yaml_dict['new_bd_name']
                temp_dict3['bd_template_name'] = each_yaml_dict['bd_template']
                temp_dict3['tenant'] = 'common'
                temp_dict3['vrf_schema'] = each_yaml_dict['vrf_schema']
                temp_dict3['vrf_template'] = each_yaml_dict['vrf_template']
                temp_dict3['state'] = each_yaml_dict['state']
                bd_ip_list.append(temp_dict3)


    final_dict['template_to_deploy'] = remove_dups(schema_list)
    final_dict['bds'] = bd_list
    final_dict['bd_ips'] = bd_ip_list

    yaml_out(yaml_file_output,final_dict)
    #pprint.pprint(final_dict)
    y = yaml.dump(final_dict)

def build_ndo_l3out_vars_v2(yaml_file_in, yaml_file_output):
    # call yaml module to read in the data
    yaml_list = (read_yaml_in(yaml_file_in))

    # output dictionaries

    schema_vars = {}
    bd_ip_vars = {}
    bd_vars = {}



    final_dict = {}

    # output lists
    site_list  = []
    schema_list = []
    template_list = []
    l3out_list = []
    bd_ip_list = []
    l3out_policy_eepg_list = []
    l3out_routing_eepg_list = []
    filter_list = []
    contract_list = []


    for each_yaml_dict in yaml_list:
        # various dictionaries as needed or each line
        schema_dict = {}
        l3out_dict = {}
        l3out_policy_eepg_dict = {}
        l3out_routing_eepg_dict = {}
        template_dict = {}
        filter_dict = {}
        schema_dict = {}
        contract_dict = {}
        temp_dict9 = {}

        

        # start Building the dictionaries for ansible consummption

        schema_dict['schema_name'] = each_yaml_dict['l3out_schema']
        schema_dict['template_name'] = each_yaml_dict['l3out_template']
        schema_dict['tenant'] = 'common'
        schema_dict['state'] = each_yaml_dict['state']
        schema_list.append(schema_dict)

        l3out_dict['l3out_name'] = each_yaml_dict['l3out']
        l3out_dict['l3out_template_name'] = each_yaml_dict['l3out_template']
        l3out_dict['l3out_schema_name'] = each_yaml_dict['l3out_schema']
        l3out_dict['vrf_name'] = each_yaml_dict['vrf_name']
        l3out_dict['vrf_template'] = each_yaml_dict['vrf_template']
        l3out_dict['vrf_schema'] = each_yaml_dict['vrf_schema']
        l3out_dict['state'] = each_yaml_dict['state']
        l3out_list.append(l3out_dict)


        
        #print(tenant_site)
        
        qf_pattern = r'^qf\d+$'
        #enironment to site translation. Each key is list of sites to be looped through
        env_site_dict = {'lda':['ash-lwr'],
                         'qf0':['ash-q0a'],
                         'qf1':['ash-q0a'],
                         'qf2':['ash-q0a'],
                         'qf3':['ash-q0a'],
                         'qpa':['qpa-ash'],
                        }

        #l3out_site = [l3_site.strip() for l3_site in each_yaml_dict["l3out_policy_eepg_name"].split('-')]

        l3out_sites = env_site_dict[each_yaml_dict['env']]
        
        for site in l3out_sites:
            template_dict['site_name'] = env_site_dict[each_yaml_dict['env']]
            template_dict['template_name'] = each_yaml_dict['l3out_policy_eepg_template']
            template_dict['schema_name'] = each_yaml_dict['l3out_policy_eepg_schema']
            template_dict['tenant'] = 'common'
            template_dict['state'] = each_yaml_dict['state']
            template_list.append(template_dict)

            l3out_policy_eepg_dict['l3out_eepg_policy_name'] = each_yaml_dict['l3out_policy_eepg_name']
            l3out_policy_eepg_dict['l3out_eepg_policy_schema'] = each_yaml_dict['l3out_policy_eepg_schema']
            l3out_policy_eepg_dict['l3out_eepg_policy_template'] = each_yaml_dict['l3out_policy_eepg_template']
            
            l3out_dict['l3out_name'] = each_yaml_dict['l3out']
            l3out_dict['l3out_template_name'] = each_yaml_dict['l3out_template']
            l3out_dict['l3out_schema_name'] = each_yaml_dict['l3out_schema']
            l3out_dict['vrf_name'] = each_yaml_dict['vrf_name']
            l3out_dict['vrf_template'] = each_yaml_dict['vrf_template']
            l3out_dict['vrf_schema'] = each_yaml_dict['vrf_schema']
            l3out_dict['state'] = each_yaml_dict['state']
            l3out_list.append(l3out_dict)

            l3out_routing_eepg_dict['l3out_eepg_routing_name'] = each_yaml_dict['l3out_routing_eepg_name']
            l3out_routing_eepg_dict['l3out_eepg_routing_schema'] = each_yaml_dict['l3out_routing_eepg_schema']
            l3out_routing_eepg_dict['l3out_eepg_routing_template'] = each_yaml_dict['l3out_routing_eepg_template']
            l3out_routing_eepg_dict['l3out_name'] = each_yaml_dict['l3out']
            l3out_routing_eepg_dict['l3out_template_name'] = each_yaml_dict['l3out_template']
            l3out_routing_eepg_dict['l3out_schema_name'] = each_yaml_dict['l3out_schema']
            l3out_routing_eepg_dict['vrf_name'] = each_yaml_dict['vrf_name']
            l3out_routing_eepg_dict['vrf_template'] = each_yaml_dict['vrf_template']
            l3out_routing_eepg_dict['vrf_schema'] = each_yaml_dict['vrf_schema']
            l3out_routing_eepg_dict['state'] = each_yaml_dict['state']
            l3out_routing_eepg_list.append(l3out_routing_eepg_dict)


            template_dict['schema_name'] = each_yaml_dict['l3out_policy_eepg_schema']
            template_dict['template_name'] = each_yaml_dict['l3out_policy_eepg_template']
            template_dict['tenant'] = 'common'
            template_dict['state'] = each_yaml_dict['state']
            schema_list.append(template_dict)






            filter_dict['schema_name'] = (each_yaml_dict['env'] + "-policy")
            filter_dict['template_name'] = (each_yaml_dict['env'] + "-common-policy")
            filter_dict['l3out_eepg_policy_filter_name'] = (each_yaml_dict['env'] + "-ip-any")
            filter_dict['state'] = each_yaml_dict['state']
            filter_list.append(filter_dict)

            contract_name = each_yaml_dict['l3out_policy_eepg_name']
            contract_split = contract_name[:-4]
            
            #print(contract_split +"p-ctr")

            contract_dict['schema_name'] = (each_yaml_dict['env'] + "-policy")
            contract_dict['template_name'] = (each_yaml_dict['env'] + "-common-policy")
            contract_dict['l3out_eepg_policy_contract_name'] = contract_split +"p-ctr"
            contract_dict['filter'] = (each_yaml_dict['env'] + "-ip-any")
            contract_dict['state'] = each_yaml_dict['state']
            contract_list.append(contract_dict)

            schema_dict['schema_name'] = (each_yaml_dict['env'] + "-policy")
            schema_dict['template_name'] = (each_yaml_dict['env'] + "-common-policy")
            schema_dict['tenant'] = 'common'
            schema_dict['state'] = each_yaml_dict['state']
            schema_list.append(schema_dict)

            contract_dict['site_name'] = each_yaml_dict['env']
            contract_dict['schema_name'] = (each_yaml_dict['env'] + "-policy")
            contract_dict['template_name'] = (each_yaml_dict['env'] + "-common-policy")
            contract_dict['tenant'] = 'common'
            contract_dict['state'] = each_yaml_dict['state']
            template_list.append(contract_dict)



    final_dict['template_to_deploy'] = remove_dups(schema_list)
    final_dict['templates'] = remove_dups(template_list)
    final_dict['l3outs'] = remove_dups(l3out_list)
    final_dict['l3out_eepg_policy'] = remove_dups(l3out_policy_eepg_list)
    final_dict['l3out_eepg_routing'] = remove_dups(l3out_routing_eepg_list)
    final_dict['filter_list'] = remove_dups(filter_list)
    final_dict['contract_list'] = remove_dups(contract_list)
    #final_dict['bd_ips'] = bd_ip_list

    yaml_out(yaml_file_output,final_dict)
    #pprint.pprint(final_dict)
    y = yaml.dump(final_dict)