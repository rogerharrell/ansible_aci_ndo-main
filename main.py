import os
from openpyxl import load_workbook
import datasets.sync_datasets as sync_datasets
from yamlModules.yaml_modules import yaml_out
from yamlModules.yaml_modules import *


"""

WIP Becarful!

You've been warned


"""



sot_file_path = 'datasets/edc-sot.xlsx'

def build_yaml_data_sot(excel_file):
    if not os.path.exists(excel_file):
        print(f"Error: Excel file not found at {excel_file}")
        return

    try:
        workbook = load_workbook(filename=excel_file, read_only=True)
        print(f"Successfully loaded Excel file with sheets: {workbook.sheetnames}")
        # Process each sheet in the workbook
        final_dict = {}
        final_dict['fabric'] = []
        final_list =[]
        for sheet_name in workbook.sheetnames:
            print(f"Processing sheet: {sheet_name}")
            try:
                output_file = f"datasets/temp_yaml/{'SoT-' + sheet_name}.yaml"
                print(output_file)
                final_dict['fabric'].extend (sync_datasets.sync_excel_data_to_yaml(excel_file, output_file,sheet_name))
                print(f"Successfully processed sheet: {sheet_name}")


            except Exception as e:
                print(f"Error processing sheet {sheet_name}: {str(e)}")

        print("All sheets processed.")
        print(final_dict)
        dump_dict_to_yaml(final_dict, 'datasets/SoT/fabric_vars.yaml')
        reformat_yaml_generic('datasets/SoT/fabric_vars.yaml','datasets/SoT/fabric_vars.yaml')
    except Exception as e:
        print(f"Error opening Excel file: {str(e)}")


if __name__ == "__main__":


    input("Why are you here? Hit enter to see a of what can be accomplished and validate you are a meat robot. :) ")

    print(
        '\n \n \n 1. Sync SoT Excel Document \n 2.  \n 3.  \n 4.  \n 5. \n 6. ')

    task_list = int(input('Please choose and option from the list above(valid input is 1-6 numeric: '))

    # site_list = (run_site_list(data_set_site_hardware))
    # See PyCharm help at https://www.jetbrains.com/help/pycharm/

    if task_list == 1:
        build_yaml_data_sot(sot_file_path)