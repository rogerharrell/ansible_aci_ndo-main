from data_tools import excel_to_dict, translate_nested_dict, yaml_out

'''
The below Block of code runs to convert the EPG SoT to yaml data.
'''
#TODO: If we care to reference the box files, we can add logic to read file directly from Box.

translation_dict = {
    'Environment': 'environment',
    'EPG name': 'epg_name',
    'EPG AP': 'epg_ap',
    'EPG schema': 'epg_schema',
    'EPG template': 'epg_template',
    'EPG description': 'epg_description',
    'EPG BD': 'bd_name',
    'BD schema': 'bd_schema',
    'BD template': 'bd_template',
    'VlanID (If physical)': 'encap_id',
    'Prod': 'prd',
    'QPA': 'qpa',
    'ASH QF0 (Q0A)': 'q0a',
    'ASH QF1 (Q1A)': 'q1a',
    'ASH QF2 (Q2A)': 'q2a',
    'ASH QF3 (Q3A)': 'q3a',
}

# Read the Excel file and convert it to a dictionary
sot_list = excel_to_dict('datasets/All_EPG_List - Single Source of Truth.xlsx')

# Translate the nested dictionary using the translation dictionary
result=translate_nested_dict(sot_list, translation_dict)

# Output the result to a YAML file
yaml_out('datasets/epg-SoT-from-Box.yaml',result)
print(f"EPG SoT data has been translated and saved to datasets/epg-SoT-from-Box.yaml")



