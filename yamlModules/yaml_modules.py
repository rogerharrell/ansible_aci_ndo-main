import yaml


def yaml_out(yFile,dict_in):
    yaml.Dumper.ignore_aliases = lambda *args: True
    with open( yFile,'w' ) as file:
        document = yaml.dump(dict_in, file)
        #pprint.pprint((controllers))
        return ()

def read_yaml_in(yFile):
    import yaml
    import pprint

    with open( yFile ) as file:
        yaml_results = yaml.load(file, Loader=yaml.FullLoader)
        #pprint.pprint((controllers))
        return (yaml_results)

def dump_dict_to_yaml(data: dict, file_path: str):
    """
    Dumps a dictionary to a YAML file with proper formatting, including nested lists.

    :param data: Dictionary to write to the file
    :param file_path: Path to the output YAML file
    """
    with open(file_path, 'w') as f:
        yaml.dump(data, f, sort_keys=False, default_flow_style=False, indent=2)


def reformat_yaml_generic(input_yaml_path: str, output_yaml_path: str):
    """
    Reads a YAML file, converts any comma-separated string values into lists (recursively),
    and writes a clean, formatted YAML to the output file.
    
    :param input_yaml_path: Path to the original YAML file
    :param output_yaml_path: Path to write the reformatted YAML
    """

    def normalize_values(obj):
        """Recursively normalize values: convert comma-separated strings into lists."""
        if isinstance(obj, dict):
            return {k: normalize_values(v) for k, v in obj.items()}
        elif isinstance(obj, list):
            return [normalize_values(item) for item in obj]
        elif isinstance(obj, str) and ',' in obj:
            return [part.strip() for part in obj.split(',')]
        else:
            return obj

    with open(input_yaml_path, 'r') as f:
        data = yaml.safe_load(f)

    formatted_data = normalize_values(data)

    with open(output_yaml_path, 'w') as f:
        yaml.dump(formatted_data, f, sort_keys=False, default_flow_style=False, indent=2)