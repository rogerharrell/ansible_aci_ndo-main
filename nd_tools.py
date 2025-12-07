import requests
from requests.packages.urllib3.exceptions import InsecureRequestWarning
requests.packages.urllib3.disable_warnings(InsecureRequestWarning)
from getpass import getpass
import json
from pprint import pprint
from yamlModules.yaml_modules import *
import csv
from data_tools import lod_to_csv
from ansible_vault import Vault
from dotenv import load_dotenv
import os


class NexusDashboard:
    schema_name_map = {}
    def __init__(self, nd_node_ip):
        self.nd_node_ip = nd_node_ip
        self.token = self.get_nd_token()

        #init schema 'displayName' to 'id' dictionary so schema's can be referenced by name in subsiquent methods
        schema_response=(self.get_nd_schemas())
        for s in schema_response['schemas']:
            self.schema_name_map[s['displayName']] = s['id']



    def get_nd_token(self):
        url = f'https://{self.nd_node_ip}/login'

        #Check if .env exists with creds, otherwise prompt. TODO - use existing ansible vault
        if os.path.exists('.env'):
            print('using .env creds')
            load_dotenv()
            payload = {
                "userName": os.getenv('USERNAME'),
                "userPasswd": os.getenv('PASSWORD'),
                "domain": "TACACS"
            }
        else:
            payload = {
                "userName": input("Enter your username: "),
                "userPasswd": getpass("Enter your password: "),
                "domain": "TACACS"
            }

        # Use verify=False if you are sure the target system is the system you expect and it has a self-signed certificate.
        response = requests.post(url=url, json=payload, verify=False)

        #print(response.json())

        token = response.json().get('token')
        if not token:
            raise ValueError("Failed to retrieve token. Check your credentials or the server response.")
        return token
    
    def test(self):
        ''' Test the connection to Nexus Dashboard by retrieving the version or any other endpoint.'''
        print('Testing Nexus Dashboard connection...')

    def get_nd_tenants(self):
        ''' Retrieve the list of tenants from Nexus Dashboard.'''
        url = f'https://{self.nd_node_ip}/api/v1/tenants'
        headers = {
            'Authorization': f'Bearer {self.token}'
        }

        response = requests.get(url=url, headers=headers, verify=False)

        if response.status_code != 200:
            raise ValueError(f"Failed to retrieve tenants: {response.text}")

        return response.json()
    
    def get_nd_schemas(self,schema_filter=None):
        ''' 
        Retrieve the schemas from Nexus Dashboard.
    
        '''

        url = f'https://{self.nd_node_ip}/api/v1/schemas'
        headers = {
            'Authorization': f'Bearer {self.token}'
        }

        response = requests.get(url=url, headers=headers, verify=False)

        if response.status_code != 200:
            raise ValueError(f"Failed to retrieve schemas: {response.text}")

        return response.json()
    
    def get_nd_schema_name(self,schema_name=''):
        ''' 
        Retrieve the schemas from Nexus Dashboard.

        args:
    
        '''

        schema_id = self.schema_name_map[schema_name]

        url = f'https://{self.nd_node_ip}/api/v1/schemas/'+ schema_id
        headers = {
            'Authorization': f'Bearer {self.token}'
        }

        response = requests.get(url=url, headers=headers, verify=False)

        if response.status_code != 200:
            raise ValueError(f"Failed to retrieve schemas: {response.text}")

        return response.json()
    
    def get_schema_l3_data(self,schema_name):
        '''
        work in progress to extract existing schema data. exports dictionaries for use
        as templates for re-use
        '''

        env_name=schema_name.split('-')[0]
        schema=self.get_nd_schema_name(schema_name=schema_name)

        policy_eepg_schema=self.get_nd_schema_name(schema_name=f'{env_name}-policy-eepg')

           
        #init LODs for BDData
        bd_data = []
        l3out_data = []
        eepg_data = []

        #init Dict for import_template relevant fields. intended to be exported in tabular format
        bd_template_data = {}  
        eepg_template_data = {}
        l3out_template_data = {}
        return_dict = {'bd_data' :bd_data,
                       'l3out_data': l3out_data,
                       'eepg_data': eepg_data,
                       }
        # print output to file for debug
        with open('debug.txt', 'w') as f:
            pprint(schema, sort_dicts=False, stream=f)

        # Get L3Out policy EEPGs from policy schema for this env, only iterating over EEPGs.
        for pol_template in policy_eepg_schema['templates']:
            for pol_eepg in pol_template['externalEpgs']:
                current_eepg_name=pol_eepg['name']
                # eepg_template_data[current_eepg_name] = {'description': eepg['description'],
                #                                         'l3out': eepg['l3outRef'].split('/')[6],
                #                                         'subnets': eepg['subnets'],
                #                                         'vrf': eepg['vrfRef'].split('/')[6],
                #                                         }
                
                l3out_data.append({'l3out': pol_eepg['l3outRef'].split('/')[6],
                                    'eepg_name': current_eepg_name, 
                                    'subnets': ",".join([subnet['ip'] for subnet in pol_eepg['subnets'] if 'ip' in subnet]),
                                    'vrf': pol_eepg['vrfRef'].split('/')[6],
                                    'schema': policy_eepg_schema['displayName'],
                                    'template': pol_template['name']
                                    })

        # Pull l3out and l3EEPG template level data 
        for template in schema['templates']:
            for vrf in template['vrfs']:
                current_vrf_name = vrf['name']
                current_vrf_ref = vrf['vrfRef']
                #print(vrf)

            # Pull BD Template level attributes 
            for bd in template['bds']:
                current_bd_name = bd['name']
                bd_template_data[current_bd_name] = {'description': bd['description'],
                                                    'l2Stretch': bd['l2Stretch'],
                                                    'vrf': bd['vrfRef'].split('/')[6],
                                                    }
            
            for l3out in template['intersiteL3outs']:
                current_l3out_name = l3out['name']
                l3out_template_data[current_l3out_name] = {'vrf': l3out['vrfRef'].split('/')[6],
                                                         'description': l3out['description'] }
                #l3out_data.append(l3out_template_data)



            for eepg in template['externalEpgs']:
                #TODO - Finish this loop
                current_eepg_name=eepg['name']
                # eepg_template_data[current_eepg_name] = {'description': eepg['description'],
                #                                          'l3out': eepg['l3outRef'].split('/')[6],
                #                                          'subnets': [subnet['ip'] for subnet in eepg['subnets'] if 'ip' in subnet],
                #                                          'vrf': eepg['vrfRef'].split('/')[6],
                #                                         }
                
                l3out_data.append({'l3out': eepg['l3outRef'].split('/')[6], #TODO - dedupe from logic above
                                'eepg_name': current_eepg_name, 
                                'subnets': ",".join([subnet['ip'] for subnet in eepg['subnets'] if 'ip' in subnet]),
                                'vrf': eepg['vrfRef'].split('/')[6],
                                'schema': schema['displayName'], # TODO - use schema name map class var bc i dont like using display name since it can change
                                'template': template['name']
                                })
                
                    # bd_data.append({'new_bd_name': current_bd_name,
                    #                 'layer2_stretch': bd_template_data[current_bd_name]['l2Stretch'],
                    #                 '<site>_bd_subnet': subnet,

            
            




                
            
        # Pull site level data
        for site in schema['sites']:
            #Start BD Collection Logic
            for bd in site['bds']:
                current_bd_name = bd['bdRef'].split('/')[6]
                current_bd_template = bd['bdRef'].split('/')[4]
                bd_subnet_list = []

                #print(i)
                
                if bd['subnets']:
                    for subnet in bd['subnets']:
                        if subnet['ip']:
                            bd_subnet_list.append(str(subnet['ip']))
                else:
                    bd_subnet_list.append('#N/A')

                for subnet in bd_subnet_list:
                    bd_data.append({'new_bd_name': current_bd_name,
                                    'layer2_stretch': bd_template_data[current_bd_name]['l2Stretch'],
                                    '<site>_bd_subnet': subnet,
                                    'bd_schema': schema_name,
                                    'bd_template': current_bd_template,
                                    'vrf_name': bd_template_data[current_bd_name]['vrf'],
                                    'vrf_schema': schema_name, # TODO actually pull from VRF data
                                    'vrf_template': current_bd_template,  # TODO actually pull from VRF data
                                    'description': bd_template_data[current_bd_name]['description']
                                    })
            #Start L3Out Collection Logic
        


        

        print(f'Collected {len(return_dict["bd_data"])} Bridge Domains')
        print(f'Collected {len(return_dict["l3out_data"])} L3Outs')
        print(f'Collected {len(return_dict["eepg_data"])} EEPGs')

        return return_dict



def main():
    # 10.105.58.74 = LWR NDO
    # 10.104.50.36 = PRD NDO

    nd_lwr=NexusDashboard('10.105.58.74') # 10.105.58.74 = LWR NDO

    schema_data=nd_lwr.get_schema_l3_data(schema_name='qf0-routing')

    bd_data = schema_data['bd_data']
    #eepg_data = schema_data['eepg_data']
    l3out_data = schema_data['l3out_data']

    #print(l3out_data)

    lod_to_csv(bd_data, 'datasets/qf0_schema_out_bd.csv')
    #lod_to_csv(eepg_data, 'datasets/qf0_schema_out_eepg.csv')
    lod_to_csv(l3out_data, 'datasets/qf0_schema_out_l3out.csv')
    


                    
            










 
if __name__ == "__main__":
    main()