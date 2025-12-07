from openpyxl import Workbook, load_workbook
from yamlModules.yaml_modules import read_yaml_in
from yamlModules.yaml_modules import yaml_out


import pprint
import yaml
import re

def remove_dups(list_in):
    # Remove duplicate dictionaries, preserving lists as values

    seen = set()
    output_list = []

    for d in list_in:
        items = []
        for k, v in d.items():
            if isinstance(v, list):
                # Convert list to tuple for hashing
                items.append((k, tuple(v)))
            else:
                items.append((k, v))
        t = tuple(items)
        if t not in seen:
            seen.add(t)
            output_list.append(d)
    return output_list

def remove_dups_v2(list_in):
    # get rid of the duplicate entries in schema

    seen = set()
    output_list = []
    for d in list_in:
        try:
            # Only add if all values are hashable
            t = tuple(d.items())
            # This will raise TypeError if any value is unhashable
            hash(t)
        except TypeError:
            # Skip this dictionary if it contains unhashable values
            continue
        if t not in seen:
            seen.add(t)
            output_list.append(d)
    return output_list
    
def build_ndo_bd_vars(yaml_file_in, yaml_file_output):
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


def build_ndo_epg_vars(yaml_file_in, yaml_file_output):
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

            if re.match(lda_pattern,site):
                
                temp_dict4['site_name'] = 'ash-lwr'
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


def build_ndo_l3out_vars(yaml_file_in, yaml_file_output):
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
        lda_pattern = r'^lda'
        
        for site in l3out_site:
            if re.match(qf_pattern,site):
                temp_dict5['site_name'] = 'ash-q0a'
            elif re.match(lda_pattern,site):
                temp_dict5['site_name'] = 'ash-lwr'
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
            temp_dict3['eepg_subnets'] = each_yaml_dict['l3out_policy_eepg_ext_subnets'].split(',') if each_yaml_dict['l3out_policy_eepg_ext_subnets'] else []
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
            temp_dict4['eepg_subnets'] = each_yaml_dict['l3out_routing_eepg_subnets'].split(',') if each_yaml_dict['l3out_routing_eepg_subnets'] else []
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

            if re.match(qf_pattern,site):
                temp_dict8['site_name'] = 'ash-q0a'
            elif re.match(lda_pattern,site):
                temp_dict8['site_name'] = 'ash-lwr'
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


def build_mso_contract_vars(yaml_file_in, yaml_file_output):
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


