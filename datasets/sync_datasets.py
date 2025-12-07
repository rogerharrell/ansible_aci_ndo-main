from openpyxl import Workbook, load_workbook
from yamlModules.yaml_modules import read_yaml_in
from yamlModules.yaml_modules import yaml_out
import glob
import os
import pprint
import yaml

def sync_excel_data_to_yaml(workbook_file_in, yaml_file_output, excel_sheet='Sheet1'):
    workbook = load_workbook(workbook_file_in)
    #sheet = "Sheet1"
    ws = workbook[excel_sheet]

    #ws1 = workbook['Sheet1']
    row_1_headers = 1
    flag = 1
    # output is a list of dictionaries yaml_list
    yaml_list = []
    # sets max column for building lists
    for colNum in range(1, ws.max_column + 1):
        if ws.cell(row=row_1_headers, column=colNum).value == None:
            flag = 0
            # print(f"The first empty cell in row {row_1_headers} is:", ws.cell
            # (row=1, column=colNum), f" at column {colNum}")
            break
    # if flag: print('No Empty column found in row')
    # builds a list that will be used for Key values in yaml_out
    for row1 in ws.iter_rows(min_row=1, max_row=1, max_col=colNum):
        temp_list = []
        for cell1 in row1:
            if cell1.value is not None:
                transformed_value = str(cell1.value).replace(' ', '_').lower()

                temp_list.append(transformed_value)

    # builds a list that will be used for values and zips the Key list and the value for final output
    for row in ws.iter_rows(min_row=2,  max_col=colNum):
        if row[0].value is not None:
            row_list = []
            for cell1 in row:
                row_list.append(cell1.value)
            temp_dict = (dict(zip(temp_list,row_list)))

            yaml_list.append(temp_dict)
    # output is a list of dictionaries yaml_list
    yaml_out(yaml_file_output, yaml_list)
    return(yaml_list)

def build_epg_sot_environments(yaml_file_in, yaml_folder_output, bypass_epg_naming):
    print(bypass_epg_naming)
    yaml_list = (read_yaml_in(yaml_file_in))
    temp_list_ep = []
    temp_list_qpa = []
    final_dict = {}
    for each_sot_dict in yaml_list:
        
        
        #print(each_sot_dict)
        env_split = [item.strip() for item in each_sot_dict['Environment'].split(',')]
        each_sot_dict['Environment'] = env_split
        for env in each_sot_dict['Environment']:
            
            if env == 'edc-prod':
                temp_dict_ep = {}
                #print(each_sot_dict['EPG name'])
                if each_sot_dict['EPG name'] in bypass_epg_naming:

                    temp_dict_ep['epg_name'] = each_sot_dict['EPG name']
                    temp_dict_ep['epg_anp'] = each_sot_dict['EPG AP']
                    temp_dict_ep['bd'] = each_sot_dict['EPG BD']
                    temp_list_ep.append(temp_dict_ep)
                elif each_sot_dict['EPG AP'] == 'dmz-ap':

                    temp_dict_ep['epg_name'] = ('prd-dmz-' + each_sot_dict['EPG name'])
                    temp_dict_ep['epg_anp'] = each_sot_dict['EPG AP']
                    temp_dict_ep['bd'] = each_sot_dict['EPG BD']
                    temp_list_ep.append(temp_dict_ep)

                elif each_sot_dict['EPG AP'] == 'internal-ap':
                    temp_dict_ep['epg_name'] = ('prd-n-' + each_sot_dict['EPG name'])
                    temp_dict_ep['epg_anp'] = each_sot_dict['EPG AP']
                    temp_dict_ep['bd'] = each_sot_dict['EPG BD']
                    
                    temp_list_ep.append(temp_dict_ep)
                print(temp_dict_ep)
            if env == 'qpa':
                temp_dict_qpa = {}
                #print(each_sot_dict['EPG name'])
                if each_sot_dict['EPG name'] in bypass_epg_naming:

                    temp_dict_qpa['epg_name'] = each_sot_dict['EPG name']
                    temp_dict_qpa['epg_anp'] = each_sot_dict['EPG AP']
                    temp_dict_qpa['bd'] = each_sot_dict['EPG BD']
                    temp_list_qpa.append(temp_dict_qpa)
                if each_sot_dict['EPG AP'] == 'dmz-ap':

                    temp_dict_qpa['epg_name'] = ('qpa-dmz-' + each_sot_dict['EPG name'])
                    temp_dict_qpa['epg_anp'] = each_sot_dict['EPG AP']
                    temp_dict_qpa['bd'] = each_sot_dict['EPG BD']
                    temp_list_qpa.append(temp_dict_qpa)
                else:
                    temp_dict_qpa['epg_name'] = ('qpa-n-' + each_sot_dict['EPG name'])
                    temp_dict_qpa['epg_anp'] = each_sot_dict['EPG AP']
                    temp_dict_qpa['bd'] = each_sot_dict['EPG BD']
                    temp_list_qpa.append(temp_dict_qpa)
    #pprint.pprint(temp_list_ep)
    #pprint.pprint(temp_list_qpa)
    final_dict_ep = {}
    final_dict_qpa = {}

    final_dict_ep['epgs'] = temp_list_ep
    
    yaml_out(yaml_folder_output + 'edc-prod', final_dict_ep)

    #y = yaml.dump(final_dict)


    



def build_aci_vars_interface_selectors(yaml_file_in, yaml_file_output):
    interface_selectors = {}
    yaml_list = (read_yaml_in(yaml_file_in))
    temp_list = []
    final_dict = {}
    new_list = []
    for each_dict in yaml_list:
        temp_dict = {}
        #print(each_dict)
        # get ACI switch name to set ifProf
        temp_dict['ifProf'] = str(each_dict['Z-Side Hostname'])
        temp_dict['desc'] = str(each_dict['A-Side Hostname'] +" "+ each_dict['A-Side Port'])
        temp_dict['iftype'] = 'switch_port'
        slice_me = each_dict['Z-Side Port']
        temp_dict['lfblk'] = slice_me[3]
        temp_dict['from'] = slice_me[5:]
        temp_dict['end'] = slice_me[5:]
        temp_dict['ifSel'] = 'eth' + slice_me[3] +'_' + slice_me[5:]
        temp_dict['polGrp'] = '1gb-auto'
        temp_dict['desired_state'] = 'present'
        if each_dict['Speed'] == '100G':
            temp_dict['polGrp'] = "100gb-auto"
        if each_dict['Speed'] == '40G':
            temp_dict['polGrp'] = "40g-auto"
        if each_dict['Speed'] == '1G':
            temp_dict['polGrp'] = "1gb-auto"
        if each_dict['Speed'] == '25G':
            temp_dict['polGrp'] = "25gb-server"
        temp_list.append(temp_dict)


        temp_list.append(temp_dict)

        #print((temp_dict.keys()))
    #print(temp_list)
    final_dict = interface_selectors['interface_selectors'] = temp_list
    print(interface_selectors)



    #pprint.pprint(final_dict)
    yaml_out(yaml_file_output, interface_selectors)

    y = yaml.dump(final_dict)
    #print(y)

def build_aci_vars_interface_selectors_vpc(yaml_file_in, yaml_file_output):
    interface_selectors = {}
    vpc_info = {}
    final_dict = {}
    yaml_list = (read_yaml_in(yaml_file_in))
    temp_list = []
    temp_list_for_vpc = []

    for each_dict_int_sel in yaml_list:
        temp_dict = {}
        print(each_dict_int_sel)
        # get ACI switch name to set ifProf
        temp_dict['ifProf'] = str(each_dict_int_sel['leaf-int-profile'])
        temp_dict['desc'] = str(each_dict_int_sel['A-Side Hostname'] + " " + each_dict_int_sel['A-Side Port'])
        temp_dict['iftype'] = 'vpc'
        slice_me = each_dict_int_sel['Z-Side Port']
        temp_dict['lfblk'] = slice_me[3]
        temp_dict['from'] = slice_me[5:]
        temp_dict['end'] = slice_me[5:]
        temp_dict['ifSel'] = 'eth' + slice_me[3] + '_' + slice_me[5:]
        temp_dict['polGrp'] = each_dict_int_sel['vpc']
        temp_dict['desired_state'] = each_dict_int_sel['state']

        temp_list.append(temp_dict)

    final_dict['interface_selectors'] = temp_list
    print(interface_selectors)

    #pprint.pprint(final_dict)


    for each_dict_for_vpc in yaml_list:
        temp_dict_for_vpc= {}
        temp_dict_for_vpc['name'] = each_dict_for_vpc['vpc']
        temp_dict_for_vpc['lag_type'] = 'node'
        temp_dict_for_vpc['lldp'] = "lldp-on"
        temp_dict_for_vpc['portchannel'] = "lacp-active"
        temp_dict_for_vpc['aep'] = "lpl-global"
        temp_dict_for_vpc['desc'] = "A-Side Nickname"
        temp_dict_for_vpc['desired_state'] = each_dict_for_vpc['state']
        print(each_dict_for_vpc['A-Side SFP/QSFP (if used)'])
        if each_dict_for_vpc['A-Side SFP/QSFP (if used)'] == 'F5 25G Transceiver':
            temp_dict_for_vpc['link_level'] = "25gb-F5-Rseries"
        if each_dict_for_vpc['A-Side SFP/QSFP (if used)'] == 'SFP+ SR 10G TRANS':
            temp_dict_for_vpc['link_level'] = "link-10G"
        if each_dict_for_vpc['A-Side SFP/QSFP (if used)'] == 'F5 100G Transceiver':
            temp_dict_for_vpc['link_level'] = "100gb-auto"
        #temp_list_for_vpc.append(temp_dict_for_vpc)
        if each_dict_for_vpc['A-Side SFP/QSFP (if used)'] == '40G Short Range Optic':
            temp_dict_for_vpc['link_level'] = "link-40G"
        if each_dict_for_vpc['A-Side SFP/QSFP (if used)'] == 'Palo 40G SR':
            temp_dict_for_vpc['link_level'] = "link-40G"
       # temp_list_for_vpc.append(temp_dict_for_vpc)
        if each_dict_for_vpc['A-Side SFP/QSFP (if used)'] == 'Fixed Cable':
            temp_dict_for_vpc['link_level'] = "100gb-auto"
        #temp_list_for_vpc.append(temp_dict_for_vpc)
        if each_dict_for_vpc['A-Side SFP/QSFP (if used)'] == 'no_data':
            temp_dict_for_vpc['link_level'] = "10gb-auto"
        #temp_list_for_vpc.append(temp_dict_for_vpc)
        if each_dict_for_vpc['A-Side SFP/QSFP (if used)'] == 'DP 40G MPO':
            temp_dict_for_vpc['link_level'] = "link-40G"
        #temp_list_for_vpc.append(temp_dict_for_vpc)
        if each_dict_for_vpc['A-Side SFP/QSFP (if used)'] == 'DP 10G LC':
            temp_dict_for_vpc['link_level'] = "10gb-auto"
        #temp_list_for_vpc.append(temp_dict_for_vpc)
        if each_dict_for_vpc['A-Side SFP/QSFP (if used)'] == '25G Optics for Cohesity':
            temp_dict_for_vpc['link_level'] = "25gb-server"
        if each_dict_for_vpc['A-Side SFP/QSFP (if used)'] == '25G':
            temp_dict_for_vpc['link_level'] = "25gb-server"
        if each_dict_for_vpc['A-Side SFP/QSFP (if used)'] == '100G':
            temp_dict_for_vpc['link_level'] = "100gb-auto"
        if each_dict_for_vpc['A-Side SFP/QSFP (if used)'] == '1G':
            temp_dict_for_vpc['link_level'] = "1gb-auto"        
        temp_list_for_vpc.append(temp_dict_for_vpc)
    seen = set()
    final_list_of_vpc = []
    for d in temp_list_for_vpc:
        t = tuple(d.items())
        if t not in seen:
            seen.add(t)
            final_list_of_vpc.append(d)

    final_dict['interface_policy_group'] = {}
    final_dict['interface_policy_group']['leaf'] = {}
    final_dict['interface_policy_group']['leaf']['vpc_pc'] = final_list_of_vpc




    pprint.pprint(final_dict)
    yaml_out(yaml_file_output, final_dict)

def epg_bulk_load(yaml_file_in, yaml_file_output):
    yaml_list = (read_yaml_in(yaml_file_in))
    dict = {}

    output_list_of_dict = []
    #print(yaml_list)
    #pprint.pprint(yaml_list)

    set_unique_epgs = set()
    for epg in yaml_list:
        set_unique_epgs.add(epg['Epg'])

    epg_groups = {}
    for epg in set_unique_epgs:
        epg_groups[epg] = []

    for epg in yaml_list:
        epg_groups[epg['Epg']].append(
            epg.copy()  # prevent the python dict c pointer problem
        )

    #epg_groups['tenant'] = None
    #epg_groups['ap'] = None
    pprint.pprint(epg_groups)

    for k, v in epg_groups.items():

        interface_configs = {}
        #print(k)

        interface_list = []

        for each_dict in v:

            each_interface_dict = {}
            epg = each_dict['Epg']
            ap = each_dict['App']
            state = each_dict['state']

            tenant = each_dict['Tenant']
            interface_contains = 'vpc'
            #print(each_dict)
            if interface_contains in each_dict['interface']:
                
                each_interface_dict['interface'] = each_dict['interface']
                each_interface_dict['leafs'] = each_dict['node-id']
                each_interface_dict['pod'] = each_dict['pod']
                each_interface_dict['interface_mode'] = each_dict['mode']
                each_interface_dict['interface_type'] = 'vpc'
                each_interface_dict['encap_id'] = each_dict['vlan']
                each_interface_dict['deploy_immediacy'] = each_dict['deployment']
            else:

                slice_interface_number = each_dict['interface']
                each_interface_dict['interface'] = slice_interface_number[3:]
                each_interface_dict['leafs'] = each_dict['node-id']
                each_interface_dict['pod'] = each_dict['pod']
                each_interface_dict['interface_mode'] = each_dict['mode']
                each_interface_dict['encap_id'] = each_dict['vlan']
                each_interface_dict['deploy_immediacy'] = each_dict['deployment']

            interface_list.append(each_interface_dict)



        interface_configs['ap'] = ap
        interface_configs['epg'] = epg
        interface_configs['tenant'] = tenant
        interface_configs['state'] = state
        interface_configs['interface_configs'] = interface_list
        #dict[epg] = interface_configs
        output_list_of_dict.append(interface_configs)
        #print(interface_list)


    #epg_groups['epg'] = epg
    #epg_groups['ap'] = ap
    #epg_groups['interface_configs'] = interface_list

    dict['epg_data'] = output_list_of_dict


   #pprint.pprint(output_list_of_dict)
    for each_dict_final in output_list_of_dict:
        print(each_dict_final)



    yaml_out(yaml_file_output, dict)

def build_aci_vars_switches(yaml_file_in, yaml_file_output):
    mgmt_ip = {}
    yaml_list = (read_yaml_in(yaml_file_in))
    temp_list_oob = []
    temp_list_inb = []
    temp_list_node = []


    final_dict = {}
    new_list = []

    for each_dict in yaml_list:
        temp_dict_oob = {}
        temp_dict_inb = {}
        temp_dict_node = {}
        if "SWC" in (each_dict['Device Type'] ):
            slice_me = each_dict['Hostname']
            temp_dict_node['node_id'] = slice_me[-3:]
            temp_dict_node['pod_id'] = '1'
            temp_dict_node['serial'] = (each_dict['Serial ']) 
            temp_dict_node['switch'] =(each_dict['Hostname'])
            temp_list_node.append(temp_dict_node)

    '''

        - name: Add fabric node
      cisco.aci.aci_fabric_node:
        <<: *connection_details
        serial: "{{ item.serial }}"
        node_id: "{{ item.node_id }}"
        switch: "{{ item.switch }}"
        pod_id: "{{ item.pod_id }}"
        state: "{{ item.state }}"
      loop: "{{ nodes }}"


    for each_dict in yaml_list:
        temp_dict_oob = {}
        temp_dict_inb = {}
        temp_dict_node = {}

        temp_dict_oob['ipv4_address'] =(each_dict['oob_MGMT IP Address'] + each_dict['oob_mask'] )
        slice_me = each_dict['LPL Hostname']
        temp_dict_oob['node_id'] = slice_me[-3:]
        temp_dict_oob['pod_id'] = (each_dict['pod'])
        temp_dict_oob['ipv4_gw'] = (each_dict['oob_gateway ip'])  
        temp_dict_oob['state'] = (each_dict['state']) 
        temp_list_oob .append(temp_dict_oob)

        temp_dict_inb['ipv4_address'] =(each_dict['inband_ip'] + each_dict['inband_mask'] )
        slice_me = each_dict['LPL Hostname']
        temp_dict_inb['node_id'] = slice_me[-3:]
        temp_dict_inb['pod_id'] = (each_dict['pod'])
        temp_dict_inb['ipv4_gw'] = (each_dict['inband_gw'])  
        temp_dict_inb['state'] = (each_dict['state']) 
        temp_list_inb.append(temp_dict_inb)

        temp_dict_node['switch'] =(each_dict['LPL Hostname'])
        slice_me = each_dict['LPL Hostname']
        temp_dict_node['node_id'] = slice_me[-3:]

        temp_dict_node['pod_id'] = (each_dict['pod'])
        temp_dict_node['serial'] = (each_dict['Serial'])  
        temp_dict_node['state'] = (each_dict['state']) 
        temp_list_node.append(temp_dict_node)
        #print((temp_dict.keys()))
    '''

    #print(temp_list)
    final_dict = mgmt_ip['oob_mgmt_ips'] = temp_list_oob
    final_dict = mgmt_ip['inb_mgmt_ips'] = temp_list_inb
    final_dict = mgmt_ip['nodes'] = temp_list_node
    print(mgmt_ip)



    #pprint.pprint(final_dict)
    yaml_out(yaml_file_output,mgmt_ip)

    y = yaml.dump(final_dict)
    #print(y)

def build_mso_vmm_vars(yaml_file_in, yaml_file_output):
    epg_contracts = {}
    yaml_list = (read_yaml_in(yaml_file_in))
    temp_list = []
    final_dict = {}
    new_list = []
    for each_dict in yaml_list:
        temp_dict = {}
        #print(each_dict)
        # get ACI switch name to set ifProf



def build_aci_vars_leaf_switch_profiles(yaml_file_in, yaml_file_output):
    mgmt_ip = {}
    yaml_list = (read_yaml_in(yaml_file_in))
    temp_list_ip = []
    temp_list_sp = []
    temp_list_vpc_int = []
    temp_list_vpc_sw = []
    temp_list_vpc_grp = []


    final_dict = {}
    new_list = []

    for each_dict in yaml_list:
        if "lef" in (each_dict['LPL Hostname'] ):
            temp_dict_ip = {}
            temp_dict_sp = {}
            temp_dict_vpc_int = {}
            temp_dict_vpc_sw = {}
            temp_dict_vpc_grp = {}

            temp_dict_sp['name'] =(each_dict['LPL Hostname'] )
            slice_me = each_dict['LPL Hostname']
            temp_dict_sp['from'] = slice_me[-3:]
            temp_dict_sp['to'] = slice_me[-3:]
            temp_dict_sp['desc'] = "Profile for " +(each_dict['LPL Hostname'])
            temp_dict_sp['leaf'] =(each_dict['LPL Hostname'] )
            temp_dict_sp['node_blk'] = "node_blk_" +slice_me[-3:]
            temp_dict_sp['desired_state'] = (each_dict['state']) 
            temp_list_sp.append(temp_dict_sp)

            temp_dict_ip['name'] =(each_dict['LPL Hostname'] )
            temp_dict_ip['desc'] = "Profile for " +(each_dict['LPL Hostname'])
            temp_dict_ip['desired_state'] = (each_dict['state']) 
            temp_dict_ip['switch_profile'] =(each_dict['LPL Hostname'] )
            temp_list_ip.append(temp_dict_ip)





            
            slice_me = each_dict['LPL Hostname']
            nodeid = int(slice_me[-3:])

            if nodeid & 1:
                print ('odd')
                next_node_id = nodeid +1
                print(str(next_node_id))
                temp_dict_vpc_int['name'] =(each_dict['LPL Hostname'] +'_'+str(next_node_id) )
                temp_dict_vpc_int['desc'] = "VPC Profile for " + (each_dict['LPL Hostname'] +'_'+str(next_node_id))
                temp_dict_vpc_int['desired_state'] = (each_dict['state'])
                temp_dict_vpc_int['switch_profile'] =(each_dict['LPL Hostname'] )
                temp_list_vpc_int.append(temp_dict_vpc_int)

                temp_dict_vpc_sw['switch_profile'] =(each_dict['LPL Hostname'] )
                temp_dict_vpc_sw['interface_profile'] =(each_dict['LPL Hostname'] +'_'+str(next_node_id) )
                temp_dict_vpc_sw['desired_state'] = (each_dict['state'])
                temp_list_vpc_sw.append(temp_dict_vpc_sw)

                temp_dict_vpc_grp['protection_group'] =(each_dict['LPL Hostname'] +'_'+str(next_node_id) )
                temp_dict_vpc_grp['protection_group_id'] = nodeid
                temp_dict_vpc_grp['switch_1_id'] = nodeid
                temp_dict_vpc_grp['switch_2_id'] = next_node_id
                temp_dict_vpc_grp['domain_policy'] = 'lpl_vpc_policy'
                temp_dict_vpc_grp['desired_state'] = (each_dict['state'])
                temp_list_vpc_grp.append(temp_dict_vpc_grp)





            else:
                print ('even')
                slice_even = each_dict['LPL Hostname']
                print (slice_even[:-3])
                next_node_id = nodeid -1
                temp_dict_vpc_sw['switch_profile'] =(each_dict['LPL Hostname'])
                #temp_dict_vpc_sw['interface_profile'] =(each_dict['LPL Hostname'] +'_'+str(next_node_id) )
                temp_dict_vpc_sw['interface_profile'] = slice_even[:-3] + str(next_node_id) +'_' + slice_even[-3:]
                temp_dict_vpc_sw['desired_state'] = (each_dict['state'])
                temp_list_vpc_sw.append(temp_dict_vpc_sw)


            #temp_dict_vpc['from'] = slice_me[-3:]
            print(nodeid)
            #temp_dict_ip['desired_state'] = (each_dict['state'])
            #temp_list_vpc.append(temp_dict_vpc)


    final_dict['switch_profile'] = {}
    final_dict['switch_profile']['leaf'] = {}
    final_dict['switch_profile']['leaf'] = temp_list_sp
    
    final_dict['interface_profile'] = {}
    final_dict['interface_profile']['leaf'] = {}
    final_dict['interface_profile']['leaf'] = temp_list_ip

    final_dict['vpc_interface_profile'] = {}
    final_dict['vpc_interface_profile']['leaf'] = {}
    final_dict['vpc_interface_profile']['leaf'] = temp_list_vpc_int

    final_dict['vpc_sw_profile'] = {}
    final_dict['vpc_sw_profile']['leaf'] = {}
    final_dict['vpc_sw_profile']['leaf'] = temp_list_vpc_sw
   
    final_dict['vpc_sw_gr'] = {}
    final_dict['vpc_sw_gr']['leaf'] = {}
    final_dict['vpc_sw_gr']['leaf'] = temp_list_vpc_grp

   
    yaml_out(yaml_file_output,final_dict)

    y = yaml.dump(final_dict)

def build_aci_l3outs(yaml_file_in, yaml_file_output):
    # used build_aci_vars_leaf_switch_profiles as blueprint
    l3out = {}
    yaml_list = (read_yaml_in(yaml_file_in))
    temp_list_l3out_bgp = []
    temp_list_l3out_ospf = []
    temp_list_l3out_bgp_nodep = []
    temp_list_l3out_ospf_nodep = []
    temp_list_l3out_bgp_svi_nodep = []
    temp_list_l3out_nodep = []
    temp_list_l3out_nodep_int = []
    temp_list_l3out_nodep_int_routed = []
    temp_list_l3out_bgp_svi_int = []
    temp_list_vpc_sw = []
    temp_list_vpc_grp = []


    final_dict = {}
    new_list = []

    for each_dict in yaml_list:
        #print(each_dict)
         
        if "yes" in (each_dict['bgp'] ) and "routed" in (each_dict['interface_type'] ):
            print('trigger bgp and routed')
            temp_dict_l3out_bgp = {}
            temp_dict_l3out_bgp_nodep = {}
            temp_dict_l3out_nodep = {}
            temp_dict_vpc_sw = {}
            temp_dict_vpc_grp = {}

            temp_dict_l3out_bgp['name'] =(each_dict['l3out'] )
            temp_dict_l3out_bgp['tenant'] ='common'
            temp_dict_l3out_bgp['domain'] =(each_dict['l3_domain'] )
            temp_dict_l3out_bgp['vrf'] =(each_dict['vrf'] )
            temp_dict_l3out_bgp['l3protocol'] ='bgp'
            temp_dict_l3out_bgp['state'] =(each_dict['state'] )

            temp_list_l3out_bgp.append(temp_dict_l3out_bgp)

            temp_dict_l3out_bgp_nodep['name'] =(each_dict['l3out'] )
            temp_dict_l3out_bgp_nodep['tenant'] ='common'
            temp_dict_l3out_bgp_nodep['domain'] =(each_dict['l3_domain'] )
            temp_dict_l3out_bgp_nodep['node_profile'] =(each_dict['node_profile'] )

            slice_me = each_dict['interface'] 


            temp_dict_l3out_bgp_nodep['interface_profile'] =(each_dict['node_profile'] +'_' 'eth' + slice_me[3] + '_' + slice_me[5:]  )
            temp_dict_l3out_bgp_nodep['interface_ip'] =(each_dict['ip'] )            
            temp_dict_l3out_bgp_nodep['pod_id'] =(each_dict['node_pod'] )
            temp_dict_l3out_bgp_nodep['node_id'] =(each_dict['node_id'] )
            temp_dict_l3out_bgp_nodep['router_id'] =(each_dict['router_id'] )
            temp_dict_l3out_bgp_nodep['path_ep'] =(each_dict['interface'] )
            temp_dict_l3out_bgp_nodep['peer_ip'] =(each_dict['bgp_nei_ip'] )
            temp_dict_l3out_bgp_nodep['remote_asn'] = (each_dict['bgp_peer-as'] )
            temp_dict_l3out_bgp_nodep['local_as_number'] = (each_dict['bgp_local-as'] )
            temp_dict_l3out_bgp_nodep['state'] = (each_dict['state'] )

            temp_list_l3out_bgp_nodep.append(temp_dict_l3out_bgp_nodep)
            #print(temp_dict_l3out_bgp_nodep)
        
        seen = set()
        final_list_of_l3outs = []
        for d in temp_list_l3out_bgp:
            t = tuple(d.items())
            if t not in seen:
                seen.add(t)
                final_list_of_l3outs.append(d)
        
        final_dict['bgp'] = {}
        final_dict['bgp'] = final_list_of_l3outs

        final_dict['nodep'] = {}
        final_dict['nodep'] = final_list_of_l3outs

        final_dict['bgp_nodep'] = {}
        final_dict['bgp_nodep'] =  temp_list_l3out_bgp_nodep

        final_dict['bgp_nodep_int_routed'] = {}
        final_dict['bgp_nodep_int_routed'] =  temp_list_l3out_nodep_int_routed

        

        if "yes" in (each_dict['ospf'] ) and "ext-svi" in (each_dict['interface_type']):
            print('trigger ospf and ext-svi')
            temp_dict_l3out_ospf = {}
            temp_dict_l3out_ospf_nodep = {}
            temp_dict_l3out_nodep = {}
            temp_dict_vpc_sw = {}
            temp_dict_vpc_grp = {}

            temp_dict_l3out_ospf['name'] =(each_dict['l3out'] )
            temp_dict_l3out_ospf['tenant'] ='common'
            temp_dict_l3out_ospf['domain'] =(each_dict['l3_domain'] )
            temp_dict_l3out_ospf['vrf'] =(each_dict['vrf_name'] )
            temp_dict_l3out_ospf['l3protocol'] ='ospf'
            temp_dict_l3out_ospf['state'] =(each_dict['state'] )

            temp_list_l3out_ospf.append(temp_dict_l3out_ospf)

            temp_dict_l3out_ospf_nodep['name'] =(each_dict['l3out'] )
            temp_dict_l3out_ospf_nodep['tenant'] ='common'
            temp_dict_l3out_ospf_nodep['domain'] =(each_dict['l3_domain'] )
            temp_dict_l3out_ospf_nodep['node_profile'] =(each_dict['node_profile'] )

            slice_me = each_dict['node_profile']
            slice_me1 = slice_me.replace('n','')
            slice_me2 = slice_me1.replace('_','-')
        

            temp_dict_l3out_ospf_nodep['interface_profile'] =(each_dict['logical_interface_profile(l3extlifp|name)'] )
            temp_dict_l3out_ospf_nodep['vpc_interface'] =(each_dict['interface'] )  
            temp_dict_l3out_ospf_nodep['interface_ip'] =(each_dict['ip'] )            
            temp_dict_l3out_ospf_nodep['pod_id'] =(each_dict['node_pod'] )
            temp_dict_l3out_ospf_nodep['node_id'] =(each_dict['node_id'] )
            temp_dict_l3out_ospf_nodep['vpc_node_id'] = (slice_me2)
            
            temp_dict_l3out_ospf_nodep['router_id'] =(each_dict['router_id'] )
            temp_dict_l3out_ospf_nodep['path_ep'] =(each_dict['interface'] )
            temp_dict_l3out_ospf_nodep['peer_ip'] =(each_dict['bgp_nei_ip'] )
            temp_dict_l3out_ospf_nodep['ospf_area'] = (each_dict['ospf_area'] )
            temp_dict_l3out_ospf_nodep['secondary'] = (each_dict['secondary'] )
            temp_dict_l3out_ospf_nodep['a_ip'] = (each_dict['side_a_ip'] )
            temp_dict_l3out_ospf_nodep['b_ip'] = (each_dict['side_b_ip'] )
            temp_dict_l3out_ospf_nodep['svi'] = (each_dict['svi'] )
            temp_dict_l3out_ospf_nodep['state'] = (each_dict['state'] )


            temp_list_l3out_ospf_nodep.append(temp_dict_l3out_ospf_nodep)

        seen = set()
        final_list_of_l3outs = []
        for d in temp_list_l3out_ospf:
            t = tuple(d.items())
            if t not in seen:
                seen.add(t)
                final_list_of_l3outs.append(d)

        final_dict['ospf'] = {}
        final_dict['ospf'] = final_list_of_l3outs

        final_dict['nodep'] = {}
        final_dict['nodep'] = final_list_of_l3outs

        final_dict['ospf_nodep'] = {}
        final_dict['ospf_nodep'] =  temp_list_l3out_ospf_nodep

        if "yes" in (each_dict['bgp'] ) and "ext-svi" in (each_dict['interface_type']):
            print('trigger bgp and ext-svi')
            temp_dict_l3out_bgp = {}
            temp_dict_l3out_svi_bgp_int = {}
            temp_dict_l3out_bgp_nodep = {}
            temp_dict_l3out_nodep = {}
            #temp_dict_vpc_sw = {}
            #temp_dict_vpc_grp = {}

            temp_dict_l3out_bgp['name'] =(each_dict['l3out'] )
            temp_dict_l3out_bgp['tenant'] ='common'
            temp_dict_l3out_bgp['domain'] =(each_dict['l3_domain'] )
            temp_dict_l3out_bgp['vrf'] =(each_dict['vrf_name'] )
            temp_dict_l3out_bgp['l3protocol'] ='bgp'
            temp_dict_l3out_bgp['state'] =(each_dict['state'] )

            temp_list_l3out_bgp.append(temp_dict_l3out_bgp)

            temp_dict_l3out_svi_bgp_int['name'] =(each_dict['l3out'] )
            temp_dict_l3out_svi_bgp_int['tenant'] ='common'
            temp_dict_l3out_svi_bgp_int['domain'] =(each_dict['l3_domain'] )
            temp_dict_l3out_svi_bgp_int['node_profile'] =(each_dict['node_profile'] )

            slice_me = each_dict['node_profile']
            half1 = (slice_me.split("_")[0])
            half2 = (slice_me.split("_")[1])
          
            final_nodeid = ((half1[-3:]) + "-" +( half2[:3]))
          

            temp_dict_l3out_svi_bgp_int['interface_profile'] =(each_dict['logical_interface_profile(l3extlifp|name)'] )
            temp_dict_l3out_svi_bgp_int['vpc_interface'] =(each_dict['interface'] )  
            temp_dict_l3out_svi_bgp_int['interface_ip'] =(each_dict['ip'] )            
            temp_dict_l3out_svi_bgp_int['pod_id'] =(each_dict['node_pod'] )
            temp_dict_l3out_svi_bgp_int['node_id'] = (each_dict['node_id'] )
            temp_dict_l3out_svi_bgp_int['vpc_node_id'] = final_nodeid
            
            temp_dict_l3out_svi_bgp_int['router_id'] =(each_dict['router_id'] )
            temp_dict_l3out_svi_bgp_int['path_ep'] =(each_dict['interface'] )
            temp_dict_l3out_svi_bgp_int['peer_ip'] =(each_dict['bgp_nei_ip'] )
            temp_dict_l3out_svi_bgp_int['ospf_area'] = (each_dict['ospf_area'] )
            temp_dict_l3out_svi_bgp_int['secondary'] = (each_dict['secondary'] )
            temp_dict_l3out_svi_bgp_int['a_ip'] = (each_dict['side_a_ip'] )
            temp_dict_l3out_svi_bgp_int['b_ip'] = (each_dict['side_b_ip'] )
            temp_dict_l3out_svi_bgp_int['svi'] = (each_dict['svi'] )
            temp_dict_l3out_svi_bgp_int['peer_ip'] = (each_dict['bgp_nei_ip'] )
            temp_dict_l3out_svi_bgp_int['remote_asn'] = (each_dict['bgp_peer-as'] )
            temp_dict_l3out_svi_bgp_int['local_as_number'] = (each_dict['bgp_local-as'] )
            temp_dict_l3out_svi_bgp_int['state'] = (each_dict['state'] )

            
            temp_list_l3out_bgp_svi_int.append(temp_dict_l3out_svi_bgp_int)

            temp_dict_l3out_bgp_nodep['name'] =(each_dict['l3out'] )
            temp_dict_l3out_bgp_nodep['tenant'] ='common'
            #temp_dict_l3out_bgp_nodep['domain'] =(each_dict['l3_domain'] )
            temp_dict_l3out_bgp_nodep['node_profile'] =(each_dict['node_profile'] )
            temp_dict_l3out_bgp_nodep['interface_profile'] =(each_dict['logical_interface_profile(l3extlifp|name)'] )
            #temp_dict_l3out_bgp_nodep['interface_ip'] =(each_dict['ip'] )            
            temp_dict_l3out_bgp_nodep['pod_id'] =(each_dict['node_pod'] )
            temp_dict_l3out_bgp_nodep['node_id'] =(each_dict['node_id'] )
            temp_dict_l3out_bgp_nodep['router_id'] =(each_dict['router_id'] )
            temp_dict_l3out_bgp_nodep['router_id_as_loopback'] =(each_dict['router_id_as_loopback'] )
            #temp_dict_l3out_bgp_nodep['path_ep'] =(each_dict['interface'] )
            #temp_dict_l3out_bgp_nodep['peer_ip'] =(each_dict['bgp_nei_ip'] )
            #temp_dict_l3out_bgp_nodep['remote_asn'] = (each_dict['bgp_peer-as'] )
            #temp_dict_l3out_bgp_nodep['local_as_number'] = (each_dict['bgp_local-as'] )
            #temp_dict_l3out_bgp_nodep['mtu'] = (each_dict['mtu'] )
            #temp_dict_l3out_bgp_nodep['interface_type'] = (each_dict['interface_type'] )
            temp_dict_l3out_bgp_nodep['state'] = (each_dict['state'] )

            temp_list_l3out_bgp_nodep.append(temp_dict_l3out_bgp_nodep)




        seen = set()
        final_list_of_l3outs = []
        for d in temp_list_l3out_bgp:
            t = tuple(d.items())
            if t not in seen:
                seen.add(t)
                final_list_of_l3outs.append(d)
        
        final_dict['bgp'] = {}
        final_dict['bgp'] = final_list_of_l3outs

        final_dict['bgp_nodep'] = {}
        final_dict['bgp_nodep'] =  temp_list_l3out_bgp_nodep

        final_dict['bgp_nodep_int_svi'] = {}
        final_dict['bgp_nodep_int_svi'] = temp_list_l3out_bgp_svi_int

        if "yes" in (each_dict['bgp'] ) and "sub-interface" in (each_dict['interface_type'] ):
            print('trigger bgp and sub-interface')
            temp_dict_l3out_bgp = {}
            temp_dict_l3out_bgp_nodep = {}
            #temp_dict_l3out_nodep = {}
            temp_dict_l3out_nodep_int = {}
            #temp_dict_vpc_sw = {}
            #temp_dict_vpc_grp = {}

            temp_dict_l3out_bgp['name'] =(each_dict['l3out'] )
            temp_dict_l3out_bgp['tenant'] ='common'
            temp_dict_l3out_bgp['domain'] =(each_dict['l3_domain'] )
            temp_dict_l3out_bgp['vrf'] =(each_dict['vrf_name'] )
            temp_dict_l3out_bgp['l3protocol'] ='bgp'
            temp_dict_l3out_bgp['state'] =(each_dict['state'] )

            temp_list_l3out_bgp.append(temp_dict_l3out_bgp)

            temp_dict_l3out_nodep_int['name'] =(each_dict['l3out'] )
            temp_dict_l3out_nodep_int['tenant'] ='common'
            temp_dict_l3out_nodep_int['domain'] =(each_dict['l3_domain'] )
            temp_dict_l3out_nodep_int['node_profile'] =(each_dict['node_profile'] )

            slice_me = each_dict['interface'] 


            temp_dict_l3out_nodep_int['interface_profile'] =(each_dict['node_profile'] +'_' 'eth' + slice_me[3] + '_' + slice_me[5:]  )
            temp_dict_l3out_nodep_int['name'] = (each_dict['l3out'] )
            temp_dict_l3out_nodep_int['interface_ip'] =(each_dict['ip'] )            
            temp_dict_l3out_nodep_int['pod_id'] =(each_dict['node_pod'] )
            temp_dict_l3out_nodep_int['node_id'] =(each_dict['node_id'] )
            temp_dict_l3out_nodep_int['router_id'] =(each_dict['router_id'] )
            temp_dict_l3out_nodep_int['path_ep'] =(each_dict['interface'] )
            temp_dict_l3out_nodep_int['peer_ip'] =(each_dict['bgp_nei_ip'] )
            temp_dict_l3out_nodep_int['remote_asn'] = (each_dict['bgp_peer-as'] )
            temp_dict_l3out_nodep_int['local_as_number'] = (each_dict['bgp_local-as'] )
            temp_dict_l3out_nodep_int['mtu'] = (each_dict['mtu'] )
            temp_dict_l3out_nodep_int['interface_type'] = (each_dict['interface_type'] )
            temp_dict_l3out_nodep_int['encaps'] = ('vlan-' + str(each_dict['encaps']) )
            temp_dict_l3out_nodep_int['state'] = (each_dict['state'] )

            temp_list_l3out_nodep_int.append(temp_dict_l3out_nodep_int)

            temp_dict_l3out_bgp_nodep['name'] =(each_dict['l3out'] )
            temp_dict_l3out_bgp_nodep['tenant'] ='common'
            #temp_dict_l3out_bgp_nodep['domain'] =(each_dict['l3_domain'] )
            temp_dict_l3out_bgp_nodep['node_profile'] =(each_dict['node_profile'] )
            temp_dict_l3out_bgp_nodep['interface_profile'] =(each_dict['node_profile'] +'_' 'eth' + slice_me[3] + '_' + slice_me[5:]  )
            #temp_dict_l3out_bgp_nodep['interface_ip'] =(each_dict['ip'] )            
            temp_dict_l3out_bgp_nodep['pod_id'] =(each_dict['node_pod'] )
            temp_dict_l3out_bgp_nodep['node_id'] =(each_dict['node_id'] )
            temp_dict_l3out_bgp_nodep['router_id'] =(each_dict['router_id'] )
            temp_dict_l3out_bgp_nodep['router_id_as_loopback'] =(each_dict['router_id_as_loopback'] )
            #temp_dict_l3out_bgp_nodep['path_ep'] =(each_dict['interface'] )
            #temp_dict_l3out_bgp_nodep['peer_ip'] =(each_dict['bgp_nei_ip'] )
            #temp_dict_l3out_bgp_nodep['remote_asn'] = (each_dict['bgp_peer-as'] )
            #temp_dict_l3out_bgp_nodep['local_as_number'] = (each_dict['bgp_local-as'] )
            #temp_dict_l3out_bgp_nodep['mtu'] = (each_dict['mtu'] )
            #temp_dict_l3out_bgp_nodep['interface_type'] = (each_dict['interface_type'] )
            temp_dict_l3out_bgp_nodep['state'] = (each_dict['state'] )

            temp_list_l3out_bgp_nodep.append(temp_dict_l3out_bgp_nodep)


            #print(temp_dict_l3out_bgp_nodep)
        
        seen = set()
        final_list_of_l3outs = []
        for d in temp_list_l3out_bgp:
            t = tuple(d.items())
            if t not in seen:
                seen.add(t)
                final_list_of_l3outs.append(d)
        
        final_dict['bgp'] = {}
        final_dict['bgp'] = final_list_of_l3outs

        #final_dict['nodep'] = {}
        #final_dict['nodep'] = final_list_of_l3outs

        final_dict['bgp_nodep'] = {}
        final_dict['bgp_nodep'] =  temp_list_l3out_bgp_nodep



        final_dict['bgp_nodep_int_sub'] = {}
        final_dict['bgp_nodep_int_sub'] =  temp_list_l3out_nodep_int


    #print(final_dict)
    yaml_out(yaml_file_output,final_dict)

    y = yaml.dump(final_dict)

def build_aci_vmm_vars(yaml_file_in, yaml_file_output):
    vmm_vars = {}
    vpc_info = {}
    final_dict = {}
    yaml_list = (read_yaml_in(yaml_file_in))
    temp_list = []
    temp_list_for_vpc = []

    for each_dict_int_sel in yaml_list:
        temp_dict = {}

        temp_dict['datacenter'] = each_dict_int_sel['datacenter']
        temp_dict['domain_type'] = each_dict_int_sel['domain type']
        temp_dict['vcenter_ip'] = each_dict_int_sel['vcenter_ip']
        temp_dict['vcenter_name'] = each_dict_int_sel['vcenter_name']
        temp_dict['vm_provider'] = each_dict_int_sel['vm_provider']
        temp_dict['vmm_domain_name'] = each_dict_int_sel['vmm domain name']
        temp_dict['pool'] = each_dict_int_sel['vmm pool']
        temp_dict['pool_allocation_mode'] = each_dict_int_sel['vmm pool allocation']
        temp_dict['vswitch_cdp'] = each_dict_int_sel['vswitch_cdp']
        temp_dict['vswitch_lldp'] = each_dict_int_sel['vswitch_lldp']
        temp_dict['vswitch_portChannel'] = each_dict_int_sel['vswitch_portChannel']
        temp_dict['dvs_version'] = each_dict_int_sel['dvs_version']
        temp_dict['state'] = each_dict_int_sel['state']

        temp_list.append(temp_dict)

    final_dict['vmm_vars'] = temp_list
    print(vmm_vars)

    yaml_out(yaml_file_output,final_dict)

    y = yaml.dump(final_dict)

def build_aci_vars_interface_selectors_from_list(connection_list, yaml_file_output):
    # Added by Alex P. - read in the complete connection list for a given site that includes both standalone and VPC interfaces
    # This function assumes that the VPC names and ACI VPC Switch interface profiles are profiles are set.
    # If VPC is not set, it will assume the interface is a standard port. We can probably break this in to smaller functions later.
    interface_selectors = {}
    #yaml_list = (read_yaml_in(yaml_file_in))
    temp_list = []
    final_dict = {}
    new_list = []
    temp_list_for_vpc = []
    final_list_of_vpc = []
    standard_ports = [d for d in connection_list if not d.get('vpc')]
    vpc_ports = [d for d in connection_list if d.get('vpc')]

    # Process standard ports
    for each_dict in standard_ports:
        #build Interface Selectors
        temp_dict = {}
        #print(each_dict)
        # get ACI switch name to set ifProf
        temp_dict['ifProf'] = str(each_dict['z-side_hostname'])
        temp_dict['desc'] = str(each_dict['a-side_hostname'] +" "+ each_dict['a-side_port'])
        temp_dict['iftype'] = 'switch_port'
        slice_me = each_dict['z-side_port']
        temp_dict['lfblk'] = slice_me[3]
        temp_dict['from'] = slice_me[5:]
        temp_dict['end'] = slice_me[5:]
        temp_dict['ifSel'] = 'eth' + slice_me[3] +'_' + slice_me[5:]
        temp_dict['polGrp'] = '1gb-auto'
        temp_dict['desired_state'] = 'present'
        if each_dict['speed'] == '100G':
            temp_dict['polGrp'] = "100gb-auto"
        if each_dict['speed'] == '40G':
            temp_dict['polGrp'] = "40g-auto"
        if each_dict['speed'] == '1G':
            temp_dict['polGrp'] = "1gb-auto"
        if each_dict['speed'] == '25G':
            temp_dict['polGrp'] = "25gb-server"
        temp_list.append(temp_dict)

    # Process VPC ports
    for each_dict_for_vpc in vpc_ports:
        interface_selectors = {}
        vpc_info = {}
        final_dict = {}
        #yaml_list = (read_yaml_in(yaml_file_in))
        #temp_list = []
        temp_list_for_vpc = []

    for each_dict_int_sel in vpc_ports:
        temp_dict = {}
        #print(each_dict_int_sel)
        # get ACI switch name to set ifProf
        temp_dict['ifProf'] = str(each_dict_int_sel['leaf-int-profile'])
        temp_dict['desc'] = str(each_dict_int_sel['a-side_hostname'] + " " + each_dict_int_sel['a-side_port'])
        temp_dict['iftype'] = 'vpc'
        slice_me = each_dict_int_sel['z-side_port']
        temp_dict['lfblk'] = slice_me[3]
        temp_dict['from'] = slice_me[5:]
        temp_dict['end'] = slice_me[5:]
        temp_dict['ifSel'] = 'eth' + slice_me[3] + '_' + slice_me[5:]
        temp_dict['polGrp'] = each_dict_int_sel['vpc']
        temp_dict['desired_state'] = 'present'

        temp_list.append(temp_dict)

    # final_dict['interface_selectors'] = temp_list
    #print(interface_selectors)

    #pprint.pprint(final_dict)


    for each_dict_for_vpc in vpc_ports:
        temp_dict_for_vpc= {}
        temp_dict_for_vpc['name'] = each_dict_for_vpc['vpc']
        temp_dict_for_vpc['lag_type'] = 'node'
        temp_dict_for_vpc['lldp'] = "lldp-on"
        temp_dict_for_vpc['portchannel'] = "lacp-active"
        temp_dict_for_vpc['aep'] = "lpl-global"
        temp_dict_for_vpc['desc'] = "A-Side Nickname"
        temp_dict_for_vpc['desired_state'] = 'present'
        #print(each_dict_for_vpc['a-side_sfp/qsfp_(if_used)'])
        if each_dict_for_vpc['a-side_sfp/qsfp_(if_used)'] == 'F5 25G Transceiver':
            temp_dict_for_vpc['link_level'] = "25gb-F5-Rseries"
        if each_dict_for_vpc['a-side_sfp/qsfp_(if_used)'] == 'SFP+ SR 10G TRANS':
            temp_dict_for_vpc['link_level'] = "link-10G"
        if each_dict_for_vpc['a-side_sfp/qsfp_(if_used)'] == 'F5 100G Transceiver':
            temp_dict_for_vpc['link_level'] = "100gb-auto"
        #temp_list_for_vpc.append(temp_dict_for_vpc)
        if each_dict_for_vpc['a-side_sfp/qsfp_(if_used)'] == '40G Short Range Optic':
            temp_dict_for_vpc['link_level'] = "link-40G"
        if each_dict_for_vpc['a-side_sfp/qsfp_(if_used)'] == 'Palo 40G SR':
            temp_dict_for_vpc['link_level'] = "link-40G"
       # temp_list_for_vpc.append(temp_dict_for_vpc)
        if each_dict_for_vpc['a-side_sfp/qsfp_(if_used)'] == 'Fixed Cable':
            temp_dict_for_vpc['link_level'] = "100gb-auto"
        #temp_list_for_vpc.append(temp_dict_for_vpc)
        if each_dict_for_vpc['a-side_sfp/qsfp_(if_used)'] == 'no_data':
            temp_dict_for_vpc['link_level'] = "10gb-auto"
        #temp_list_for_vpc.append(temp_dict_for_vpc)
        if each_dict_for_vpc['a-side_sfp/qsfp_(if_used)'] == 'DP 40G MPO':
            temp_dict_for_vpc['link_level'] = "link-40G"
        #temp_list_for_vpc.append(temp_dict_for_vpc)
        if each_dict_for_vpc['a-side_sfp/qsfp_(if_used)'] == 'DP 10G LC':
            temp_dict_for_vpc['link_level'] = "10gb-auto"
        #temp_list_for_vpc.append(temp_dict_for_vpc)
        if each_dict_for_vpc['a-side_sfp/qsfp_(if_used)'] == 'NetApp SFP28 25G':
            temp_dict_for_vpc['link_level'] = "25gb-server"
        if each_dict_for_vpc['a-side_sfp/qsfp_(if_used)'] == '25G Optics for Cohesity':
            temp_dict_for_vpc['link_level'] = "25gb-server"
        if each_dict_for_vpc['a-side_sfp/qsfp_(if_used)'] == '25G':
            temp_dict_for_vpc['link_level'] = "25gb-server"
        if each_dict_for_vpc['a-side_sfp/qsfp_(if_used)'] == '100G':
            temp_dict_for_vpc['link_level'] = "100gb-auto"
        if each_dict_for_vpc['a-side_sfp/qsfp_(if_used)'] == '1G':
            temp_dict_for_vpc['link_level'] = "1gb-auto"        
        temp_list_for_vpc.append(temp_dict_for_vpc)
    seen = set()
    final_list_of_vpc = []
    for d in temp_list_for_vpc:
        t = tuple(d.items())
        if t not in seen:
            seen.add(t)
            final_list_of_vpc.append(d)

    final_dict['interface_policy_group'] = {}
    final_dict['interface_policy_group']['leaf'] = {}
    final_dict['interface_policy_group']['leaf']['vpc_pc'] = final_list_of_vpc

    
    #final_dict = interface_selectors['interface_selectors'] = temp_list
    final_dict['interface_selectors'] = temp_list
    #pprint.pprint(final_dict, sort_dicts=False)

    yaml_out(yaml_file_output, final_dict)

    y = yaml.dump(final_dict)
    #print(y)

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
    
def epg_bulk_load_from_list(epg_assignment_list, yaml_file_output):
    '''
    copied from epg_bulk_load above but adapted to just accept list insteaad of YAML input to load.
    '''

    #yaml_list = (read_yaml_in(yaml_file_in))
    dict = {}

    output_list_of_dict = []
    #print(yaml_list)
    #pprint.pprint(yaml_list)

    set_unique_epgs = set()
    for epg in epg_assignment_list:
        set_unique_epgs.add(epg['epg'])

    epg_groups = {}
    for epg in set_unique_epgs:
        epg_groups[epg] = []

    for epg in epg_assignment_list:
        epg_groups[epg['epg']].append(
            epg.copy()  # prevent the python dict c pointer problem
        )

    #epg_groups['tenant'] = None
    #epg_groups['ap'] = None
    #pprint.pprint(epg_groups)

    for k, v in epg_groups.items():

        interface_configs = {}
        #print(k)

        interface_list = []

        for each_dict in v:

            each_interface_dict = {}
            epg = each_dict['epg']
            ap = each_dict['app']
            state = each_dict['state']

            tenant = each_dict['tenant']
            interface_contains = 'vpc'
            #print(each_dict)
            if interface_contains in each_dict['interface']:
                
                each_interface_dict['interface'] = each_dict['interface']
                each_interface_dict['leafs'] = each_dict['node-id']
                each_interface_dict['pod'] = each_dict['pod']
                each_interface_dict['interface_mode'] = each_dict['mode']
                each_interface_dict['interface_type'] = 'vpc'
                each_interface_dict['encap_id'] = each_dict['vlan']
                each_interface_dict['deploy_immediacy'] = each_dict['deployment']
            else:

                slice_interface_number = each_dict['interface']
                each_interface_dict['interface'] = slice_interface_number[3:]
                each_interface_dict['leafs'] = each_dict['node-id']
                each_interface_dict['pod'] = each_dict['pod']
                each_interface_dict['interface_mode'] = each_dict['mode']
                each_interface_dict['encap_id'] = each_dict['vlan']
                each_interface_dict['deploy_immediacy'] = each_dict['deployment']

            interface_list.append(each_interface_dict)



        interface_configs['ap'] = ap
        interface_configs['epg'] = epg
        interface_configs['tenant'] = tenant
        interface_configs['state'] = state
        interface_configs['interface_configs'] = interface_list
        #dict[epg] = interface_configs
        output_list_of_dict.append(interface_configs)
        #print(interface_list)


    #epg_groups['epg'] = epg
    #epg_groups['ap'] = ap
    #epg_groups['interface_configs'] = interface_list

    dict['epg_data'] = output_list_of_dict


   #pprint.pprint(output_list_of_dict)
    # for each_dict_final in output_list_of_dict:
    #     print(each_dict_final)



    yaml_out(yaml_file_output, dict)    