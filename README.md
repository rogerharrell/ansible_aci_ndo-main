## Prerequisites

- Artifactory
    - https://lplfinancial.atlassian.net/wiki/spaces/DEV/pages/58488098418/Artifactory+onboarding
    - pip config --user set global.index-url https://user:apikey@devopsartifactory.corp.lpl.com/artifactory/api/pypi/pypi/simple/
    - pip config --user set global.trusted-host devopsartifactory.corp.lpl.com
- build venv
    - python3 -m venv .venv
    - source /venv/bin/activate

- Install Python
- pip install -r requirements.txt


- Install Ansible
    - pip install ansible
- Install Anible Modules
    - ansible-galaxy  collection install -U cisco.nd  --ignore-certs
    - ansible-galaxy  collection install -U cisco.mso  --ignore-certs
    - ansible-galaxy  collection install -U cisco.aci  --ignore-certs
- Create a uid_pwd.yaml file
    - Modify existing uid_pwd.yaml with your real credentials and remove .example extension
    - ansible-vault encrypt uid_pwd.yaml
    - PWD Change
        - ansible-vault edit uid_pwd.yaml

## Overview

The code is broken into three major components, each of them with the ability to run independently of the others, but need to be run in order for pushing configuration to ACI and NDO

The three components are as follows:

Convert excel files to yaml
Push configuration to ACI
Push configuration to NDO 

## Folder Structure

### Datasets

- Used for excel files to be converted to yaml
- Used for temp_yaml file store
- Used for SoT files(source of truth)

### aci_data

- Used for aci variable files that will be consumed by ansible-playbooks that start with a 1-Used for aci variable files that will be consumed by ansible-playbooks that start with a 1-

### ndo_data

- Used for ndo variable files that will be consumed by ansible-playbooks that start with a 2-Used for ndo variable files that will be consumed by ansible-playbooks that start with a 2-
