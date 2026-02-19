import requests
from datetime import datetime
import pandas as pd
from dateutil.relativedelta import relativedelta
import os
import re

today = datetime.today()
three_months_ago_first = (today - relativedelta(months=3)).replace(day=1)

def convert_date_to_unix(date):
    if isinstance(date, str):
        date = datetime.strptime(date, '%d-%m-%Y')
    return int(date.timestamp())

def convert_unix_to_date(unixdate):
    if unixdate is None:
        return 'N/A'  # or return None, or an empty string, depending on your needs
    try:
        return datetime.fromtimestamp(int(unixdate) // 1000).strftime('%d-%b-%Y %H:%M:%S')
    except (ValueError, TypeError):
        return 'Invalid Date'

def get_token(credentials,version,env):
    print('getting Token')
    endpoint = f'https://{env}.stash.ph/api/{version}/account/auth'
    response = requests.post(endpoint, json=credentials)
    return response.json()['data']['token']

def get_claims(session_token, query='',status='',size=10,property='updatedDate',filterBy='updatedDate',singleQuery=False,start=three_months_ago_first,end=today):    
    
    unixEnddate= convert_date_to_unix(end)
    unixStartdate = convert_date_to_unix(start)

    claim_url = "https://portal.stash.ph/api/v1/philhealth/claims"
    headers =  {"Authorization": f"Bearer {session_token}"}
    params = {
        "size": size,
        "page": 0,
        "q": query,
        "order": "desc",
        "property": property,
        "filterBy": filterBy,
        "start": unixStartdate,
        "end": unixEnddate,
        "status": status,
        "caseRate": "",
        "diagnosis": "",
        "procedure": "",
        "icd": "",
        "membershipType": ""
    }

    response = requests.get(claim_url, headers=headers, params=params)

    content = response.json()['data']['content']
    
    if singleQuery:
        if not content:
            print(f"Getting claim uuid of: {query} \nThere is no claim")
            return  "There is no claim"
        
        elif len(content) > 1:
            print(f"Getting claim uuid of: {query} \nTwo claims have the same claim series number")
            return  "Two claims have the same claim series number"
        else:
            print(f"Getting claim uuid of: {query} - Success")
            return content[0]['uuid']
    else:
        return content

def get_claim_data(session_token, claim_uuid, env, version):
    claim_url = f"https://{env}.stash.ph/api/{version}/philhealth/claims/{claim_uuid}"
    headers = {"Authorization": f"Bearer {session_token}"}

    response = requests.get(claim_url, headers=headers)
    return response.json().get('data',{})

def get_claim_uuid_rth_specific(RTHkeywords, claimDATA):
    # Normalize input: ensure we always work with a list
    if isinstance(RTHkeywords, str):
        RTHkeywords = [RTHkeywords]

    RTHkeywords_upper = [kw.upper() for kw in RTHkeywords]
    claim_uuids = []

    for claim in claimDATA:
        claim_log = claim.get('claimLog')
        if not isinstance(claim_log, dict):
            continue

        returned = claim_log.get('returned', {})
        defects = returned.get('defects', [])
        if not isinstance(defects, list):
            continue

        for defect in defects:
            deficiency = str(defect.get('deficiency', '')).upper()

            for kw in RTHkeywords_upper:
                if kw in deficiency:
                    keyword = kw
                    print(f'deficiency: {deficiency}')
                    print(f'keyword: {keyword}')
                    print(f'getting claimUUID: {claim.get("uuid")}')
                    
                    uuid = claim.get('uuid')
                    if uuid:
                        claim_uuids.append(uuid)
                    break  # Stop checking other keywords once a match is found

    return claim_uuids

def get_cf4_file_url(session_token, cf4uuid, env, version):
    cf4_url = f"https://{env}.stash.ph/api/{version}/philhealth/claims/cf4/{cf4uuid}"
    headers = {"Authorization": f"Bearer {session_token}"}
    print(f'getting file from cf4: {cf4uuid}')
    response = requests.get(cf4_url, headers=headers)

    # Check for status code
    if response.status_code != 200:
        print(f"Failed to fetch CF4 data for {cf4uuid}: Status code {response.status_code}")
        return "CF4 request failed"

    try:
        json_data = response.json()
    except ValueError:
        print(f"Invalid JSON in CF4 response for {cf4uuid}: {response.text}")
        return "Invalid JSON in CF4 response"

    # Check if 'data' key exists
    if 'data' not in json_data:
        print(f"No 'data' key found in CF4 response for {cf4uuid}: {json_data}")
        return "No CF4 data found"

    return json_data['data'].get('fileUrl', 'No fileUrl in CF4 data')    
   
def export(results,filename,facility):
    df1 = pd.DataFrame(results)
    facilityName = re.sub(r'[\\/*?:"<>|]', '_', facility).strip()
    # facilityName = facilityName[:31]
    output_folder = f'file-extracts-rth'
    os.makedirs(output_folder, exist_ok=True)
    output_file = os.path.join(
        output_folder, facilityName + '.xlsx'
     )

    with pd.ExcelWriter(output_file) as writer:
        df1.to_excel(writer, sheet_name=filename + ' ' + facility, index=False)

    print(f"Exported {len(results)} records to {output_file}")


