import claim_func as claim_func
from dotenv import load_dotenv
import os
import pandas as pd
load_dotenv()

# accountData = {}
# email = os.getenv("tmcEmail")
# password = os.getenv("tmcPassword")
env = 'portal'
version = 'v1'
# accountData['username'] = email
# accountData['password'] = password
doc_types = {'ANR','CIF','COE','CAE','CF1','CF2','CF3','CSF','CAB','CTR','DTR','ECL','STR','HDA','HDR','ITX','ITB','MSR','MEF','MBC','MMC','NTP','NHC','NHT','ORS','OPR','OTH','PBC','MRF','POR','PAC','MDR','SCF','SOA','TCC','TYP','PIC','MWV'}
# rth_reasons = ['PHILHEALTH HEMODIALYSIS BENEFIT PACKAGE AGREEMENT FORM (PHBPAF) FOR EACH SESSION IS REQUIRED','REQUIRED CLAIM FORM(S)','REQUIRED DOCUMENT IS UNAVAILABLE/INCOMPLETE/INCONSISTENT/UNREADABLE','DISCREPANCIES','OTHER DOCUMENTS REQUIRED']
# rth_reasons = ['PHILHEALTH HEMODIALYSIS BENEFIT PACKAGE AGREEMENT FORM (PHBPAF) FOR EACH SESSION IS REQUIRED','REQUIRED DOCUMENT IS UNAVAILABLE/INCOMPLETE/INCONSISTENT/UNREADABLE','OTHER DOCUMENTS REQUIRED']
# rth_reasons = ['REQUIRED DOCUMENT IS UNAVAILABLE/INCOMPLETE/INCONSISTENT/UNREADABLE']
# rth_reasons = ['OTHER DOCUMENTS REQUIRED']
rth_reasons = ['PHILHEALTH HEMODIALYSIS BENEFIT PACKAGE AGREEMENT FORM (PHBPAF) FOR EACH SESSION IS REQUIRED']
# rth_reasons = ['PHILHEALTH HEMODIALYSIS BENEFIT PACKAGE AGREEMENT FORM (PHBPAF) FOR EACH SESSION IS REQUIRED','REQUIRED DOCUMENT IS UNAVAILABLE/INCOMPLETE/INCONSISTENT/UNREADABLE','ZERO AMOUNT PAYABLE DUE TO DEFICIENCY DETECTED: EFFECT PENDING','SUBMIT PROPERLY ACCOMPLISHED STATEMENT OF ACCOUNT IN ACCORDANCE TO PC 2016-0005','SIGNATURE OF MEMBER/PATIENT/AUTHORIZED REPRESENTATIVE IS REQUIRED IN THE CONSENT TO ACCESS PATIENT RECORD']

def get_prod_accounts(filename):
    print('getting users from client')
    dataframe = pd.read_excel('data/' + filename + '.xlsx')
    prodActiveAccounts = []
    for index, data in dataframe.iterrows():
        prodActiveAccounts.append({
            'facility': data['Facility'],
            'username': data['Email'],
            'password': data['password']
        })
    return prodActiveAccounts

def get_doc_details(documentCLAIM, documentPOSITION):
    doc_type = documentCLAIM.get('type')

    if doc_type in doc_types:
        return {'filetype': doc_type, 'Position': documentPOSITION}
    else:
        return None  # or {'filetype': 'UNKNOWN', 'Position': documentPOSITION} depending on your use case

def claim_document_check(claimDATA):
    claim_documents = claimDATA.get('documents', {}).get('document', 'NO DOCUMENTS')
    document_position = 0
    FTLClaimDOCS = []
    if claim_documents != 'NO DOCUMENTS':
        for document in claim_documents:
            document_position+=1
            getTop5FTL = get_doc_details(document,document_position)
            if getTop5FTL is not None:
                FTLClaimDOCS.append(getTop5FTL)
    else: 
        return claim_documents
            
    return FTLClaimDOCS





# print(claim_uuids_with_cf4_rth)

activeClientAccounts = get_prod_accounts('Prod accounts')

for account in activeClientAccounts: 
    results = []
    facilityName = account['facility']
    print('now starting: \n' + facilityName) 
    token = claim_func.get_token(account,env=env,version=version)   
    claims = claim_func.get_claims(session_token=token,status='RETURN',start='01-06-2025',size=1000000)
    # claim_uuids_with_cf4_rth = claim_func.get_claim_uuid_rth_specific('REQUIRED DOCUMENT IS UNAVAILABLE/INCOMPLETE/INCONSISTENT/UNREADABLE',claims)   
    claim_uuids_with_cf4_rth = claim_func.get_claim_uuid_rth_specific(rth_reasons,claims)   

    for claimUUID in claim_uuids_with_cf4_rth:
            claim_data = claim_func.get_claim_data(token,claimUUID,env,version)
            cf4UUID = claim_data.get('cf4Uuid','')
            print(f'got cf4 uuid: {cf4UUID}\nFrom claimUUID: {claimUUID}')
            claim_series = claim_data.get('series','NO CLAIM SERIES')
            claim_visit_number = claim_data.get('referrenceId','NO VISIT NUMBER')
            claim_submit_date = claim_data.get('submittedDate','')
            claim_created_date = claim_data.get('createdDate','')
            claim_refiled_date = claim_data.get('claimDateRefile','')
            FTLClaimDOCS = claim_document_check(claim_data)
                                            
            if cf4UUID is None: 
                cf4_file_url = 'NO CF4 UUID'
            else:
                cf4_file_url = claim_func.get_cf4_file_url(token,cf4UUID,env,version)
            return_reasons = claim_data.get('claimLog', {}).get('returned', {}).get('defects', [])

            results.append({
                'series #': claim_series,
                'claimUUID': claimUUID,
                'Visit/Reference #': claim_visit_number,
                'cf4uuid': cf4UUID,
                'cf4 file': cf4_file_url,
                'returned reasons': return_reasons,
                'date submit': claim_func.convert_unix_to_date(claim_submit_date),
                'date created': claim_func.convert_unix_to_date(claim_created_date),
                'refiled date': claim_refiled_date,
                'documents': FTLClaimDOCS
            })

    # Add ✓ if there are no results
    base_filename = account['facility']
    if not results:
        base_filename = '✓' + base_filename

    claim_func.export(results, 'Check-Results', base_filename)


