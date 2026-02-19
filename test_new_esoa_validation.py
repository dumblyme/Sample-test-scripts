import claim_func as claim
import requests
from dotenv import load_dotenv
import os
import pandas as pd
load_dotenv()
import json
import logging
from datetime import datetime
import re

environment = 'client'
version = 'v3'
email = os.getenv("prodUattAccountAdmin")
password = os.getenv("prodUatTestAccountPassword")
accountData = {
    "username": email,
    "password": password
}

# Ensure logs folder exists
os.makedirs("logs", exist_ok=True)

# Generate log filename with current date & time
log_time = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
log_filename = f"logs/esoa_{log_time}.log"

# Configure logging
logging.basicConfig(
    filename=log_filename,
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)

def create_esoa_and_get_id(itemCode, itemDescription, itemCategory, token, env, version):

    endpoint = f'https://{env}.stash.ph/api/{version}/philhealth/esoa'
   
    logging.info(f'Drug description before edit: {repr(itemDescription)}')
    itemDescription = itemDescription.replace('\n', ' ').replace('\r', ' ')

    with open("data/esoaRequestBody.json", "r") as f:
        requestBody = json.load(f)
    
    requestBody["itemizedBillingItems"][6]["itemCode"] = itemCode
    requestBody["itemizedBillingItems"][6]["itemName"] = itemDescription
    requestBody["itemizedBillingItems"][6]["category"] = itemCategory
    logging.info(f'Drug description checking: {repr(itemDescription)}')

    headers = {
        'Authorization': f'Bearer {token}',
        'Content-Type': 'application/json'
    }
    
    try:
        response = requests.post(endpoint, headers=headers, json=requestBody)
        response.raise_for_status()
        res_json = response.json()
        
        esoa_id = res_json.get("id", None)

        # ✅ Only take the 7th (index 6) item from itemizedBillingItems
        item_status = None
        if "itemizedBillingItems" in res_json and len(res_json["itemizedBillingItems"]) > 6:
            item_status = res_json["itemizedBillingItems"][6]
        else:
            item_status = "No item at index 6"

        esoa_status = json.dumps(item_status, indent=2)

        logging.info(f"Successfully created ESOA for {itemCode} - id: {esoa_id}, status: {esoa_status}")
        return esoa_id, esoa_status

    except requests.exceptions.HTTPError as e:
        logging.error(f"HTTP error for {itemCode}: {e}")
        logging.error(f"Response: {response.text}")
        return None, f"HTTP Error: {response.text}"
    except Exception as e:
        logging.exception(f"Unexpected error for {itemCode}: {e}")
        return None, f"Error: {str(e)}"

def validate_esoa(esoaUUID,env,version,token):
    
    endpoint = f'https://{env}.stash.ph/api/{version}/philhealth/esoa/{esoaUUID}/validate'
    headers =  {"Authorization": f"Bearer {token}"}

    try:
        response = requests.post(endpoint, headers=headers)
        response.raise_for_status()
        return response.json()  # Or return response.status_code, etc.
    except requests.exceptions.HTTPError as e:
        logging.error(f"HTTP error while validating ESOA {esoaUUID}: {e}")
        logging.error(f"Response: {response.text}")
        raise
    except Exception as e:
        logging.exception(f"Unexpected error while validating ESOA {esoaUUID}")
        raise

def process_esoa_batch(input_file, env, version):
    df = pd.read_excel(input_file)
    os.makedirs("results", exist_ok=True)
    token = claim.get_token(accountData, version, environment)

    all_results = []  # List to collect results

    for _, row in df.iterrows():
        raw_code = row.get("itemCode", "")
        if pd.isna(raw_code) or raw_code == "":
            itm_code = ""
        elif isinstance(raw_code, float) and raw_code.is_integer():
            itm_code = f"{int(raw_code)}"       # slightly clearer than .0f
        else:
            itm_code = str(raw_code).strip()

        itm_desc = clean_description(row['itemName'])
        itm_cat = "" if pd.isna(row.get("category", "")) else str(row["category"]).strip()

        # itm_code = str(row['Drug Code']).strip()
        # itm_desc = clean_description(row['Drug Description'])
        # itm_cat = str(row['category'])
        # itm_cat = 'DrugsAndMedicine'

        logging.info(f"Processing: {itm_code} - {itm_desc}")
        print(f"Processing: {itm_code} - {itm_desc}")
        try:
            esoa_id, esoa_status = create_esoa_and_get_id(itm_code, itm_desc, itm_cat, token, env, version)

            if esoa_id:      
                validation_result = validate_esoa(esoa_id, env, version, token)
            else:
                validation_result = "Failed to create ESOA"
                logging.info(f"Failed to create ESOA")

            # Process result
            if validation_result == {}:
                result_text = "PhilHealth validation found no error"
                logging.info(f"PhilHealth validation found no error")
            elif isinstance(validation_result, str):
                result_text = validation_result
                logging.info(f"PhilHealth error: {result_text}")
            else:
                result_text = json.dumps(validation_result, indent=2)

            all_results.append({
                "Drug Code": itm_code,
                "Drug Description": itm_desc,
                "esoa status creation": esoa_status,
                "Validation Result": result_text
            })
            continue

        except Exception as e:
            logging.error(f"Error processing {itm_code}: {str(e)}")
            all_results.append({
                "Item Code": itm_code,
                "Item Description": itm_desc,
                "Validation Result": f"Error: {str(e)}"
            })
            continue

    # Save all results into a single Excel file
    result_df = pd.DataFrame(all_results)

    # optional first copy
    result_df.to_excel("results/output.xlsx", index=False, na_rep="")

    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    result_df.to_excel(f"results/esoa_validation_results_{timestamp}.xlsx", index=False, na_rep="")
    logging.info(f"✅ All results saved to results/esoa_validation_results_{timestamp}.xlsx")

def clean_description(desc: str) -> str:
    # Ensure it's a string
    desc = str(desc)
    # Normalize newlines, carriage returns, tabs
    desc = re.sub(r"[\n\r\t]+", " ", desc)
    # Collapse multiple spaces
    desc = re.sub(r"\s+", " ", desc).strip()
    # Remove hidden/unicode control characters that Excel sometimes adds
    desc = "".join(ch for ch in desc if ch.isprintable())
    return desc

# authToken = claim.get_token(accountData,version,environment)
process_esoa_batch("data/CX 951 952 - ACE BUTUAN.xlsx", environment, version)
process_esoa_batch("data/CX 951 952 - HIJMC.xlsx", environment, version)
# esoaUUID = create_esoa_and_get_id ('Drug Code','Drug Description',authToken,environment,version)
# validationResult = validate_esoa (esoaUUID,environment,version,authToken)





   