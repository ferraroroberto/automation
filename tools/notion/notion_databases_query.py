# requirements: public
import logging

import pandas as pd
from notion_client import Client

# requirements: custom functions
from utils import (
    DEFAULT_PARAMS_FILE,
    read_params_from_txt_file,
    require_notion_api_token,
)

log = logging.getLogger(__name__)

def get_database_list():
    databases = notion.search(filter={"property": "object", "value": "database"}).get("results", [])
    database_list = []
    for db in databases:
        # Remove "-" characters from the database ID
        clean_id = db["id"].replace("-", "")
        # Check if the database has a title
        if db["title"]:
            database_list.append({"name": db["title"][0]["plain_text"], "id": clean_id, "url": f"{workspace_url}{clean_id}?v=b"})
        else:
            # Assign a default name if the title is missing
            database_list.append({"name": "Untitled", "id": clean_id, "url": f"{workspace_url}{clean_id}?v=b"})
    return database_list

def save_to_excel(databases, db_excel_path):
    df = pd.DataFrame(databases, columns=["name", "id", "url"])
    # security-exempt: the next pipeline step reads this workbook back, so a cell keeps its exact text
    df.to_excel(db_excel_path, index=False, engine='openpyxl')

if __name__ == "__main__":
    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")

    # Load the parameters from the text file
    params_file_path = DEFAULT_PARAMS_FILE
    params = read_params_from_txt_file(params_file_path)

    # Authenticate
    notion = Client(auth=require_notion_api_token())

    # Get the Excel file path and the Notion workspace URL
    db_excel_path = params['db_excel_path']
    workspace_url = params['workspace_url']

    databases = get_database_list()
    save_to_excel(databases, db_excel_path)
    log.info("Databases saved to %s", db_excel_path)
