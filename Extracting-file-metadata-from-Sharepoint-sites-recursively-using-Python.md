The following Python code enables you to recursively retrieve file metadata from every site within the SharePoint tenant and store the output in a CSV file.

# To accomplish this, you will need the following libraries:

* requests
* csv
* asyncio
* os
* logging
* HTTPAdapter
* Retry

# Microsoft Graph requirements:

Ensure that the app registration has sufficient privileges to read all SharePoint sites.

# To get started, you'll need to fill in a few parameters:

`# SharePoint Online URL`
`base_site_url = "https://<name>.sharepoint.com"`

`# Output CSV File`
`csv_file_path = "c:/example/file.csv"`

`# Credentials`
`client_id = "<client_id>"`
`client_secret = "<client_secret>"`
`tenant_id = "<tenant_id>"`

# Full code:

`import requests`
`import csv`
`import asyncio`
`import os`
`import logging`
`from requests.adapters import HTTPAdapter`
`from urllib3.util.retry import Retry`

`# Configure logging`
`logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')`

`# Configure session with retries`
`session = requests.Session()`
`retry_strategy = Retry(`
    `total=5,  # Total number of retries`
    `status_forcelist=[429, 500, 502, 503, 504],  # Retry on these status codes`
    `allowed_methods=["HEAD", "GET", "OPTIONS"],  # Retry on these methods`
    `backoff_factor=1  # Exponential backoff factor`
`)`
`adapter = HTTPAdapter(max_retries=retry_strategy, pool_connections=100, pool_maxsize=100)`
`session.mount("https://", adapter)`
`session.mount("http://", adapter)`

`# Function to fetch files recursively from a folder`
`async def fetch_files_recursive(folder_id, access_token, site_id, library_id, path="", site_url="", site_name=""):`
    `files_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives/{library_id}/items/{folder_id}/children"`
    `headers = {`
        `"Authorization": f"Bearer {access_token}",`
        `"Content-Type": "application/json"`
    `}`
    `logging.info(f"Fetching files from URL: {files_url}")`
    
    `try:`
        `response = await loop.run_in_executor(None, lambda: session.get(files_url, headers=headers))`
        `response.raise_for_status()`
    `except requests.exceptions.RequestException as e:`
        `logging.error(f"Failed to fetch files: {e}")`
        `return`
    
    `try:`
        `files_data = response.json()`
    `except requests.exceptions.JSONDecodeError as e:`
        `logging.error(f"JSON decode error: {e} - Response text: {response.text}")`
        `return`

    `if "value" in files_data:`
        `tasks = []`
        `for file_item in files_data["value"]:`
            `if "folder" in file_item and file_item["folder"] is not None:`
                `tasks.append(fetch_files_recursive(file_item["id"], access_token, site_id, library_id, path=f"{path}/{file_item['name']}", site_url=site_url, site_name=site_name))`
            `else:`
                `logging.info(f"File: {path}/{file_item['name']}")`
                `write_to_csv(path, file_item, site_url, site_name)`
        `await asyncio.gather(*tasks)`
    `else:`
        `logging.info("No files found in this folder.")`

`# Function to write file information to CSV`
`def write_to_csv(path, file_info, site_url, site_name):`
    `file_size = file_info.get("size", "")`
    `modified_by = file_info.get("lastModifiedBy", {}).get("user", {}).get("displayName", "")`
    `created_by = file_info.get("createdBy", {}).get("user", {}).get("displayName", "")`
    `file_extension = os.path.splitext(file_info.get("name", ""))[1]`
    `with open(csv_file_path, 'a', newline='', encoding='utf-8') as csvfile:`
        `csv_writer = csv.writer(csvfile)`
        `if csvfile.tell() == 0:`
            `csv_writer.writerow(["Filename", "FileExtension", "Path", "CreatedDateTime", "CreatedBy", "LastModifiedDateTime", "ModifiedBy", "FileSize", "SiteURL", "SiteName"])`
        `csv_writer.writerow([file_info.get("name", ""), file_extension, path, file_info.get("createdDateTime", ""), created_by, file_info.get("lastModifiedDateTime", ""), modified_by, file_size, site_url, site_name])`

`# SharePoint Online URL`
`base_site_url = "https://<name>.sharepoint.com"`

`# Output CSV File`
`csv_file_path = "c:/example/file.csv"`

`# Credentials`
`client_id = "<client_id>"`
`client_secret = "<client_secret>"`
`tenant_id = "<tenant_id>"`

`# Authenticate and get access token`
`token_url = f"https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"`
`data = {`
    `"client_id": client_id,`
    `"client_secret": client_secret,`
    `"grant_type": "client_credentials",`
    `"scope": "https://graph.microsoft.com/.default"`
`}`
`response = session.post(token_url, data=data)`
`if response.status_code != 200:`
    `logging.error(f"Failed to get access token: {response.status_code} - {response.text}")`
    `exit()`

`access_token = response.json()["access_token"]`

`# List sites`
`sites_url = "https://graph.microsoft.com/v1.0/sites?search=*"`
`headers = {`
    `"Authorization": f"Bearer {access_token}",`
    `"Content-Type": "application/json"`
`}`
`response = session.get(sites_url, headers=headers)`
`if response.status_code != 200:`
    `logging.error(f"Failed to list sites: {response.status_code} - {response.text}")`
    `exit()`

`sites_data = response.json()`

`async def main():`
    `for site in sites_data.get("value", []):`
        `site_id = site["id"]`
        `site_name = site["name"]`
        `site_url = site.get("webUrl", base_site_url)  # If webUrl is not present, use base_site_url`
        `logging.info(f"Site Name: {site_name}, Site ID: {site_id}, Site URL: {site_url}")`

        `# List libraries in the site`
        `libraries_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives"`
        `try:`
            `response = await loop.run_in_executor(None, lambda: session.get(libraries_url, headers=headers))`
            `response.raise_for_status()`
        `except requests.exceptions.RequestException as e:`
            `logging.error(f"Failed to list libraries: {e}")`
            `continue`
        
        `try:`
            `libraries_data = response.json()`
        `except requests.exceptions.JSONDecodeError as e:`
            `logging.error(f"JSON decode error: {e} - Response text: {response.text}")`
            `continue`

        `# Check if libraries_data contains the "value" key`
        `if "value" in libraries_data:`
            `# Iterate through libraries`
            `tasks = []`
            `for library in libraries_data["value"]:`
                `library_id = library["id"]`
                `library_name = library["name"]`
                `logging.info(f"  Library Name: {library_name}, Library ID: {library_id}")`

                `# Fetch files from the library recursively`
                `tasks.append(fetch_files_recursive("root", access_token, site_id, library_id, site_url=site_url, site_name=site_name))`
            `await asyncio.gather(*tasks)`
        `else:`
            `logging.info("No libraries found in this site.")`

`if __name__ == "__main__":`
    `loop = asyncio.get_event_loop()`
    `loop.run_until_complete(main())`
