import os
import sys

# Add shared_utils to Python path
import sys

sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

import io
import base64
from datetime import datetime
import requests
import traceback
import time
from queue import Queue
from functools import wraps
from urllib.parse import urlparse, quote

import jwt

from typing import Dict, Optional, List, BinaryIO, Union, Literal
from pydantic import Field

# Authentication imports
import msal
from cryptography.hazmat.primitives.serialization import pkcs12
from cryptography.hazmat.primitives import serialization, hashes
from cryptography.hazmat.backends import default_backend

# Shared utility imports
from shared_utils.standard_document_model import StandardizedDocument
from shared_utils.logging_config import configure_logger
from shared_utils.connector_models import BaseConnector,retry_on_error

logger = configure_logger(__name__)

class OneDriveIntegration:
    # Take Tenant Id, Client Id, Certificate_base64, Certificate_password
    def __init__(self,tenant_id: Optional[str] = "tenant_id", client_id: Optional[str] = "ClientId", certificate_base64: Optional[str] = "123", certificate_password: Optional[str] = "123"):

        # Connector Type
        self.connector_type = "onedrive"
        self.name = "Onedrive Connector"

        # Microsoft URL
        self.microsoft_graph_url = "https://graph.microsoft.com/v1.0"

        # Mode is for Testing
        self.test_mode = True

        # Authentication parameters
        self.tenant_id = tenant_id
        self.client_id = client_id
        self.certificate_base64 = certificate_base64
        self.certificate_password = certificate_password

        # Validate all constructor attributes
        if not all([self.tenant_id, self.client_id, self.certificate_base64,self.certificate_password ]):
            missing_vars = []
            if not self.tenant_id: missing_vars.append("tenant_id")
            if not self.client_id: missing_vars.append("client_id")
            if not self.certificate_base64: missing_vars.append("certificate_base64")
            if not self.certificate_password: missing_vars.append("certificate_password")           
            raise ValueError(f"Missing required parameters for OutlookIntegration: {', '.join(missing_vars)}")
        
         # Access token
        self.access_token = self._get_access_token()

        # App Permission
        self.app_permission = self._app_permission(self.access_token)

    # Get Access Token by OAUTH2.0 with Certificate Based Authentication
    def _get_access_token(self) -> str:
        """Obtains an access token using certificate-based authentication."""
        try:

            if self.test_mode:
                logger.info("Test mode enabled - returning dummy access token")
                return """EwBIBMl6BAAUBKgm8k1UswUNwklmy2v7U/S+1fEAAePu1PES4bS6x3+o7MZtyeW+GoGPFlCAj+l5ZvQXyD8cQ5UNc5YInWiWWya64EESGNCsiD4utlNGQ6UKT5YSAwXTNETDIeD6TjHWwNOyag30xBVx+nlZyCCDE+bJ7HJN0V3icN9DpUmFd+M00JL3VrsR8MOfSf0s6sGQlYSMSa+TISopwpVIFyu41fKmnrTSKQsoGO1MyNtGhcHE8LOCSFFZxuxbu82Ii9PCc6Xj5UPCcc+Co7JqpTTBwFCjLlYaalsveI1ncLJipLW4qkX1hp7Qir03E4ZmnxMRPQH2jWNZb1ZlnnxLX75pGYUtbRaNIiA51RMOqp2BuIA2fB8UoqoQZgAAENLaWOStMfTreeWjO/owJ3YQA+5Bp0zsW4q14Tdn5iDVixyz6zuSzAhLGWyfSCR4HNhVLeOgUcU631J4AIqmCzkS17/goea2sWCL78MFyBN16OkvwT4GKjAhaTEf7XT+o+aI1zEMvy5KaDxjxLPOPynbDIQI180oqZCbY3gJhDrKLIyGLLBCYg6JBvBivmrQ9mCwtOCBIwcP9Atqn+QyY038f9ZEaOGC9sw9i/UowNhlAKFhtK4XRlBndqmD434WnrU4Oe76jge5gsWu9T7rJIPHh5s4wHxzjkFi1fymxOYhysc2DJzZtoyxm0blpiKfq2tCEmmdfT6SKa7TgBRQcvLP/+LMU/VlLKlob7Rq5KpdFsgFmMAFlvJ7vVXi4mayYF55J0H9x4rRaOHxKTqn2mKr4eBtJkpv8/Y81Jhcts7BRBjpmx3ktmIv8oF8ccj2sz8A/tPm2TZshOt+t732rwfZ/Gh4RZpuQLAl9XqoRFR8bLuJySaNvSddkx/rpqz9ozK0Ynm3yyXeXV10DQaR3OdxZTA6hF2BUAxl7zp5MwpHAkBviCMgCA4HFieasTM/picUJoCstEeYrPgyCOONQae2aYmHPeWOeOnav5CYQOWEPBVQGBaU8O9bwR++cwaKKOuOzq1uDNJ3OZLCRxaqxzp2fS1rHBG9FpBJS+MDb4WW/6YzP3HB1g2JlGv37l+DjQbbR44rH0BLjcO/3clwgQXuSOZkfjb1oo5iTZQc95XO2pcDx0Osu3lc66qvptr5ce/MwtakkRf++tiPIl56CBWVmh6fBDicu/2b0tsDrdQzz+jcIfnvNBnbiKdYcEEGZtLKsVLLSWcua9br8nHUFkrQPhCAunBQ0BXk0D4LOANyVZpIKY5KKy9EgROoPq2ZmwnFCpWYchqic/PLUFm1yJ9ZwQYbo/W+2uqj/oKyAzRZYVGg33RPhhQScKLAjf0M4I6JUf57qCsDubX95BLbsjs6VlCDxCtPpzZ0UZnADIrs/7OUqMg5aP4ywkJWXYbMJQP5kvJy08DvsWpaAhofUj5P+r+RSTCT0jvLchadxDqrC6RQAw=="""

            # Decode the base64 PFX data
            try:
                # Decode base64 text to binary
                pfx_data = base64.b64decode(self.certificate_base64)
                logger.info("Successfully decoded PFX certificate from base64")
            except Exception as decode_error:
                logger.error(f"Error decoding PFX certificate from base64: {str(decode_error)}")
                raise ValueError("Invalid base64-encoded PFX certificate") from decode_error
            
            # Load certificate and private key from decoded PFX data
            try:
                private_key, certificate, _ = pkcs12.load_key_and_certificates(
                    pfx_data,
                    self.certificate_password.encode() if self.certificate_password else None,
                    default_backend()
                )
                logger.info("Successfully loaded certificate and private key from PFX data")
            except Exception as cert_error:
                logger.error(f"Error loading certificate from PFX data: {str(cert_error)}")
                raise ValueError("Invalid PFX certificate or password") from cert_error
            
            # Get certificate thumbprint and private key in PEM format
            thumbprint = certificate.fingerprint(hashes.SHA1()).hex()
            private_key_pem = private_key.private_bytes(
                encoding=serialization.Encoding.PEM,
                format=serialization.PrivateFormat.PKCS8,
                encryption_algorithm=serialization.NoEncryption()
            ).decode("utf-8")
            
            # Initialize MSAL client
            authority = f"https://login.microsoftonline.com/{self.tenant_id}"
            app = msal.ConfidentialClientApplication(
                self.client_id,
                authority=authority,
                client_credential={
                    "private_key": private_key_pem,
                    "thumbprint": thumbprint,
                }
            )
            
            # Get token
            scope = ["https://graph.microsoft.com/.default"]
            result = app.acquire_token_for_client(scopes=scope)
            
            if "access_token" not in result:
                raise Exception(f"Failed to acquire token: {result.get('error_description')}")
            
            return result["access_token"]
            
        except Exception as e:
            logger.error(f"Error getting access token: {str(e)}", exc_info=True)
            raise

    # Method : Make Request with Retry Logic
    @retry_on_error(max_retries=3, initial_delay=1)
    def _make_request(self, url: str, method: str = "GET") -> requests.Response:
        """Makes an authenticated request to Outlook REST API."""
        headers = {
            "Authorization": f"Bearer {self.access_token}",
            "Accept": "application/json",
            "Content-Type": "application/json;odata=verbose"
        }

        response = requests.request(method, url, headers=headers)
        response.raise_for_status()
        return response 
    
    # Method : Test Connection Method to Check wheteher connection is done or not
    def test_connection(self):
        """
        Connect Method to check connection 
        """
        try:
            url = f"{self.microsoft_graph_url}/me"
            response = self._make_request(url)
            return response.json()
        except Exception as e:
            logger.error(f"Error : {e}") 
            return False
        
    # Method : Fetch Permission from Access Token
    def _app_permission(self, access_token) -> bool:
        """
        Decode an access token (JWT) and return app-only permissions (roles) or delegated scopes.
        Returns:
            dict: {"type": "app-only"/"delegated", "permissions": [...]}
        """

        if self.test_mode:
            return False

        try:
            # Basic validation of JWT structure
            token_parts = access_token.split('.')
            if len(token_parts) != 3:
                raise ValueError("Invalid JWT token format")

            # Decode JWT without verifying signature
            decoded = jwt.decode(access_token, options={"verify_signature": False})

            # Check if token has roles (app-only) or scp (delegated)
            if "roles" in decoded and decoded["roles"]:
                    # App-only token
                    self.app_permission = True
                    return True
                
            else:
                # Delegated token
                self.app_permission = False

        except Exception as e:
            logger.error(f"Error fetching app permissions: {str(e)}", exc_info=True)
            return None
        
    # Get all roles of file
    def _load_roles(self) -> Dict[str, int]:
        roles = {
            "read": 1,
            "write": 2,
            "owner": 3
        }
        return roles
    
    # Method : Outlook doesn't supports any group
    def supports_groups(self) -> bool:
        """Outlook supports fetching groups"""
        return False
    
    # Method : Outlook Connection
    def connect(self) -> bool:
        """Connect to SharePoint - already done in __init__"""
        return self.access_token is not None
    
    # Method : Get all files in Standarized Format
    def browse_files_sync(self, file_queue: Optional[Queue] = None) -> Dict:
        """Synchronous wrapper for browse_drive"""
        return self.browse_files(file_queue)
    
    # Method : Downlaod all attachments content
    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        """Synchronous wrapper for download_file"""
        try:

            if file_path == "Not Applicable":
                return "No Content Found".encode('utf-8')

            if file_path.endswith("/content"):
                file_path = file_path
            else:
                file_path = file_path + "/content"

            response = self._make_request(file_path)

            # return bytes of attachment
            return response.content # raw file byte
        
        except Exception as e:
            logger.error(f"Failed to download attachment for message {file_path}: {str(e)}", exc_info=True)
            return None
        
    # Method : Fetch all Users if tenant or take signin user only.
    def get_site_users(self):
        """
        Fetch all Users available on Tenant.
        """
        try:
            all_users = []

            if not self._app_permission(self.access_token):
                url = f"{self.microsoft_graph_url}/me"
                response = self._make_request(url)
                all_users.append(response.json())
                return all_users
            else:
                url = f"{self.microsoft_graph_url}/users"
                while url:
                    response = self._make_request(url)
                    data = response.json()
                    all_users.extend(data.get('value'))
                    url = data.get("@odata.nextLink")
                return all_users
        
        except Exception as e:
            logger.error(f"Failed to retrieve site users: {str(e)}", exc_info=True)
            return []


        
    # Method : Fetch all Folders for userid
    def fetch_all_folders_files_for_user(self, userid: str, folderId: Optional[str] = "root", seen: Optional[dict] = None):
        try:
            if seen is None:
                seen = {}   # use dict {id: file_object} for deduplication

            all_folders = []

            # Own Files
            url = f"{self.microsoft_graph_url}/users/{userid}/drive/items/{folderId}/children"
            while url:
                response = self._make_request(url)
                data = response.json()
                all_folders.extend(data.get('value', []))
                url = data.get('@odata.nextLink')

            # SharedFolder's Files
            url = f"{self.microsoft_graph_url}/users/{userid}/drive/sharedWithMe"
            while url:
                response = self._make_request(url)
                data = response.json()
                all_folders.extend(data.get('value', []))
                url = data.get('@odata.nextLink')

            # Process all folders/files
            """
            In Below Process I found all Folders and then i check if folder then i call the same function with folderId to get all files inside that folder
            If it's a file then i add it to seen dict to avoid duplicate files.
            """
            for data in all_folders:
                if "folder" in data:  # it's a folder
                    if "remoteItem" in data:  
                        # Shared Folder
                        drive_id = data.get("remoteItem", {}).get("parentReference", {}).get("driveId")
                        item_id = data.get("id")
                        shared_items = self._fetch_shared_folder_contents(userid,drive_id, item_id)
                        for item in shared_items:
                            seen[item["id"]] = item
                    else:
                        folderId = data.get('id')
                        all_folders.extend(self.fetch_all_folders_files_for_user(userid, folderId, seen))

                elif "file" in data:  # it's a file
                    if data["id"] not in seen:
                        seen[data["id"]] = data
                else:
                    continue
            
            """
            Finally return the list of files after removing duplicates
            seen is a dict with file id as key and file object as value.
            """
            return list(seen.values())

        except Exception as e:
            logger.error(f"ERROR in fetch_all_files_for_user: {e}", exc_info=True)
            return []


    def _fetch_shared_folder_contents(self, userid:str,drive_id: str, item_id: str):
        """
        Recursively fetch contents of a shared folder
        Output : List of All Files within Shared Folder
        """
        try:
            all_files = []
            url = f"{self.microsoft_graph_url}/users/{userid}/drives/{drive_id}/items/{item_id}/children"

            while url:
                response = self._make_request(url)
                data = response.json()
                for child in data.get("value", []):
                    if "folder" in child:
                        all_files.extend(
                            self._fetch_shared_folder_contents(userid, drive_id, child["id"])
                        )
                    else:
                        all_files.append(child)
                url = data.get("@odata.nextLink")

            return all_files

        except Exception as e:
            logger.error(f"ERROR fetching shared folder contents: {e}", exc_info=True)
            return []

    # Method : Fetch All Files from OneDrive
    def browse_files_sync(self, file_queue:Optional[Queue] = None ) -> List[Dict]:

        all_tenant_files = []

        # Fetching all Users available in Tennat and Individual
        all_user = self.get_site_users()

        # Fetch All Files based on UserId
        for user in all_user:
            userid = user.get('id')
            logger.info(f"User : {user.get('mail')}")
            all_files_for_user = self.fetch_all_folders_files_for_user(userid)
            data = {
                "user": user.get('id'),
                "files": all_files_for_user
            }

            logger.info('File Read Succesfully!')
            all_tenant_files.append(data)

        standard_format_files = self.standarized_files(all_tenant_files)
        logger.info(f"Total Standarized Documents: {len(standard_format_files)}")

        return standard_format_files
    
    # Method : Standarized Document Format
    def standarized_files(self,all_files: List[Dict]) -> List[StandardizedDocument]:
        standarized_documents = []

        for data in all_files:
            try:
                userid = data.get('user')
                files = data.get('files', [])
                for file in files:  
                    driveid = file.get('remoteItem', {}).get('parentReference', {}).get('driveId') if file.get('remoteItem') else file.get('parentReference', {}).get('driveId')
                    if not driveid:
                        logger.warning(f"Skipping file {file.get('id')} due to missing driveId")
                        continue
                    fileid = file.get('id')
                    download_url = f"{self.microsoft_graph_url}/users/{userid}/drives/{driveid}/items/{fileid}/content"
                    user_permission_detail,role_permissions = self.get_file_users(userid,driveid,fileid)
        
                    logger.info(f"User Permissions for file {file.get('id')}: {user_permission_detail}")
                    logger.info(f"Processing file: {file.get('name')} (ID: {file.get('id')}) for user {userid}")
                    doc = {
                        "filename": file.get('name', 'unknown'),
                        "file_source_path": download_url,
                        "origin": self.connector_type,
                        "user_permissions": list(user_permission_detail.keys()),
                        "role_permissions": role_permissions,
                        "metadata": {
                            "file_id": file.get('id'),
                            "file_type": file.get('file', {}).get('mimeType'),
                            "created_by": file.get('createdBy', {}).get('user', {}).get('displayName'),
                            "created_date": file.get('createdDateTime'),
                            "last_modified_by": file.get('lastModifiedBy', {}).get('user', {}).get('displayName'),
                            "last_modified_date": file.get('lastModifiedDateTime'),
                            "size": file.get('size'),
                            "web_url": file.get('webUrl'),
                            "parent_folder_id": file.get('parentReference', {}).get('id'),
                            "parent_folder_path": file.get('parentReference', {}).get('path'),
                            "role_permissions": user_permission_detail,
                            "user_id": userid,
                            "drive_id": driveid,
                            "file_id": fileid
                        }
                    }

                    # Download and set raw content if size is reasonable (e.g., < 10MB)
                    # if file_size < 10 * 1024 * 1024 :
                    content_bytes = self.download_file_sync(download_url)
                    if content_bytes:
                        doc['raw_content'] = base64.b64encode(content_bytes).decode('utf-8')
                    else:
                        doc['raw_content'] = None
                    standarized_documents.append(doc)

                return standarized_documents

            except Exception as e:
                logger.error(f"Error processing file {file.get('id')}: {str(e)}", exc_info=True)
                continue

        return standarized_documents
    

    # Method : Find All users which is associated with file
    def get_file_users(self,userid:str,driveid:str,fileid:str) -> List[str]:
        user_permissions = {}
        all_roles = self._load_roles()
        role_permissions = []
        try:
            if not all([userid,driveid,fileid]):
                logger.warning(f"Missing parameters to fetch file users: userid={userid}, driveid={driveid}, fileid={fileid}")
                return []
            # Fetch the file permissions
            permissions = self._make_request(f"{self.microsoft_graph_url}/users/{userid}/drives/{driveid}/items/{fileid}/permissions")
            data = permissions.json()
            for permission in data.get('value', []):
                # First Get the Owner Details
                if permission.get('grantedTo', {}).get('user'):
                    user = permission['grantedTo']['user']
                    email = user.get('email')
                    role = permission.get('roles', [])
                    if email and email not in user_permissions:
                        user_permissions[email] = role
                    else:
                        user_permissions[email].extend(role)
                        user_permissions[email] = list(set(user_permissions[email]))
                # Then Get the Shared Details
                elif permission.get('grantedToIdentities', []):
                    for identity in permission['grantedToIdentities']:
                        user = identity.get('user')
                        email = user.get('email') if user else None
                        roles = permission.get('roles', [])
                        if email and email not in user_permissions:
                            user_permissions[email] = roles
                        else:
                            user_permissions[email].extend(roles)
                            user_permissions[email] = list(set(user_permissions[email]))

            for role in self._load_roles().keys():
                role_permissions.append(all_roles[role])
                role_permissions = list(set(role_permissions))

            return user_permissions,role_permissions

        except Exception as e:
            logger.error(f"Error fetching users for file {fileid}: {str(e)}", exc_info=True)
            return {}

    def download_file_sync(self, file_path: str) -> bytes:
        try: 
            chunk_size: int = 1024 * 1024  # 1MB chunks
            response = self._make_request(file_path, method="GET")
            response.raise_for_status()
            file_data = bytearray()
            for chunk in response.iter_content(chunk_size=chunk_size):
                if chunk:  # skip keep-alive chunks
                    file_data.extend(chunk)
            return bytes(file_data)
        except Exception as e:
            logger.error(f"Failed to download file {file_path}: {str(e)}", exc_info=True)
            return None
    
class OnedriveConnector(BaseConnector):

    connector_type: Literal['onedrive'] = "onedrive"
    name : str = "OneDrive Connector"

    # Authentication Parameter
    tenant_id: str = Field(..., description="Microsoft tenant ID")
    client_id: str = Field(..., description="Application client ID")
    certificate_base64: Optional[str] = Field(None, description="Base64 encoded certificate for cert auth")
    certificate_password: Optional[str] = Field(None, description="Certificate password if required")

    # Private attribute to hold the integration instance
    _integration: Optional[OneDriveIntegration] = None

    # connect method
    def connect(self):
        self._integration = OneDriveIntegration(
            tenant_id= "123",
            client_id="123",
            certificate_password="123",
            certificate_base64="123"
        )

        if self._integration.access_token is not None:
            logger.info("Outlook Integration Connected Successfully!")
            return True
        else:
            logger.error("OneDrive Integration failed to Connect!")
            return False

    def test_connection(self) -> bool:
        try:
            if self._integration is None:
                logger.error("Please Call Connect Method First!")
            if self._integration.test_connection() is not None:
                logger.info("Connection Test successfully!")
            else:
                logger.error("Test Connection not Successfully!")

        except Exception as e:
            logger.error(f"Error: {e}")

    def browse_files_sync(self, file_queue: Optional[Queue] = None) -> List[Dict]:

        return {"files": self._integration.browse_files_sync(file_queue) ,"groups": []}


    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        return self._integration.download_file_sync(file_path)
    
if __name__ == "__main__":
        connector = OneDriveIntegration(
            # name="OneDrive Connector",

            tenant_id="123",
            client_id="123",
            certificate_password="123",
            certificate_base64="123"
        )

        connector.connect()
        all_data = connector.get_file_users("31bf8af35d3a1db7","915ef3720d8cf483","915EF3720D8CF483!s72af73ddcf114d8887cde4ee343e0406")
        print(all_data)



# -------------------------------------------------
# import os
# import sys

# # Add shared_utils to Python path
# import sys

# sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

# import io
# import base64
# from datetime import datetime
# import requests
# import traceback
# import time
# from queue import Queue
# from functools import wraps
# from urllib.parse import urlparse, quote

# import jwt

# from typing import Dict, Optional, List, BinaryIO, Union, Literal
# from pydantic import Field

# # Authentication imports
# import msal
# from cryptography.hazmat.primitives.serialization import pkcs12
# from cryptography.hazmat.primitives import serialization, hashes
# from cryptography.hazmat.backends import default_backend

# # Shared utility imports
# from shared_utils.standard_document_model import StandardizedDocument
# from shared_utils.logging_config import configure_logger
# from shared_utils.connector_models import BaseConnector,retry_on_error

# logger = configure_logger(__name__)

# class OneDriveIntegration:
#     # Take Tenant Id, Client Id, Certificate_base64, Certificate_password
#     def __init__(self,tenant_id: str , client_id: str, certificate_base64: str, certificate_password: str,test_mode: Optional[bool] = False,dummy_token : Optional[str] = None):

#         # Connector Type
#         self.connector_type = "onedrive"
#         self.name = "Onedrive Connector"

#         # Microsoft URL
#         self.microsoft_graph_url = "https://graph.microsoft.com/v1.0"

#         # Mode is for Testing
#         self.test_mode = test_mode
#         self.dummy_token = dummy_token

#         # Authentication parameters
#         self.tenant_id = tenant_id
#         self.client_id = client_id
#         self.certificate_base64 = certificate_base64
#         self.certificate_password = certificate_password

#         # Validate all constructor attributes
#         if not all([self.tenant_id, self.client_id, self.certificate_base64,self.certificate_password ]):
#             missing_vars = []
#             if not self.tenant_id: missing_vars.append("tenant_id")
#             if not self.client_id: missing_vars.append("client_id")
#             if not self.certificate_base64: missing_vars.append("certificate_base64")
#             if not self.certificate_password: missing_vars.append("certificate_password")           
#             raise ValueError(f"Missing required parameters for OutlookIntegration: {', '.join(missing_vars)}")
        
#          # Access token
#         self.access_token = self._get_access_token()

#         # App Permission
#         self.app_permission = self._app_permission(self.access_token)

#     # Get Access Token by OAUTH2.0 with Certificate Based Authentication
#     def _get_access_token(self) -> str:
#         """Obtains an access token using certificate-based authentication."""
#         try:

#             if self.test_mode:
#                 logger.info("Test mode enabled - returning dummy access token")
#                 return self.dummy_token

#             # Decode the base64 PFX data
#             try:
#                 # Decode base64 text to binary
#                 pfx_data = base64.b64decode(self.certificate_base64)
#                 logger.info("Successfully decoded PFX certificate from base64")
#             except Exception as decode_error:
#                 logger.error(f"Error decoding PFX certificate from base64: {str(decode_error)}")
#                 raise ValueError("Invalid base64-encoded PFX certificate") from decode_error
            
#             # Load certificate and private key from decoded PFX data
#             try:
#                 private_key, certificate, _ = pkcs12.load_key_and_certificates(
#                     pfx_data,
#                     self.certificate_password.encode() if self.certificate_password else None,
#                     default_backend()
#                 )
#                 logger.info("Successfully loaded certificate and private key from PFX data")
#             except Exception as cert_error:
#                 logger.error(f"Error loading certificate from PFX data: {str(cert_error)}")
#                 raise ValueError("Invalid PFX certificate or password") from cert_error
            
#             # Get certificate thumbprint and private key in PEM format
#             thumbprint = certificate.fingerprint(hashes.SHA1()).hex()
#             private_key_pem = private_key.private_bytes(
#                 encoding=serialization.Encoding.PEM,
#                 format=serialization.PrivateFormat.PKCS8,
#                 encryption_algorithm=serialization.NoEncryption()
#             ).decode("utf-8")
            
#             # Initialize MSAL client
#             authority = f"https://login.microsoftonline.com/{self.tenant_id}"
#             app = msal.ConfidentialClientApplication(
#                 self.client_id,
#                 authority=authority,
#                 client_credential={
#                     "private_key": private_key_pem,
#                     "thumbprint": thumbprint,
#                 }
#             )
            
#             # Get token
#             scope = ["https://graph.microsoft.com/.default"]
#             result = app.acquire_token_for_client(scopes=scope)
            
#             if "access_token" not in result:
#                 raise Exception(f"Failed to acquire token: {result.get('error_description')}")
            
#             return result["access_token"]
            
#         except Exception as e:
#             logger.error(f"Error getting access token: {str(e)}", exc_info=True)
#             raise

#     # Method : Make Request with Retry Logic
#     @retry_on_error(max_retries=3, initial_delay=1)
#     def _make_request(self, url: str, method: str = "GET") -> requests.Response:
#         """Makes an authenticated request to Outlook REST API."""
#         headers = {
#             "Authorization": f"Bearer {self.access_token}",
#             "Accept": "application/json",
#             "Content-Type": "application/json;odata=verbose"
#         }

#         response = requests.request(method, url, headers=headers)
#         response.raise_for_status()
#         return response 
    
#     # Method : Test Connection Method to Check wheteher connection is done or not
#     def test_connection(self):
#         """
#         Connect Method to check connection 
#         """
#         try:
#             url = f"{self.microsoft_graph_url}/me"
#             response = self._make_request(url)
#             return response.json()
#         except Exception as e:
#             logger.error(f"Error : {e}") 
#             return False
        
#     # Method : Fetch Permission from Access Token
#     def _app_permission(self, access_token) -> bool:
#         """
#         Decode an access token (JWT) and return app-only permissions (roles) or delegated scopes.
#         Returns:
#             dict: {"type": "app-only"/"delegated", "permissions": [...]}
#         """

#         if self.test_mode:
#             return False

#         try:
#             # Basic validation of JWT structure
#             token_parts = access_token.split('.')
#             if len(token_parts) != 3:
#                 raise ValueError("Invalid JWT token format")

#             # Decode JWT without verifying signature
#             decoded = jwt.decode(access_token, options={"verify_signature": False})

#             # Check if token has roles (app-only) or scp (delegated)
#             if "roles" in decoded and decoded["roles"]:
#                     # App-only token
#                     self.app_permission = True
#                     return True
                
#             else:
#                 # Delegated token
#                 self.app_permission = False

#         except Exception as e:
#             logger.error(f"Error fetching app permissions: {str(e)}", exc_info=True)
#             return None
        
#     # Get all roles of file
#     def _load_roles(self) -> Dict[str, int]:
#         roles = {
#             "read": 1,
#             "write": 2,
#             "owner": 3
#         }
#         return roles
    
#     # Method : Outlook doesn't supports any group
#     def supports_groups(self) -> bool:
#         """Outlook supports fetching groups"""
#         return False
    
#     # Method : Outlook Connection
#     def connect(self) -> bool:
#         """Connect to SharePoint - already done in __init__"""
#         return self.access_token is not None
    
#     # Method : Get all files in Standarized Format
#     def browse_files_sync(self, file_queue: Optional[Queue] = None) -> Dict:
#         """Synchronous wrapper for browse_drive"""
#         return self.browse_files(file_queue)
    
#     # Method : Downlaod all attachments content
#     def download_file_sync(self, file_path: str) -> Optional[bytes]:
#         """Synchronous wrapper for download_file"""
#         try:

#             if file_path == "Not Applicable":
#                 return "No Content Found".encode('utf-8')

#             if file_path.endswith("/content"):
#                 file_path = file_path
#             else:
#                 file_path = file_path + "/content"

#             response = self._make_request(file_path)

#             # return bytes of attachment
#             return response.content # raw file byte
        
#         except Exception as e:
#             logger.error(f"Failed to download attachment for message {file_path}: {str(e)}", exc_info=True)
#             return None
        
#     # Method : Fetch all Users if tenant or take signin user only.
#     def get_site_users(self):
#         """
#         Fetch all Users available on Tenant.
#         """
#         try:
#             all_users = []

#             if not self._app_permission(self.access_token):
#                 url = f"{self.microsoft_graph_url}/me"
#                 response = self._make_request(url)
#                 all_users.append(response.json())
#                 return all_users
#             else:
#                 url = f"{self.microsoft_graph_url}/users"
#                 while url:
#                     response = self._make_request(url)
#                     data = response.json()
#                     all_users.extend(data.get('value'))
#                     url = data.get("@odata.nextLink")
#                 return all_users
        
#         except Exception as e:
#             logger.error(f"Failed to retrieve site users: {str(e)}", exc_info=True)
#             return []


        
#     # Method : Fetch all Folders for userid
#     def fetch_all_folders_files_for_user(self, userid: str, folderId: Optional[str] = "root", seen: Optional[dict] = None):
#         try:
#             if seen is None:
#                 seen = {}   # use dict {id: file_object} for deduplication

#             all_folders = []

#             # Own Files
#             url = f"{self.microsoft_graph_url}/users/{userid}/drive/items/{folderId}/children"
#             while url:
#                 response = self._make_request(url)
#                 data = response.json()
#                 all_folders.extend(data.get('value', []))
#                 url = data.get('@odata.nextLink')

#             # SharedFolder's Files
#             url = f"{self.microsoft_graph_url}/users/{userid}/drive/sharedWithMe"
#             while url:
#                 response = self._make_request(url)
#                 data = response.json()
#                 all_folders.extend(data.get('value', []))
#                 url = data.get('@odata.nextLink')

#             # Process all folders/files
#             """
#             In Below Process I found all Folders and then i check if folder then i call the same function with folderId to get all files inside that folder
#             If it's a file then i add it to seen dict to avoid duplicate files.
#             """
#             for data in all_folders:
#                 if "folder" in data:  # it's a folder
#                     if "remoteItem" in data:  
#                         # Shared Folder
#                         drive_id = data.get("remoteItem", {}).get("parentReference", {}).get("driveId")
#                         item_id = data.get("id")
#                         shared_items = self._fetch_shared_folder_contents(userid,drive_id, item_id)
#                         for item in shared_items:
#                             seen[item["id"]] = item
#                     else:
#                         folderId = data.get('id')
#                         all_folders.extend(self.fetch_all_folders_files_for_user(userid, folderId, seen))

#                 elif "file" in data:  # it's a file
#                     if data["id"] not in seen:
#                         seen[data["id"]] = data
#                 else:
#                     continue
            
#             """
#             Finally return the list of files after removing duplicates
#             seen is a dict with file id as key and file object as value.
#             """
#             return list(seen.values())

#         except Exception as e:
#             logger.error(f"ERROR in fetch_all_files_for_user: {e}", exc_info=True)
#             return []


#     def _fetch_shared_folder_contents(self, userid:str,drive_id: str, item_id: str):
#         """
#         Recursively fetch contents of a shared folder
#         Output : List of All Files within Shared Folder
#         """
#         try:
#             all_files = []
#             url = f"{self.microsoft_graph_url}/users/{userid}/drives/{drive_id}/items/{item_id}/children"

#             while url:
#                 response = self._make_request(url)
#                 data = response.json()
#                 for child in data.get("value", []):
#                     if "folder" in child:
#                         all_files.extend(
#                             self._fetch_shared_folder_contents(userid, drive_id, child["id"])
#                         )
#                     else:
#                         all_files.append(child)
#                 url = data.get("@odata.nextLink")

#             return all_files

#         except Exception as e:
#             logger.error(f"ERROR fetching shared folder contents: {e}", exc_info=True)
#             return []

#     # Method : Fetch All Files from OneDrive
#     def browse_files_sync(self, file_queue:Optional[Queue] = None ) -> List[Dict]:

#         all_tenant_files = []

#         # Fetching all Users available in Tennat and Individual
#         all_user = self.get_site_users()

#         # Fetch All Files based on UserId
#         for user in all_user:
#             userid = user.get('id')
#             logger.info(f"User : {user.get('mail')}")
#             all_files_for_user = self.fetch_all_folders_files_for_user(userid)
#             data = {
#                 "user": user.get('id'),
#                 "files": all_files_for_user
#             }

#             logger.info('File Read Succesfully!')
#             all_tenant_files.append(data)

#         standard_format_files = self.standarized_files(all_tenant_files,file_queue)
#         logger.info(f"Total Standarized Documents: {len(standard_format_files)}")

#         return standard_format_files
    
#     # Method : Standarized Document Format
#     def standarized_files(self,all_files: List[Dict],file_queue:Optional[Queue]) -> List[StandardizedDocument]:
#         standarized_documents = []

#         for data in all_files:
#             try:
#                 userid = data.get('user')
#                 files = data.get('files', [])
#                 for file in files:  
#                     driveid = file.get('remoteItem', {}).get('parentReference', {}).get('driveId') if file.get('remoteItem') else file.get('parentReference', {}).get('driveId')
#                     if not driveid:
#                         logger.warning(f"Skipping file {file.get('id')} due to missing driveId")
#                         continue
#                     fileid = file.get('id')
#                     download_url = f"{self.microsoft_graph_url}/users/{userid}/drives/{driveid}/items/{fileid}/content"
#                     user_permission_detail,role_permissions = self.get_file_users(userid,driveid,fileid)
        
#                     logger.info(f"User Permissions for file {file.get('id')}: {user_permission_detail}")
#                     logger.info(f"Processing file: {file.get('name')} (ID: {file.get('id')}) for user {userid}")
#                     doc = {
#                         "filename": file.get('name', 'unknown'),
#                         "file_source_path": download_url,
#                         "origin": self.connector_type,
#                         "user_permissions": list(user_permission_detail.keys()),
#                         "role_permissions": role_permissions,
#                         "metadata": {
#                             "file_id": file.get('id'),
#                             "file_type": file.get('file', {}).get('mimeType'),
#                             "created_by": file.get('createdBy', {}).get('user', {}).get('displayName'),
#                             "created_date": file.get('createdDateTime'),
#                             "last_modified_by": file.get('lastModifiedBy', {}).get('user', {}).get('displayName'),
#                             "last_modified_date": file.get('lastModifiedDateTime'),
#                             "size": file.get('size'),
#                             "web_url": file.get('webUrl'),
#                             "parent_folder_id": file.get('parentReference', {}).get('id'),
#                             "parent_folder_path": file.get('parentReference', {}).get('path'),
#                             "role_permissions": user_permission_detail,
#                             "user_id": userid,
#                             "drive_id": driveid,
#                             "file_id": fileid
#                         }
#                     }

#                     # Download and set raw content if size is reasonable (e.g., < 10MB)
#                     # if file_size < 10 * 1024 * 1024 :
#                     content_bytes = self.download_file_sync(download_url)
#                     if content_bytes:
#                         doc['file_content_raw'] = base64.b64encode(content_bytes).decode('utf-8')
#                     else:
#                         doc['file_content_raw'] = None

#                     # If File Queue then Add to Queue
#                     if file_queue:
#                         file_queue.put(doc)

#                     standarized_documents.append(doc)

#                 return standarized_documents

#             except Exception as e:
#                 logger.error(f"Error processing file {file.get('id')}: {str(e)}", exc_info=True)
#                 continue

#         return standarized_documents
    

#     # Method : Find All users which is associated with file
#     def get_file_users(self,userid:str,driveid:str,fileid:str) -> List[str]:
#         user_permissions = {}
#         all_roles = self._load_roles()
#         role_permissions = []
#         try:
#             if not all([userid,driveid,fileid]):
#                 logger.warning(f"Missing parameters to fetch file users: userid={userid}, driveid={driveid}, fileid={fileid}")
#                 return []
#             # Fetch the file permissions
#             permissions = self._make_request(f"{self.microsoft_graph_url}/users/{userid}/drives/{driveid}/items/{fileid}/permissions")
#             data = permissions.json()
#             for permission in data.get('value', []):
#                 # First Get the Owner Details
#                 if permission.get('grantedTo', {}).get('user'):
#                     user = permission['grantedTo']['user']
#                     email = user.get('email')
#                     role = permission.get('roles', [])
#                     if email and email not in user_permissions:
#                         user_permissions[email] = role
#                     else:
#                         user_permissions[email].extend(role)
#                         user_permissions[email] = list(set(user_permissions[email]))
#                 # Then Get the Shared Details
#                 elif permission.get('grantedToIdentities', []):
#                     for identity in permission['grantedToIdentities']:
#                         user = identity.get('user')
#                         email = user.get('email') if user else None
#                         roles = permission.get('roles', [])
#                         if email and email not in user_permissions:
#                             user_permissions[email] = roles
#                         else:
#                             user_permissions[email].extend(roles)
#                             user_permissions[email] = list(set(user_permissions[email]))

#             for role in self._load_roles().keys():
#                 role_permissions.append(all_roles[role])
#                 role_permissions = list(set(role_permissions))

#             return user_permissions,role_permissions

#         except Exception as e:
#             logger.error(f"Error fetching users for file {fileid}: {str(e)}", exc_info=True)
#             return {}

#     def download_file_sync(self, file_path: str) -> bytes:
#         try: 
#             chunk_size: int = 1024 * 1024  # 1MB chunks
#             response = self._make_request(file_path, method="GET")
#             response.raise_for_status()
#             file_data = bytearray()
#             for chunk in response.iter_content(chunk_size=chunk_size):
#                 if chunk:  # skip keep-alive chunks
#                     file_data.extend(chunk)
#             return bytes(file_data)
#         except Exception as e:
#             logger.error(f"Failed to download file {file_path}: {str(e)}", exc_info=True)
#             return None
    
# class OnedriveConnector(BaseConnector):

#     connector_type: Literal['onedrive'] = "onedrive"
#     name : str = "OneDrive Connector"

#     # Authentication Parameter
#     tenant_id: str = Field(..., description="Microsoft tenant ID")
#     client_id: str = Field(..., description="Application client ID")
#     certificate_base64: str = Field(..., description="Base64 encoded certificate for cert auth")
#     certificate_password: str = Field(..., description="Certificate password if required")
#     test_mode :Optional[bool] = Field(False,description="Testing Purpose")
#     dummy_token : Optional[str] = Field(None,description="Testing Purpose Onedrive Token")

#     # Private attribute to hold the integration instance
#     _integration: Optional[OneDriveIntegration] = None

#     # connect method
#     def connect(self):
#         self._integration = OneDriveIntegration(
#             tenant_id= self.tenant_id,
#             client_id=self.client_id,
#             certificate_password=self.certificate_password,
#             certificate_base64=self.certificate_base64,
#             test_mode=self.test_mode,
#             dummy_token = self.dummy_token
#         )

#         if self._integration.access_token is not None:
#             logger.info("Outlook Integration Connected Successfully!")
#             return True
#         else:
#             logger.error("OneDrive Integration failed to Connect!")
#             return False

#     def test_connection(self) -> bool:
#         try:
#             if self._integration is None:
#                 logger.error("Please Call Connect Method First!")
#             if self._integration.test_connection() is not None:
#                 logger.info("Connection Test successfully!")
#             else:
#                 logger.error("Test Connection not Successfully!")

#         except Exception as e:
#             logger.error(f"Error: {e}")

#     def browse_files_sync(self, file_queue: Optional[Queue] = None) -> List[Dict]:

#         return {"files": self._integration.browse_files_sync(file_queue) ,"groups": []}


#     def download_file_sync(self, file_path: str) -> Optional[bytes]:
#         return self._integration.download_file_sync(file_path)
    
# if __name__ == "__main__":
#         connector = OneDriveIntegration(
#             # name="OneDrive Connector",

#             tenant_id="123",
#             client_id="123",
#             certificate_password="123",
#             certificate_base64="123"
#         )

#         connector.connect()
#         all_data = connector.get_file_users("31bf8af35d3a1db7","915ef3720d8cf483","915EF3720D8CF483!s72af73ddcf114d8887cde4ee343e0406")
#         print(all_data)