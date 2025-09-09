from typing import Dict, Optional, List, BinaryIO, Union, Literal
import os
import io
import base64
from datetime import datetime
import requests
import traceback
import time
from queue import Queue
from functools import wraps
from urllib.parse import urlparse, quote
from pydantic import Field

# Authentication imports
import msal
from cryptography.hazmat.primitives.serialization import pkcs12
from cryptography.hazmat.primitives import serialization, hashes
from cryptography.hazmat.backends import default_backend

# Add shared_utils to Python path
import sys
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

# Choose between mock and real SQL based on environment
USE_MOCK_SQL = os.getenv('USE_MOCK_SQL', 'true').lower() == 'true'

if USE_MOCK_SQL:
    from shared_utils.MockSQLDatabaseUtils import save_role_to_db, save_roles_batch_to_db, get_roles_by_origin
else:
    # In production, this would import from the real SQLDatabaseUtils
    from shared_utils.SQLDatabaseUtils import save_role_to_db, save_roles_batch_to_db, get_roles_by_origin

from shared_utils.logging_config import configure_logger

# Get the logger for this module
logger = configure_logger(__name__)

def retry_on_error(max_retries=3, initial_delay=1):
    """Decorator for retrying operations that might fail due to network issues."""
    def decorator(func):
        @wraps(func)
        def wrapper(*args, **kwargs):
            delay = initial_delay
            last_exception = None
            
            for attempt in range(max_retries):
                try:
                    if attempt > 0:
                        logger.info(f"Retry attempt {attempt + 1} after {delay} seconds...")
                        time.sleep(delay)
                    return func(*args, **kwargs)
                except Exception as e:
                    last_exception = e
                    logger.error(f"Request failed: {str(e)}")
                    delay *= 2  # Exponential backoff
                    continue
            
            logger.error(f"Failed after {max_retries} attempts")
            raise last_exception
        return wrapper
    return decorator

class SharePointFileIntegration:    
    """Handles SharePoint integration using certificate-based authentication and REST API."""
    
    def __init__(self, site_url: str, folder_path: str, tenant_id: str, client_id: str, certificate_base64: str, certificate_password: Optional[str] = None):
        # Assign configuration directly from parameters
        self.tenant_id = tenant_id
        self.client_id = client_id
        self.certificate_base64 = certificate_base64
        self.certificate_password = certificate_password or ""
        self.site_url = site_url
        self.folder_path = folder_path
        
        # Validate required configuration
        if not all([self.tenant_id, self.client_id, self.certificate_base64, self.site_url]):
            missing_vars = []
            if not self.tenant_id: missing_vars.append("tenant_id")
            if not self.client_id: missing_vars.append("client_id")
            if not self.certificate_base64: missing_vars.append("certificate_base64")
            if not self.site_url: missing_vars.append("site_url")
            raise ValueError(f"Missing required parameters for SharePointFileIntegration: {', '.join(missing_vars)}")
        
        # Initialize access token
        self.access_token = self._get_access_token()
        self._test_connection()
        
        # Get user mapping for permission translation
        self.user_email_map = self._build_user_email_map()
        
        # Get existing roles from database (skip if database not available)
        try:
            self.existing_roles = self._load_existing_roles()
        except Exception as e:
            logger.warning(f"Could not load existing roles from database, proceeding without: {e}")
        self.existing_roles = {}
        
        # Build a cache of group IDs to avoid repeated database calls
        self.role_id_cache = {}
        
        # Connector type for compatibility
        self.connector_type = "sharepoint"
        self.name = f"SharePoint - {site_url}"

    def supports_groups(self) -> bool:
        """SharePoint supports fetching groups"""
        return True
    
    def connect(self) -> bool:
        """Connect to SharePoint - already done in __init__"""
        return self.access_token is not None
    
    def browse_files_sync(self, file_queue: Optional[Queue] = None) -> Dict:
        """Synchronous wrapper for browse_drive"""
        return self.browse_drive(file_queue)
    
    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        """Synchronous wrapper for download_file"""
        return self.download_file(file_path)

    def _get_access_token(self) -> str:
        """Obtains an access token using certificate-based authentication."""
        try:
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
            scope = ["https://egzakta-my.sharepoint.com/.default"]
            result = app.acquire_token_for_client(scopes=scope)
            
            if "access_token" not in result:
                raise Exception(f"Failed to acquire token: {result.get('error_description')}")
            
            return result["access_token"]
            
        except Exception as e:
            logger.error(f"Error getting access token: {str(e)}", exc_info=True)
            raise

    @retry_on_error(max_retries=3, initial_delay=1)
    def _make_request(self, url: str, method: str = "GET") -> requests.Response:
        """Makes an authenticated request to SharePoint REST API."""
        headers = {
            "Authorization": f"Bearer {self.access_token}",
            "Accept": "application/json;odata=verbose",
            "Content-Type": "application/json;odata=verbose"
        }
        
        response = requests.request(method, url, headers=headers)
        response.raise_for_status()
        return response

    def _test_connection(self):
        """Tests the connection to SharePoint."""
        try:
            url = f"{self.site_url}/_api/web"
            response = self._make_request(url)
            data = response.json()
            logger.info(f"Successfully connected to SharePoint site: {data['d']['Title']}")
        except Exception as e:
            logger.error(f"Error connecting to SharePoint: {str(e)}", exc_info=True)
            raise

    def get_site_groups(self) -> List[str]:
        """Get all SharePoint groups defined in the site."""
        try:
            url = f"{self.site_url}/_api/web/sitegroups"
            response = self._make_request(url)
            data = response.json()
            
            # Extract just the group names from the results
            groups = []
            for group in data['d']['results']:
                group_name = group.get('Title')
                if group_name:
                    groups.append(group_name)
                    logger.info(f"Found SharePoint group: {group_name}")
            
            return groups
        except Exception as e:
            logger.error(f"Failed to retrieve site groups: {str(e)}", exc_info=True)
            return []

    def _build_user_email_map(self) -> Dict[str, str]:
        """Build a map of user names to email addresses."""
        user_email_map = {}
        users = self.get_site_users()
        
        for user in users:
            user_name = user.get('Title')
            user_email = user.get('Email')
            user_id = user.get('Id')
            
            # Only add users with valid names and emails
            if user_name and user_email:
                user_email_map[user_name] = user_email
            
        logger.info(f"Built user email map with {len(user_email_map)} entries")
        return user_email_map

    def _load_existing_roles(self) -> Dict[str, Dict]:
        """Load existing roles from the database."""
        try:
            # Get roles with 'sharepoint' origin from the database
            roles = get_roles_by_origin("sharepoint")
            
            # Create a map of role name to role data for quick lookup
            role_map = {role.get('name'): role for role in roles}
            logger.info(f"Loaded {len(role_map)} existing roles from database")
            return role_map
        except Exception as e:
            logger.error(f"Error loading existing roles from database: {str(e)}", exc_info=True)
        return {}

    def _ensure_group_exists(self, group_name: str) -> int:
        """
        Ensure the group exists in the database and return its ID.
        If it doesn't exist, create it.
        """
        # Check if we've already looked up this group in this session
        if group_name in self.role_id_cache:
            return self.role_id_cache[group_name]
            
        # Check if the group exists in our preloaded data
        if group_name in self.existing_roles:
            role_id = self.existing_roles[group_name].get('id')
            if role_id:
                self.role_id_cache[group_name] = role_id
                return role_id
                
        # Group doesn't exist or we don't have its ID, create it
        try:
            role_id = save_role_to_db(
                name=group_name,
                origin="sharepoint",
                description="SharePoint group found during file permission check",
                created_by="system"  # This will be converted to NULL in SQLDatabaseUtils
            )
            
            if role_id:
                # Update our cache
                self.role_id_cache[group_name] = role_id
                # Also update our existing roles map
                self.existing_roles[group_name] = {'id': role_id, 'name': group_name}
                logger.info(f"Created new role for group '{group_name}' with ID {role_id}")
                return role_id
            else:
                logger.error(f"Failed to get ID for new role '{group_name}'")
                return None
        except Exception as e:
            logger.error(f"Error ensuring group exists in database: {str(e)}", exc_info=True)
        return None

    def _get_file_permissions(self, file_path: str) -> Dict[str, List]:
        """
        Gets permissions for a file using REST API and separates them into user_permissions and role_permissions.
        
        Returns:
            Dict with 'user_permissions' and 'role_permissions' keys.
            user_permissions: List of email addresses of users with direct access.
            role_permissions: List of role IDs that have access.
        """
        try:
            # Encode the file path properly for the URL
            encoded_path = quote(file_path)
            url = f"{self.site_url}/_api/web/GetFileByServerRelativeUrl('{encoded_path}')/ListItemAllFields/RoleAssignments?$expand=Member,RoleDefinitionBindings"
            
            response = self._make_request(url)
            data = response.json()
            
            # Initialize separate permission lists
            user_permissions = []
            role_permissions = []
            
            # Process each permission assignment
            for assignment in data['d']['results']:
                member = assignment['Member']
                name = member.get('Title', member.get('LoginName'))
                    
                # Determine if this is a user or group
                member_type = member.get('PrincipalType', 0)
                
                # PrincipalType 1 = User, 4 = Security Group, 8 = SharePoint Group
                # See: https://learn.microsoft.com/en-us/previous-versions/office/sharepoint-server/ee542830(v=office.15)
                
                if member_type == 1:  # User
                    # Try to get the email for this user
                    if name in self.user_email_map:
                        user_permissions.append(self.user_email_map[name])
                    else:
                        # Fall back to the name if email not found
                        user_permissions.append(name)
                        logger.warning(f"User {name} not found in email map, using name as permission")
                        
                elif member_type in [4, 8]:  # Security Group or SharePoint Group
                    # Ensure the group exists in our database and get its ID
                    role_id = self._ensure_group_exists(name)
                    if role_id:
                        # Add the group NAME, not the ID
                        # The intake service will map names to IDs
                        role_permissions.append(name)
                    
            return {
                'user_permissions': user_permissions,
                'role_permissions': role_permissions
            }
            
        except Exception as e:
            logger.error(f"Error getting file permissions: {str(e)}", exc_info=True)
            return {'user_permissions': [], 'role_permissions': []}
        
    def browse_drive(self, file_queue: Optional[Queue] = None) -> Dict:
        """Browses the SharePoint drive using REST API."""
        start_time = time.time()
        files_processed = 0
        results = []
        
        try:
            logger.info(f"Starting SharePoint file sync from {self.site_url}...")
            
            # Get SharePoint groups and save them to the database right away
            groups = self.get_site_groups()
            logger.info(f"Found {len(groups)} SharePoint groups")
            
            # Save groups to database (skip if database not available)
            if groups:
                try:
                    logger.info(f"Saving {len(groups)} SharePoint groups as roles...")
                    save_roles_batch_to_db(
                        role_names=groups,
                        origin="sharepoint",
                        description="SharePoint group imported automatically",
                        created_by="system"
                    )
                    
                    # Refresh the roles from the database after adding new ones
                    self.existing_roles = self._load_existing_roles()
                except Exception as e:
                    logger.warning(f"Could not save groups to database, proceeding without: {e}")
            
            # Start recursive folder traversal from the root folder
            base_folder_path = f"/personal/app_egzakta_com/{self.folder_path}"
            files_processed = self._process_folder(base_folder_path, file_queue, results, files_processed, start_time)
            
            elapsed = time.time() - start_time
            logger.info(f"SharePoint sync completed: {files_processed} files found in {elapsed:.2f} seconds")
            
            # Return both files and groups
            return {
                "files": results,
                "groups": groups
            }
            
        except Exception as e:
            logger.error(f"Error browsing SharePoint: {str(e)}", exc_info=True)
            return {
                "files": results,
                "groups": []
            }
            
    def _process_folder(self, folder_path: str, file_queue: Optional[Queue], results: List[Dict], 
                        files_processed: int, start_time: float) -> int:
        """Recursively processes a folder and its subfolders."""
        try:
            # Get the folder contents
            encoded_path = quote(folder_path)
            
            # First process files in this folder
            files_url = f"{self.site_url}/_api/web/GetFolderByServerRelativeUrl('{encoded_path}')/Files"
            files_response = self._make_request(files_url)
            files_data = files_response.json()
            
            for file in files_data['d']['results']:
                try:
                    file_path = file['ServerRelativeUrl']
                    file_name = file['Name']
                    file_size = file.get('Length', 0)
                    
                    # Get SharePoint's unique file ID (GUID) - this is the proper unique identifier
                    sharepoint_unique_id = file.get('UniqueId')
                    
                    # Get permissions for the file
                    permissions = self._get_file_permissions(file_path)
                    
                    # Create a file info dictionary for the queue WITHOUT downloading the content
                    file_info = {
                        "name": file_name,
                        "path": file_path,
                        "url": self._construct_file_url(file_path),
                        "user_permissions": permissions['user_permissions'],
                        "role_permissions": permissions['role_permissions'],
                        "size": file_size,
                        "download_path": file_path,  # Store the path for later downloading
                        "content": None,  # We'll download the content during processing
                        "sharepoint_unique_id": sharepoint_unique_id  # SharePoint's unique GUID for this file
                    }
                    
                    results.append(file_info)
                    
                    # Add to the queue if it was provided
                    if file_queue is not None:
                        file_queue.put(file_info)
                    
                    files_processed += 1
                    
                    # Add throttling every 10 files
                    if files_processed % 10 == 0:
                        elapsed = time.time() - start_time
                        logger.info(f"Processed {files_processed} files in {elapsed:.2f} seconds")
                        time.sleep(0.5)  # Small delay to avoid throttling
                    
                except Exception as e:
                    logger.error(f"Error processing file {file.get('Name', 'unknown')}: {str(e)}", exc_info=True)
            
            # Then get and process all subfolders
            folders_url = f"{self.site_url}/_api/web/GetFolderByServerRelativeUrl('{encoded_path}')/Folders"
            folders_response = self._make_request(folders_url)
            folders_data = folders_response.json()
            
            for folder in folders_data['d']['results']:
                subfolder_path = folder['ServerRelativeUrl']
                # Skip processing the Forms folder which is a system folder
                if "forms" not in subfolder_path.lower():
                    logger.info(f"Processing subfolder: {subfolder_path}")
                    # Recursively process the subfolder
                    files_processed = self._process_folder(subfolder_path, file_queue, results, files_processed, start_time)
            
            return files_processed
                    
        except Exception as e:
            logger.error(f"Error processing folder {folder_path}: {str(e)}", exc_info=True)
            return files_processed
    
    def _construct_file_url(self, server_relative_url: str) -> str:
        """
        Constructs a proper file URL without duplicate path components.
        
        Args:
            server_relative_url: The server-relative URL of the file from SharePoint
            
        Returns:
            A properly formatted absolute URL to the file
        """
        # Extract domain part from site_url (e.g., "https://egzakta-my.sharepoint.com")
        domain_parts = self.site_url.split("/")
        domain = "/".join(domain_parts[0:3])  # Take https: + "" + domain part
        
        # Determine the base path from site_url without domain
        if len(domain_parts) > 3:
            base_path = "/".join(domain_parts[3:])
        else:
            base_path = ""
        
        # Remove base_path from the start of server_relative_url if it exists
        # First ensure both paths are properly formatted for comparison
        if base_path and not base_path.startswith("/"):
            base_path = "/" + base_path
        
        if server_relative_url.startswith(base_path):
            # If the server_relative_url already contains the base_path, don't duplicate it
            clean_path = server_relative_url
        else:
            # If the paths don't overlap, just use the server_relative_url as is
            clean_path = server_relative_url
        
        # Ensure the path starts with a slash
        if not clean_path.startswith("/"):
            clean_path = "/" + clean_path
        
        # Construct the final URL
        return f"{domain}{clean_path}"
    
    def download_file(self, file_path: str) -> Optional[bytes]:
        """
        Download file content from SharePoint using REST API.
        
        Args:
            file_path: The server-relative path to the file
            
        Returns:
            File content as bytes or None if download fails
        """
        try:
            # Encode the file path for URL
            encoded_path = quote(file_path)
            
            # Construct the download URL using SharePoint REST API
            download_url = f"{self.site_url}/_api/web/GetFileByServerRelativeUrl('{encoded_path}')/$value"
            
            # Make the request with authentication
            headers = {
                "Authorization": f"Bearer {self.access_token}",
                "Accept": "application/octet-stream"
            }
            
            response = requests.get(download_url, headers=headers)
            response.raise_for_status()
            
            logger.info(f"Successfully downloaded file: {file_path} ({len(response.content)} bytes)")
            return response.content
            
        except Exception as e:
            logger.error(f"Error downloading file {file_path}: {str(e)}", exc_info=True)
            return None


# Wrapper class that works with the connector models system
from shared_utils.connector_models import BaseConnector

class SharepointConnector(BaseConnector):
    """SharePoint connector that wraps SharePointFileIntegration"""
    connector_type: Literal["sharepoint"] = "sharepoint"
    
    # Authentication parameters
    tenant_id: str = Field(..., description="Microsoft tenant ID")
    client_id: str = Field(..., description="Application client ID")
    certificate_base64: Optional[str] = Field(None, description="Base64 encoded certificate for cert auth")
    certificate_password: Optional[str] = Field(None, description="Certificate password if required")
    
    # Connection parameters
    site_url: str = Field(..., description="SharePoint site URL")
    folder_path: str = Field(default="Documents", description="Folder path to sync from")
    
    # Private attribute to hold the integration instance
    _integration: Optional[SharePointFileIntegration] = None
    
    def connect(self) -> bool:
        """Connect by creating SharePointFileIntegration instance"""
        try:
            self._integration = SharePointFileIntegration(
                site_url=self.site_url,
                folder_path=self.folder_path,
                tenant_id=self.tenant_id,
                client_id=self.client_id,
                certificate_base64=self.certificate_base64,
                certificate_password=self.certificate_password
            )
            return True
        except Exception as e:
            logger.error(f"Failed to connect: {e}")
            return False
    
    def supports_groups(self) -> bool:
        """SharePoint supports fetching groups"""
        return True
    
    def get_site_groups(self) -> List[str]:
        """Get SharePoint groups"""
        if not self._integration:
            if not self.connect():
                return []
        return self._integration.get_site_groups()
    
    def browse_files_sync(self, file_queue: Optional[Queue] = None) -> Dict:
        """Browse files synchronously"""
        if not self._integration:
            if not self.connect():
                return {"files": [], "error": "Failed to connect"}
        return self._integration.browse_files_sync(file_queue)
    
    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        """Download file synchronously"""
        if not self._integration:
            if not self.connect():
                return None
        return self._integration.download_file_sync(file_path)
    
    def test_connection(self) -> bool:
        """Test the connection"""
        if not self._integration:
            return self.connect()
        return self._integration.connect() 
