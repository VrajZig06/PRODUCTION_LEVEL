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
from concurrent.futures import ThreadPoolExecutor, as_completed
from threading import Lock

import jwt

from typing import Dict, Optional, List, BinaryIO, Union, Literal, Set, Tuple
from pydantic import Field

# Authentication imports
import msal
from cryptography.hazmat.primitives.serialization import pkcs12
from cryptography.hazmat.primitives import serialization, hashes
from cryptography.hazmat.backends import default_backend

# Shared utility imports
from shared_utils.standard_document_model import StandardizedDocument
from shared_utils.logging_config import configure_logger
from shared_utils.connector_models import BaseConnector, retry_on_error

logger = configure_logger(__name__)

class OneDriveIntegration:
    """
    Optimized OneDrive Integration with enhanced error handling, performance improvements,
    and comprehensive edge case coverage.
    """
    
    def __init__(self, tenant_id: Optional[str] = "tenant_id", client_id: Optional[str] = "ClientId", 
                 certificate_base64: Optional[str] = "123", certificate_password: Optional[str] = "123"):

        # Connector Type
        self.connector_type = "onedrive"
        self.name = "OneDrive Connector"

        # Microsoft URL
        self.microsoft_graph_url = "https://graph.microsoft.com/v1.0"

        # Mode is for Testing
        self.test_mode = True

        # Authentication parameters
        self.tenant_id = tenant_id
        self.client_id = client_id
        self.certificate_base64 = certificate_base64
        self.certificate_password = certificate_password

        # Thread safety
        self._token_lock = Lock()
        self._token_expires_at = None
        self._access_token = None
        
        # Performance settings
        self.max_workers = 5  # For parallel processing
        self.max_file_size = 100 * 1024 * 1024  # 100MB limit
        self.chunk_size = 1024 * 1024  # 1MB chunks
        
        # Rate limiting
        self.request_delay = 0.1  # 100ms between requests
        self.last_request_time = 0

        # Validate all constructor attributes only if not in test_mode
        if not self.test_mode:
            self._validate_parameters()
        
        # Access token
        self.access_token = self._get_access_token()

        # App Permission
        self.app_permission = self._app_permission(self.access_token)

    def _validate_parameters(self):
        """Validate constructor parameters with detailed error messages."""
        if not all([self.tenant_id, self.client_id, self.certificate_base64, self.certificate_password]):
            missing_vars = []
            if not self.tenant_id: 
                missing_vars.append("tenant_id")
            if not self.client_id: 
                missing_vars.append("client_id")
            if not self.certificate_base64: 
                missing_vars.append("certificate_base64")
            if not self.certificate_password: 
                missing_vars.append("certificate_password")
            
            error_msg = f"Missing required parameters for OneDriveIntegration: {', '.join(missing_vars)}"
            logger.error(error_msg)
            raise ValueError(error_msg)

    def _rate_limit(self):
        """Implement rate limiting to avoid throttling."""
        current_time = time.time()
        time_since_last = current_time - self.last_request_time
        if time_since_last < self.request_delay:
            time.sleep(self.request_delay - time_since_last)
        self.last_request_time = time.time()

    def _get_access_token(self) -> str:
        """
        Obtains an access token using certificate-based authentication with enhanced error handling.
        Implements token caching and refresh logic.
        """
        try:
            # Check if we have a valid cached token
            with self._token_lock:
                if (self._access_token and self._token_expires_at and 
                    datetime.now().timestamp() < self._token_expires_at - 300):  # 5 min buffer
                    return self._access_token

            if self.test_mode:
                logger.info("Test mode enabled - returning dummy access token")
                dummy_token = """EwBIBMl6BAAUBKgm8k1UswUNwklmy2v7U/S+1fEAAYNVU0bnGWVpSF4CR7ha/PsDcHbJ2xynN1k2eBgz0aquc9dUCABlTd7o6QHfUjTulFSEDOLyaoJTm44Q8isWFSLSVJbKGbIZgZBY8XzJhuY1P4OJL/DwVKlwFrj9QavBwbI+JGtldMvdnHxl4dOAgfwCzDAlnH8lY/3uVMBesatnp0JqAYqhHneP/mQmPN9+A6QsgB2bT/kLaq0B3SNGTmZC+DZrJ4vbspAerU8Cd732X/uSqlpzYnbPcX2JN5BiHO38ZSIyxCW/8Z7pEMkaFcSXxd1DqWHMd4HJ59+yUHj7OkSmhCx1WQCSw2ZeVIPQzZh/mDHRzW/+KA2Nxh3nbiYQZgAAEE5Zg7N20FzBEhsDlbviXZsQAzGpiQE+k2MgflSXzg5KMsRyZ28QA5n51VhMgfCJRsorcdmedagf4P+gAs8xKJa3iyt8a5+hZUpiSIfVdHncGV8YSrHBtpFaeCHtN00yPf/z7ucmkPuBxkLfQbkveqRbgHogyazsU/gHdsfyUyRp1RftmNXtX825F6iJM6K5a8PcI7laTxjrn/PHkD+5Ue432rO5resZz8o6KmyLIMGx7CHtkxSAAaWTn1DLIDtCjhH7i6A/bX+p7eSC5FEn80D6BSAqk8nW10qa8T5gukWQecOVVEynn8zJc7GE8AqIIQBChi5jKuIeWY/F2maf+RJjXmpSugrJF2orXBhonucSjxD/xAh0BFpYD/CvI48lNlFfuCObk9Wgv+tUon4oe4XNE2bUXNOmfyuSExgXC+9RGOQLSWlhpTVP8Eet2xHKVSgFBy1odnB/m8+PjrNXdcR4TjQk/zbL2vIIexhhzkfiCfaHKpzshT2+i3zvsMg4EvG1Mxb1IS3M7yfRTEa1jyYAh5c23cJiOgmJ3nzqzxW1+yGfZPBW2RFgfpA8vb+scNgUtwvBQAYR0ZtvXdWcc+xkzXZ4LQzUA3dIJjSoVUp1189cyI5/BqIKOmjcW6qxn4v1/V+beHm05eY4WLxUlj/LM/X7fOfgT9al7gjdgaWZAUhB3xZR0b4lFUa/fVmy+vjIRr1k3QxOnGF3dX32KoDVy648g5J0crTwCk6Rq7Rdo4cVnq4GZ9Nw18JUc1CpCW2L2rSUQh1wZxVfzxG7KDARSlDQev/zQIdBnHjaXxCqT3geESe3UoPB6UcuXfRRNlyPx2U4YzmDQej28mdvYs8EWzyEbljXp4s9KAw7hnv45ibPkfy9SPNPjllDHR9YeRNzOVYYip4vXVJxcoGLYAHKhKsc9XcGUjx12Y8TjEWQ0rnLR/8QrnS89hTqNY+sR1Q3n4mKYg4K7OqRJBMtHP8jNSyYhUNIiFyyWaYGqmuYAqS+oltwiGQ5B+fOhZC0RjEjzY53Qbhwo2XbqF8tUyXY8gF2G3DCSJ+M/lC/FgpA2g9QAw=="""
                with self._token_lock:
                    self._access_token = dummy_token
                    self._token_expires_at = datetime.now().timestamp() + 3600  # 1 hour
                return dummy_token

            # Validate certificate parameters
            if not self.certificate_base64 or not self.certificate_password:
                raise ValueError("Certificate and password are required for authentication")

            # Decode the base64 PFX data
            try:
                if self.certificate_base64.startswith('data:'):
                    # Handle data URL format
                    self.certificate_base64 = self.certificate_base64.split(',')[1]
                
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
                
                if not private_key or not certificate:
                    raise ValueError("Failed to extract private key or certificate from PFX")
                
                logger.info("Successfully loaded certificate and private key from PFX data")
            except Exception as cert_error:
                logger.error(f"Error loading certificate from PFX data: {str(cert_error)}")
                raise ValueError("Invalid PFX certificate or password") from cert_error
            
            # Get certificate thumbprint and private key in PEM format
            try:
                thumbprint = certificate.fingerprint(hashes.SHA1()).hex()
                private_key_pem = private_key.private_bytes(
                    encoding=serialization.Encoding.PEM,
                    format=serialization.PrivateFormat.PKCS8,
                    encryption_algorithm=serialization.NoEncryption()
                ).decode("utf-8")
            except Exception as pem_error:
                logger.error(f"Error converting certificate to required format: {str(pem_error)}")
                raise ValueError("Failed to process certificate") from pem_error
            
            # Initialize MSAL client with enhanced error handling
            try:
                authority = f"https://login.microsoftonline.com/{self.tenant_id}"
                app = msal.ConfidentialClientApplication(
                    self.client_id,
                    authority=authority,
                    client_credential={
                        "private_key": private_key_pem,
                        "thumbprint": thumbprint,
                    }
                )
            except Exception as msal_error:
                logger.error(f"Error initializing MSAL client: {str(msal_error)}")
                raise ValueError("Failed to initialize authentication client") from msal_error
            
            # Get token with retry logic
            scope = ["https://graph.microsoft.com/.default"]
            max_retries = 3
            
            for attempt in range(max_retries):
                try:
                    result = app.acquire_token_for_client(scopes=scope)
                    
                    if "access_token" not in result:
                        error_desc = result.get('error_description', result.get('error', 'Unknown error'))
                        if attempt < max_retries - 1:
                            logger.warning(f"Token acquisition attempt {attempt + 1} failed: {error_desc}")
                            time.sleep(2 ** attempt)  # Exponential backoff
                            continue
                        else:
                            raise Exception(f"Failed to acquire token after {max_retries} attempts: {error_desc}")
                    
                    # Cache the token
                    with self._token_lock:
                        self._access_token = result["access_token"]
                        # Set expiration time (default 1 hour if not provided)
                        expires_in = result.get("expires_in", 3600)
                        self._token_expires_at = datetime.now().timestamp() + expires_in
                    
                    logger.info("Successfully acquired access token")
                    return result["access_token"]
                    
                except Exception as token_error:
                    if attempt < max_retries - 1:
                        logger.warning(f"Token acquisition attempt {attempt + 1} failed: {str(token_error)}")
                        time.sleep(2 ** attempt)
                    else:
                        raise
            
        except Exception as e:
            logger.error(f"Error getting access token: {str(e)}", exc_info=True)
            raise

    @retry_on_error(max_retries=3, initial_delay=1)
    def _make_request(self, url: str, method: str = "GET", **kwargs) -> requests.Response:
        """
        Makes an authenticated request to Microsoft Graph API with enhanced error handling.
        """
        if not url:
            raise ValueError("URL cannot be empty")
            
        # Rate limiting
        self._rate_limit()
        
        headers = {
            "Authorization": f"Bearer {self.access_token}",
            "Accept": "application/json",
            "Content-Type": "application/json;odata=verbose",
            "User-Agent": "OneDriveConnector/1.0"
        }

        # Add custom headers if provided
        if 'headers' in kwargs:
            headers.update(kwargs.pop('headers'))

        try:
            response = requests.request(method, url, headers=headers, timeout=30, **kwargs)
            
            # Handle specific status codes
            if response.status_code == 401:
                logger.warning("Access token expired, attempting to refresh")
                self.access_token = self._get_access_token()
                headers["Authorization"] = f"Bearer {self.access_token}"
                response = requests.request(method, url, headers=headers, timeout=30, **kwargs)
            elif response.status_code == 429:
                # Rate limiting - extract retry-after header
                retry_after = int(response.headers.get('Retry-After', 60))
                logger.warning(f"Rate limited, waiting {retry_after} seconds")
                time.sleep(retry_after)
                response = requests.request(method, url, headers=headers, timeout=30, **kwargs)
            elif response.status_code == 404:
                logger.warning(f"Resource not found: {url}")
                # Don't raise for 404s as they might be expected in some cases
                return response
            
            response.raise_for_status()
            return response
            
        except requests.exceptions.Timeout:
            logger.error(f"Request timeout for URL: {url}")
            raise
        except requests.exceptions.ConnectionError:
            logger.error(f"Connection error for URL: {url}")
            raise
        except requests.exceptions.HTTPError as e:
            logger.error(f"HTTP error {e.response.status_code} for URL: {url}")
            raise
        except Exception as e:
            logger.error(f"Unexpected error making request to {url}: {str(e)}")
            raise

    def test_connection(self) -> bool:
        """Test connection with comprehensive validation."""
        try:
            if not self.access_token:
                logger.error("No access token available")
                return False
                
            url = f"{self.microsoft_graph_url}/me"
            response = self._make_request(url)
            
            if response.status_code == 200:
                user_info = response.json()
                logger.info(f"Connection test successful for user: {user_info.get('displayName', 'Unknown')}")
                return True
            else:
                logger.error(f"Connection test failed with status: {response.status_code}")
                return False
                
        except Exception as e:
            logger.error(f"Connection test error: {e}")
            return False

    def _app_permission(self, access_token: str) -> bool:
        """
        Enhanced permission detection with better error handling.
        """
        if self.test_mode:
            return False

        if not access_token:
            logger.error("No access token provided for permission check")
            return False

        try:
            # Basic validation of JWT structure
            token_parts = access_token.split('.')
            if len(token_parts) != 3:
                raise ValueError("Invalid JWT token format")

            # Decode JWT without verifying signature
            decoded = jwt.decode(access_token, options={"verify_signature": False})

            # Check token validity
            now = datetime.now().timestamp()
            if 'exp' in decoded and decoded['exp'] < now:
                logger.warning("Access token has expired")
                return False

            # Check if token has roles (app-only) or scp (delegated)
            if "roles" in decoded and decoded["roles"]:
                # App-only token
                logger.info(f"App-only permissions detected: {decoded['roles']}")
                return True
            elif "scp" in decoded or "scope" in decoded:
                # Delegated token
                scopes = decoded.get("scp", decoded.get("scope", "")).split()
                logger.info(f"Delegated permissions detected: {scopes}")
                return False
            else:
                logger.warning("No recognizable permissions found in token")
                return False

        except jwt.InvalidTokenError as e:
            logger.error(f"Invalid JWT token: {str(e)}")
            return False
        except Exception as e:
            logger.error(f"Error fetching app permissions: {str(e)}", exc_info=True)
            return False

    def _load_roles(self) -> Dict[str, int]:
        """Load role mappings with validation."""
        roles = {
            "read": 1,
            "write": 2,
            "owner": 3
        }
        return roles

    def supports_groups(self) -> bool:
        """OneDrive doesn't support groups in the same way as SharePoint."""
        return False

    def connect(self) -> bool:
        """Enhanced connection method with validation."""
        try:
            is_connected = self.access_token is not None
            if is_connected:
                # Additional validation
                connection_test = self.test_connection()
                if not connection_test:
                    logger.error("Connection validation failed")
                    return False
                    
            return is_connected
        except Exception as e:
            logger.error(f"Connection error: {str(e)}")
            return False

    def get_site_users(self) -> List[Dict]:
        """
        Enhanced user fetching with better error handling and pagination.
        """
        try:
            all_users = []

            if not self.app_permission:
                # Delegated permissions - get current user only
                url = f"{self.microsoft_graph_url}/me"
                try:
                    response = self._make_request(url)
                    if response.status_code == 200:
                        user_data = response.json()
                        if user_data:
                            all_users.append(user_data)
                        else:
                            logger.warning("Empty user data received")
                except Exception as e:
                    logger.error(f"Error fetching current user: {str(e)}")
                    
            else:
                # App permissions - get all users
                url = f"{self.microsoft_graph_url}/users"
                page_count = 0
                max_pages = 1000  # Prevent infinite loops
                
                while url and page_count < max_pages:
                    try:
                        response = self._make_request(url)
                        if response.status_code != 200:
                            logger.warning(f"Failed to fetch users page {page_count + 1}")
                            break
                            
                        data = response.json()
                        users = data.get('value', [])
                        
                        if not users:
                            logger.info(f"No users found on page {page_count + 1}")
                            break
                            
                        all_users.extend(users)
                        url = data.get("@odata.nextLink")
                        page_count += 1
                        
                        logger.info(f"Fetched {len(users)} users from page {page_count}")
                        
                    except Exception as e:
                        logger.error(f"Error fetching users page {page_count + 1}: {str(e)}")
                        break
                        
                if page_count >= max_pages:
                    logger.warning(f"Stopped fetching users after {max_pages} pages")

            logger.info(f"Total users fetched: {len(all_users)}")
            return all_users

        except Exception as e:
            logger.error(f"Failed to retrieve site users: {str(e)}", exc_info=True)
            return []

    def fetch_all_folders_files_for_user(self, userid: str, folderId: Optional[str] = "root", 
                                       seen: Optional[Set[str]] = None) -> List[Dict]:
        """
        Enhanced file fetching with better deduplication and error handling.
        """
        try:
            if not userid:
                logger.warning("No userid provided")
                return []
                
            if seen is None:
                seen = set()

            all_files = []
            processed_folders = set()  # Prevent infinite recursion

            # Fetch own files
            try:
                url = f"{self.microsoft_graph_url}/users/{userid}/drive/items/{folderId}/children"
                own_files = self._fetch_paginated_items(url, f"own files for user {userid}")
                all_files.extend(own_files)
            except Exception as e:
                logger.error(f"Error fetching own files for user {userid}: {str(e)}")

            # Fetch shared files only for root folder to avoid duplicates
            if folderId == "root":
                try:
                    url = f"{self.microsoft_graph_url}/users/{userid}/drive/sharedWithMe"
                    shared_files = self._fetch_paginated_items(url, f"shared files for user {userid}")
                    all_files.extend(shared_files)
                except Exception as e:
                    logger.error(f"Error fetching shared files for user {userid}: {str(e)}")

            # Process files and folders
            file_objects = {}  # Use dict for deduplication
            
            for item in all_files:
                try:
                    item_id = item.get('id')
                    if not item_id:
                        continue
                        
                    if item_id in seen:
                        continue
                        
                    seen.add(item_id)

                    if "folder" in item:
                        # Handle folder
                        if item_id in processed_folders:
                            continue
                            
                        processed_folders.add(item_id)
                        
                        if "remoteItem" in item:
                            # Shared folder
                            drive_id = item.get("remoteItem", {}).get("parentReference", {}).get("driveId")
                            if drive_id:
                                shared_items = self._fetch_shared_folder_contents(userid, drive_id, item_id)
                                for shared_item in shared_items:
                                    shared_item_id = shared_item.get('id')
                                    if shared_item_id and shared_item_id not in seen:
                                        file_objects[shared_item_id] = shared_item
                                        seen.add(shared_item_id)
                        else:
                            # Regular folder - recurse
                            folder_files = self.fetch_all_folders_files_for_user(userid, item_id, seen)
                            for folder_file in folder_files:
                                folder_file_id = folder_file.get('id')
                                if folder_file_id and folder_file_id not in file_objects:
                                    file_objects[folder_file_id] = folder_file

                    elif "file" in item:
                        # Handle file
                        if item_id not in file_objects:
                            file_objects[item_id] = item

                except Exception as e:
                    logger.error(f"Error processing item {item.get('id', 'unknown')}: {str(e)}")
                    continue

            return list(file_objects.values())

        except Exception as e:
            logger.error(f"ERROR in fetch_all_folders_files_for_user for user {userid}: {e}", exc_info=True)
            return []

    def _fetch_paginated_items(self, initial_url: str, context: str = "") -> List[Dict]:
        """
        Enhanced pagination handling with better error recovery.
        """
        all_items = []
        url = initial_url
        page_count = 0
        max_pages = 500  # Prevent infinite loops
        
        while url and page_count < max_pages:
            try:
                response = self._make_request(url)
                
                if response.status_code == 404:
                    logger.info(f"Resource not found for {context}")
                    break
                elif response.status_code != 200:
                    logger.warning(f"Failed to fetch page {page_count + 1} for {context}: {response.status_code}")
                    break

                data = response.json()
                items = data.get('value', [])
                
                if not items:
                    break
                    
                all_items.extend(items)
                url = data.get('@odata.nextLink')
                page_count += 1
                
                if page_count % 10 == 0:  # Log progress every 10 pages
                    logger.info(f"Processed {page_count} pages for {context}, found {len(all_items)} items so far")

            except Exception as e:
                logger.error(f"Error fetching page {page_count + 1} for {context}: {str(e)}")
                break
                
        if page_count >= max_pages:
            logger.warning(f"Stopped pagination after {max_pages} pages for {context}")
            
        return all_items

    def _fetch_shared_folder_contents(self, userid: str, drive_id: str, item_id: str) -> List[Dict]:
        """
        Enhanced shared folder content fetching with recursion protection.
        """
        try:
            if not all([userid, drive_id, item_id]):
                logger.warning("Missing parameters for shared folder fetch")
                return []
                
            all_files = []
            processed_items = set()  # Prevent infinite recursion
            
            def _recursive_fetch(current_drive_id: str, current_item_id: str, depth: int = 0) -> List[Dict]:
                if depth > 10:  # Max recursion depth
                    logger.warning(f"Maximum recursion depth reached for {current_item_id}")
                    return []
                    
                if current_item_id in processed_items:
                    return []
                    
                processed_items.add(current_item_id)
                
                files = []
                url = f"{self.microsoft_graph_url}/users/{userid}/drives/{current_drive_id}/items/{current_item_id}/children"
                
                try:
                    items = self._fetch_paginated_items(url, f"shared folder {current_item_id}")
                    
                    for child in items:
                        try:
                            if "folder" in child:
                                # Recursive call for folders
                                child_files = _recursive_fetch(current_drive_id, child["id"], depth + 1)
                                files.extend(child_files)
                            elif "file" in child:
                                files.append(child)
                        except Exception as e:
                            logger.error(f"Error processing shared folder child {child.get('id')}: {str(e)}")
                            continue
                            
                except Exception as e:
                    logger.error(f"Error fetching shared folder contents for {current_item_id}: {str(e)}")
                    
                return files

            all_files = _recursive_fetch(drive_id, item_id)
            return all_files

        except Exception as e:
            logger.error(f"ERROR fetching shared folder contents: {e}", exc_info=True)
            return []

    def browse_files_sync(self, file_queue: Optional[Queue] = None) -> List[Dict]:
        """
        Enhanced file browsing with parallel processing and better error handling.
        """
        all_tenant_files = []

        try:
            # Fetch all users
            all_users = self.get_site_users()
            
            if not all_users:
                logger.warning("No users found")
                return []

            logger.info(f"Processing files for {len(all_users)} users")
            
            # Process users in parallel for better performance
            with ThreadPoolExecutor(max_workers=min(self.max_workers, len(all_users))) as executor:
                future_to_user = {}
                
                for user in all_users:
                    userid = user.get('id')
                    if not userid:
                        logger.warning(f"User missing ID: {user}")
                        continue
                        
                    future = executor.submit(self._process_user_files, userid, user)
                    future_to_user[future] = user

                # Collect results
                for future in as_completed(future_to_user):
                    user = future_to_user[future]
                    try:
                        user_data = future.result(timeout=300)  # 5 minute timeout per user
                        if user_data:
                            all_tenant_files.append(user_data)
                    except Exception as e:
                        logger.error(f"Error processing user {user.get('mail', user.get('id'))}: {str(e)}")
                        continue

            # Standardize files
            standard_format_files = self.standarized_files(all_tenant_files)
            logger.info(f"Total standardized documents: {len(standard_format_files)}")

            return standard_format_files

        except Exception as e:
            logger.error(f"Error in browse_files_sync: {str(e)}", exc_info=True)
            return []

    def _process_user_files(self, userid: str, user: Dict) -> Optional[Dict]:
        """
        Process files for a single user with enhanced error handling.
        """
        try:
            user_email = user.get('mail') or user.get('userPrincipalName', 'Unknown')
            logger.info(f"Processing files for user: {user_email}")
            
            all_files_for_user = self.fetch_all_folders_files_for_user(userid)
            
            if not all_files_for_user:
                logger.info(f"No files found for user {user_email}")
                return None
                
            logger.info(f"Found {len(all_files_for_user)} files for user {user_email}")
            
            return {
                "user": userid,
                "user_info": user,
                "files": all_files_for_user
            }
            
        except Exception as e:
            logger.error(f"Error processing files for user {userid}: {str(e)}")
            return None

    def standarized_files(self, all_files: List[Dict]) -> List[StandardizedDocument]:
        """
        Enhanced file standardization with better error handling and validation.
        """
        standardized_documents = []
        
        if not all_files:
            logger.warning("No files to standardize")
            return []

        for data in all_files:
            try:
                userid = data.get('user')
                user_info = data.get('user_info', {})
                files = data.get('files', [])
                
                if not userid or not files:
                    logger.warning(f"Invalid data structure for user {userid}")
                    continue
                    
                logger.info(f"Standardizing {len(files)} files for user {userid}")
                
                # Process files in batches for memory efficiency
                batch_size = 100
                for i in range(0, len(files), batch_size):
                    batch = files[i:i + batch_size]
                    batch_docs = self._process_file_batch(batch, userid, user_info)
                    standardized_documents.extend(batch_docs)
                    
                    if len(batch_docs) > 0:
                        logger.info(f"Processed batch {i//batch_size + 1} for user {userid}: {len(batch_docs)} documents")

            except Exception as e:
                logger.error(f"Error processing user data: {str(e)}", exc_info=True)
                continue

        return standardized_documents

    def _process_file_batch(self, files: List[Dict], userid: str, user_info: Dict) -> List[Dict]:
        """
        Process a batch of files with enhanced error handling.
        """
        batch_documents = []
        
        for file in files:
            try:
                doc = self._process_single_file(file, userid, user_info)
                if doc:
                    batch_documents.append(doc)
            except Exception as e:
                logger.error(f"Error processing file {file.get('id', 'unknown')}: {str(e)}")
                continue
                
        return batch_documents

    def _process_single_file(self, file: Dict, userid: str, user_info: Dict) -> Optional[Dict]:
        """
        Process a single file with comprehensive validation and error handling.
        """
        try:
            # Validate required fields
            file_id = file.get('id')
            file_name = file.get('name')
            
            if not file_id or not file_name:
                logger.warning(f"File missing required fields: id={file_id}, name={file_name}")
                return None

            # Get drive ID with fallback logic
            drive_id = None
            if file.get('remoteItem'):
                drive_id = file.get('remoteItem', {}).get('parentReference', {}).get('driveId')
            else:
                drive_id = file.get('parentReference', {}).get('driveId')
                
            if not drive_id:
                # Try to get drive ID from user's default drive
                try:
                    drive_response = self._make_request(f"{self.microsoft_graph_url}/users/{userid}/drive")
                    if drive_response.status_code == 200:
                        drive_data = drive_response.json()
                        drive_id = drive_data.get('id')
                except Exception as e:
                    logger.warning(f"Could not determine drive ID for file {file_id}: {str(e)}")
                    
            if not drive_id:
                logger.warning(f"Skipping file {file_id} due to missing driveId")
                return None

            # Construct download URL
            download_url = f"{self.microsoft_graph_url}/users/{userid}/drives/{drive_id}/items/{file_id}/content"
            
            # Get file size for download decision
            file_size = file.get('size', 0)
            if file_size > self.max_file_size:
                logger.warning(f"File {file_name} too large ({file_size} bytes), skipping content download")
                raw_content = None
            else:
                # Get user permissions
                try:
                    user_permission_detail, role_permissions = self.get_file_users(userid, drive_id, file_id)
                except Exception as e:
                    logger.warning(f"Could not fetch permissions for file {file_id}: {str(e)}")
                    user_permission_detail, role_permissions = {}, []

                # Create standardized document
                doc = {
                    "filename": file_name,
                    "file_source_path": download_url,
                    "origin": self.connector_type,
                    "user_permissions": list(user_permission_detail.keys()) if user_permission_detail else [],
                    "role_permissions": role_permissions,
                    "metadata": {
                        "file_id": file_id,
                        "file_type": file.get('file', {}).get('mimeType', 'unknown'),
                        "created_by": file.get('createdBy', {}).get('user', {}).get('displayName', 'Unknown'),
                        "created_date": file.get('createdDateTime'),
                        "last_modified_by": file.get('lastModifiedBy', {}).get('user', {}).get('displayName', 'Unknown'),
                        "last_modified_date": file.get('lastModifiedDateTime'),
                        "size": file_size,
                        "web_url": file.get('webUrl', ''),
                        "parent_folder_id": file.get('parentReference', {}).get('id'),
                        "parent_folder_path": file.get('parentReference', {}).get('path', ''),
                        "role_permissions": user_permission_detail,
                        "user_id": userid,
                        "user_email": user_info.get('mail') or user_info.get('userPrincipalName'),
                        "drive_id": drive_id,
                        "file_id": file_id,
                        "is_shared": "remoteItem" in file,
                        "download_url": download_url
                    }
                }

                # Download content if file size is reasonable
                if file_size > 0 and file_size <= self.max_file_size:
                    try:
                        content_bytes = self.download_file_sync(download_url)
                        if content_bytes:
                            doc['raw_content'] = base64.b64encode(content_bytes).decode('utf-8')
                        else:
                            doc['raw_content'] = None
                    except Exception as e:
                        logger.warning(f"Failed to download content for file {file_id}: {str(e)}")
                        doc['raw_content'] = None
                else:
                    doc['raw_content'] = None

                return doc

        except Exception as e:
            logger.error(f"Error processing file {file.get('id', 'unknown')}: {str(e)}")
            return None

    def get_file_users(self, userid: str, driveid: str, fileid: str) -> Tuple[Dict[str, List[str]], List[int]]:
        """
        Enhanced file permission fetching with better error handling and validation.
        """
        user_permissions = {}
        all_roles = self._load_roles()
        role_permissions = []
        
        try:
            # Validate parameters
            if not all([userid, driveid, fileid]):
                logger.warning(f"Missing parameters to fetch file users: userid={userid}, driveid={driveid}, fileid={fileid}")
                return {}, []

            # Fetch file permissions with error handling
            permissions_url = f"{self.microsoft_graph_url}/users/{userid}/drives/{driveid}/items/{fileid}/permissions"
            
            try:
                response = self._make_request(permissions_url)
                
                if response.status_code == 404:
                    logger.info(f"No permissions found for file {fileid}")
                    return {}, []
                elif response.status_code != 200:
                    logger.warning(f"Failed to fetch permissions for file {fileid}: {response.status_code}")
                    return {}, []
                    
                data = response.json()
                
            except Exception as e:
                logger.warning(f"Error fetching permissions for file {fileid}: {str(e)}")
                return {}, []

            # Process permissions
            permissions_list = data.get('value', [])
            processed_roles = set()
            
            for permission in permissions_list:
                try:
                    # Extract roles
                    roles = permission.get('roles', [])
                    
                    # Process direct user permissions
                    if permission.get('grantedTo', {}).get('user'):
                        user = permission['grantedTo']['user']
                        email = user.get('email') or user.get('userPrincipalName')
                        
                        if email:
                            if email not in user_permissions:
                                user_permissions[email] = []
                            user_permissions[email].extend(roles)
                            user_permissions[email] = list(set(user_permissions[email]))  # Remove duplicates

                    # Process shared user permissions
                    elif permission.get('grantedToIdentities', []):
                        for identity in permission['grantedToIdentities']:
                            user = identity.get('user')
                            if user:
                                email = user.get('email') or user.get('userPrincipalName')
                                if email:
                                    if email not in user_permissions:
                                        user_permissions[email] = []
                                    user_permissions[email].extend(roles)
                                    user_permissions[email] = list(set(user_permissions[email]))

                    # Collect all roles for role_permissions
                    processed_roles.update(roles)
                    
                except Exception as e:
                    logger.warning(f"Error processing permission entry: {str(e)}")
                    continue

            # Convert role names to role IDs
            for role_name in processed_roles:
                role_id = all_roles.get(role_name.lower())
                if role_id:
                    role_permissions.append(role_id)
                    
            role_permissions = list(set(role_permissions))  # Remove duplicates
            
            logger.debug(f"File {fileid} permissions: {len(user_permissions)} users, roles: {processed_roles}")
            
            return user_permissions, role_permissions

        except Exception as e:
            logger.error(f"Error fetching users for file {fileid}: {str(e)}", exc_info=True)
            return {}, []

    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        """
        Enhanced file download with streaming and better error handling.
        """
        try:
            if not file_path or file_path == "Not Applicable":
                return "No Content Found".encode('utf-8')

            # Ensure the URL ends with /content
            if not file_path.endswith("/content"):
                file_path = f"{file_path}/content"

            # Validate URL
            parsed_url = urlparse(file_path)
            if not parsed_url.scheme or not parsed_url.netloc:
                logger.error(f"Invalid file path URL: {file_path}")
                return None

            # Use streaming for large files
            response = self._make_request(file_path, method="GET", stream=True)
            
            if response.status_code != 200:
                logger.warning(f"Failed to download file: HTTP {response.status_code}")
                return None

            # Check content length
            content_length = response.headers.get('content-length')
            if content_length and int(content_length) > self.max_file_size:
                logger.warning(f"File too large to download: {content_length} bytes")
                response.close()
                return None

            # Download in chunks with progress tracking
            file_data = bytearray()
            total_size = 0
            
            try:
                for chunk in response.iter_content(chunk_size=self.chunk_size):
                    if chunk:
                        file_data.extend(chunk)
                        total_size += len(chunk)
                        
                        # Check if we've exceeded the size limit during download
                        if total_size > self.max_file_size:
                            logger.warning(f"File size exceeded limit during download: {total_size} bytes")
                            response.close()
                            return None

                logger.debug(f"Successfully downloaded file: {total_size} bytes")
                return bytes(file_data)

            finally:
                response.close()

        except Exception as e:
            logger.error(f"Failed to download file {file_path}: {str(e)}", exc_info=True)
            return None


class OnedriveConnector(BaseConnector):
    """
    Enhanced OneDrive Connector with improved validation and error handling.
    """
    
    connector_type: Literal['onedrive'] = "onedrive"
    name: str = "OneDrive Connector"

    # Authentication Parameter
    tenant_id: str = Field(..., description="Microsoft tenant ID")
    client_id: str = Field(..., description="Application client ID")
    certificate_base64: Optional[str] = Field(None, description="Base64 encoded certificate for cert auth")
    certificate_password: Optional[str] = Field(None, description="Certificate password if required")

    # Private attribute to hold the integration instance
    _integration: Optional[OneDriveIntegration] = None

    def connect(self) -> bool:
        """Enhanced connection method with proper parameter validation."""
        try:
            # Validate required parameters
            if not all([self.tenant_id, self.client_id]):
                logger.error("Missing required authentication parameters")
                return False
                
            self._integration = OneDriveIntegration(
                tenant_id=self.tenant_id,
                client_id=self.client_id,
                certificate_password=self.certificate_password,
                certificate_base64=self.certificate_base64
            )

            if self._integration and self._integration.access_token:
                # Test the connection
                if self._integration.test_connection():
                    logger.info("OneDrive Integration Connected Successfully!")
                    return True
                else:
                    logger.error("OneDrive connection test failed!")
                    return False
            else:
                logger.error("OneDrive Integration failed to initialize!")
                return False
                
        except Exception as e:
            logger.error(f"Error connecting to OneDrive: {str(e)}")
            return False

    def test_connection(self) -> bool:
        """Enhanced connection test with better error reporting."""
        try:
            if self._integration is None:
                logger.error("Integration not initialized. Please call connect() method first!")
                return False
                
            result = self._integration.test_connection()
            
            if result:
                logger.info("Connection test successful!")
                return True
            else:
                logger.error("Connection test failed!")
                return False

        except Exception as e:
            logger.error(f"Error during connection test: {str(e)}")
            return False

    def browse_files_sync(self, file_queue: Optional[Queue] = None) -> Dict:
        """Enhanced file browsing with proper error handling."""
        try:
            if self._integration is None:
                logger.error("Integration not initialized. Please call connect() method first!")
                return {"files": [], "groups": []}
                
            files = self._integration.browse_files_sync(file_queue)
            
            return {
                "files": files if files else [],
                "groups": []  # OneDrive doesn't support groups
            }
            
        except Exception as e:
            logger.error(f"Error browsing files: {str(e)}")
            return {"files": [], "groups": []}

    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        """Enhanced file download with validation."""
        try:
            if self._integration is None:
                logger.error("Integration not initialized. Please call connect() method first!")
                return None
                
            if not file_path:
                logger.error("File path cannot be empty")
                return None
                
            return self._integration.download_file_sync(file_path)
            
        except Exception as e:
            logger.error(f"Error downloading file {file_path}: {str(e)}")
            return None


if __name__ == "__main__":
    # Enhanced testing with better error handling
    try:
        connector = OneDriveIntegration(
            tenant_id="123",
            client_id="123",
            certificate_password="123",
            certificate_base64="123"
        )

        if connector.connect():
            logger.info("Connection successful, testing file permissions...")
            all_data = connector.get_file_users(
                "31bf8af35d3a1db7",
                "915ef3720d8cf483", 
                "915EF3720D8CF483!s72af73ddcf114d8887cde4ee343e0406"
            )
            print(f"File permissions result: {all_data}")
        else:
            logger.error("Failed to connect to OneDrive")
            
    except Exception as e:
        logger.error(f"Error in main execution: {str(e)}", exc_info=True)