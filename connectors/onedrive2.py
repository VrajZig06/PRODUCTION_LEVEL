import os
import sys
import base64
import time
import re
import random
import threading
import hashlib
from datetime import datetime, timedelta
from queue import Queue
from urllib.parse import urlparse, quote
from typing import Dict, Optional, List, BinaryIO, Union, Literal, Generator
from contextlib import contextmanager

import requests
import jwt
import msal
from cryptography.hazmat.primitives.serialization import pkcs12
from cryptography.hazmat.primitives import serialization, hashes
from cryptography.hazmat.backends import default_backend
from pydantic import Field

# Add shared_utils to Python path
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

from shared_utils.standard_document_model import StandardizedDocument
from shared_utils.logging_config import configure_logger
from shared_utils.connector_models import BaseConnector, retry_on_error

logger = configure_logger(__name__)

# Constants
MAX_PAGES = 200
MAX_RECURSION_DEPTH = 50
MAX_FILE_SIZE = 25 * 1024 * 1024  # 25 MB
REQUEST_TIMEOUT = 30  # Seconds
CONNECT_TIMEOUT = 10  # Connection timeout
MAX_CHUNK_SIZE = 1024 * 1024  # 1MB chunks
TOKEN_REFRESH_BUFFER = 300  # Refresh token 5 minutes before expiry
MAX_RETRY_ATTEMPTS = 5
INITIAL_RETRY_DELAY = 1
MAX_RETRY_DELAY = 300
UUID_PATTERN = re.compile(r'^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$', re.I)

class OneDriveError(Exception):
    """Base exception for OneDrive operations."""
    pass

class AuthenticationError(OneDriveError):
    """Authentication related errors."""
    pass

class PermissionError(OneDriveError):
    """Permission related errors."""
    pass

class NetworkError(OneDriveError):
    """Network related errors."""
    pass

class OneDriveIntegration:
    def __init__(
        self,
        tenant_id: Optional[str] = None,
        client_id: Optional[str] = None,
        certificate_base64: Optional[str] = None,
        certificate_password: Optional[str] = None,
        test_mode: bool = True
    ):
        self.connector_type = "onedrive"
        self.name = "OneDrive Connector"
        self.microsoft_graph_url = "https://graph.microsoft.com/v1.0"
        self.test_mode = test_mode

        # Authentication parameters
        self.tenant_id = tenant_id
        self.client_id = client_id
        self.certificate_base64 = certificate_base64
        self.certificate_password = certificate_password

        # Thread safety
        self._token_lock = threading.Lock()
        self._rate_limit_lock = threading.Lock()
        
        # Token management
        self.access_token = None
        self.token_expires_at = None
        
        # Retry tracking
        self.retry_count = 0
        self.last_retry_time = None

        # Validate parameters
        # self._validate_init_params()
        
        # Initialize token
        self.access_token = self._get_access_token()
        self.app_permission = self._app_permission(self.access_token)
        logger.info("OneDriveIntegration initialized successfully")

    def _validate_init_params(self):
        """Validate initialization parameters with comprehensive checks."""
        if self.test_mode:
            logger.info("Test mode enabled - skipping parameter validation")
            return
        
        missing_vars = []
        if not self.tenant_id:
            missing_vars.append("tenant_id")
        elif not UUID_PATTERN.match(self.tenant_id):
            raise ValueError("Invalid tenant_id format; must be a valid UUID")
        
        if not self.client_id:
            missing_vars.append("client_id")
        elif not UUID_PATTERN.match(self.client_id):
            raise ValueError("Invalid client_id format; must be a valid UUID")
        
        if not self.certificate_base64:
            missing_vars.append("certificate_base64")
        elif not self._is_valid_base64(self.certificate_base64):
            raise ValueError("Invalid base64 certificate format")
        
        if not self.certificate_password:
            missing_vars.append("certificate_password")
        
        if missing_vars:
            raise ValueError(f"Missing required parameters: {', '.join(missing_vars)}")

    def _is_valid_base64(self, data: str) -> bool:
        """Validate base64 string format."""
        try:
            base64.b64decode(data)
            return True
        except Exception:
            return False

    def _is_token_expired(self) -> bool:
        """Check if access token is expired or will expire soon."""
        if not self.access_token or not self.token_expires_at:
            return True
        
        try:
            buffer_time = datetime.now() + timedelta(seconds=TOKEN_REFRESH_BUFFER)
            return self.token_expires_at <= buffer_time
        except Exception as e:
            logger.warning(f"Error checking token expiration: {e}")
            return True

    def _extract_token_expiry(self, access_token: str) -> Optional[datetime]:
        """Extract expiration time from JWT token."""
        try:
            decoded = jwt.decode(access_token, options={"verify_signature": False})
            exp = decoded.get('exp')
            if exp:
                return datetime.fromtimestamp(exp)
        except Exception as e:
            logger.warning(f"Error extracting token expiry: {e}")
        return None

    def _get_access_token(self) -> str:
        """Obtains an access token using certificate-based authentication with comprehensive error handling."""
        with self._token_lock:
            if self.access_token and not self._is_token_expired():
                return self.access_token
                
            if self.test_mode:
                logger.info("Test mode enabled - returning dummy access token")
                self.token_expires_at = datetime.now() + timedelta(hours=1)
                return """EwBYBMl6BAAUBKgm8k1UswUNwklmy2v7U/S+1fEAAXTjg3ksQgdtPNBhYbNwymOVRBMKkR6bitK9NopeKt2XscAOVgl+OdzE98shDo3A1Rqfufj61zQ7dwATcqB4wpZlH2Ns+7n3D182Im95LzurTWfwMs4i/xBvvD1HMqSyJBZzDv6KUdzUs4NTLESz+F1QfNRBhbByAJlSEl1KR66s3TGZugzhmHwq34qOAuCqe8brWQhdwWgpXOMfyy8csC1iUhzYoew8FnSDtm8FJZ370u67roiWlQV2/jYdCiH1HAo3Nv6v555HJFbqJJ8rfZaBwoi96JqQ6Z9BWORh2dx23Y99LYL2fx+28YhUDsWfDNxSJoc62WF+VJx1kX69inIQZgAAEEX8+Dn9jeMo2u8GtLLjVBkgA9qFVMwG2fQE9W91R/RAVTEVPbeJ9YhwoYMZIwogthsAvANJ43fJDqmqlLWhCQZuub+42wU29+t+HIFJOxPB2KyA2twu6HDwXpmSEzhzf3xVyZLZQ4rIhk4CSFlskml5BZ6cTdbVOVBAKtLrB5nRJwXE8LuE1CpThssJsni3XEkz6ERGFgggn8cG7q35d6UWFqndrZcgHDdJt0JB8ZOFkjhLO2lSattl2xEx5tdUEy+wEoP4B1VasznIIdKMKU2CIoaqEK7Jocfoc/T1bHbfndhn5fG2Hb4qB5Elx6yjPfRYv37jV6CTKpzpgmZ29P9/NG2yXOfdl3URzU3YQ/0XNB4P6MoTzZX1ErNSLznzGB/PzhSXbGR/BuDdGMhzMUJ+OoJTnq2wsRN1Oj2s3MXLuDbSEhaBn4NrcApbvWPwukxIMOLMZSspox48IXO7tMeC3pq6bmX1SmtLqcXQ2IJq3U0GxReUzml/oAz0aM9sIyi70H8hP9+O+pGIVyMlXngBuHUDVnJXuYMN6rof4NEgRDeUq/gJwNMkcNrKPUphRMbR7pmAaTp1TkwK4YSUfGdnUPanYG4uGBRVi7CPvAEcn3G/2eDjnbq+ybZURJVlWZVWxrhjwrXQVS559VAn0K2cYIRtkzfYIcqn8aV38DXfilO1ca9GEkBmQ796n/CZxuoQSeX7TylWS+BvC9doy1eSE8U/YnptXQ8Y/0vXngEyAI6yTsOkUbSOvsFZ2yMjxKSSzcJuVIA4haJmIwGEoByOmM4D0f9IVZpi9U0PLXUE5eWWRzTr6Rk52TMkRhQpZAFMDDiEci4w5z25FBQsRbwbew8VwU8QISSDc+NP1C04Fgfj0+/ERdDadXzfjuCFIkqzL9v90u8TwkX7XmZYFYrtBeOop+NyRAwVc6yIQ9YR2Ua0u2/Xh0gm+0QBzkQ3/VurJ/2DPms8+MLrduS/P+TZDXK+KLE5sULUYh86Yze7v1ZTdj0QTH8en3+BecjAe44rK1iG/74QcUUin1h0JQZkBYHcpl/u9nLmXkAAKyCYfQE0T3ccjdaKASmS8YVOtVguXQM="""
            
            try:
                # Decode base64 certificate with validation
                try:
                    pfx_data = base64.b64decode(self.certificate_base64)
                    logger.info("Successfully decoded PFX certificate from base64")
                except Exception as decode_error:
                    logger.error(f"Error decoding PFX certificate from base64: {str(decode_error)}")
                    raise AuthenticationError("Invalid base64-encoded PFX certificate") from decode_error
                
                # Load certificate and private key with enhanced error handling
                try:
                    private_key, certificate, _ = pkcs12.load_key_and_certificates(
                        pfx_data,
                        self.certificate_password.encode() if self.certificate_password else None,
                        default_backend()
                    )
                    logger.info("Successfully loaded certificate and private key")
                except Exception as cert_error:
                    logger.error(f"Error loading certificate: {str(cert_error)}")
                    raise AuthenticationError("Invalid PFX certificate or password") from cert_error
                
                # Validate certificate expiry
                if certificate.not_valid_after <= datetime.now():
                    raise AuthenticationError("Certificate has expired")
                
                # Get thumbprint and private key
                thumbprint = certificate.fingerprint(hashes.SHA1()).hex()
                private_key_pem = private_key.private_bytes(
                    encoding=serialization.Encoding.PEM,
                    format=serialization.PrivateFormat.PKCS8,
                    encryption_algorithm=serialization.NoEncryption()
                ).decode("utf-8")
                
                # Initialize MSAL client with retry logic
                authority = f"https://login.microsoftonline.com/{self.tenant_id}"
                app = msal.ConfidentialClientApplication(
                    self.client_id,
                    authority=authority,
                    client_credential={"private_key": private_key_pem, "thumbprint": thumbprint}
                )
                
                # Acquire token with retry logic
                scope = ["https://graph.microsoft.com/.default"]
                for attempt in range(MAX_RETRY_ATTEMPTS):
                    try:
                        result = app.acquire_token_for_client(scopes=scope)
                        
                        if "access_token" not in result:
                            error_desc = result.get('error_description', 'Unknown error')
                            if attempt < MAX_RETRY_ATTEMPTS - 1:
                                wait_time = INITIAL_RETRY_DELAY * (2 ** attempt)
                                logger.warning(f"Token acquisition failed (attempt {attempt + 1}): {error_desc}. Retrying in {wait_time}s")
                                time.sleep(wait_time)
                                continue
                            else:
                                raise AuthenticationError(f"Failed to acquire token: {error_desc}")
                        
                        # Set token expiry
                        self.token_expires_at = self._extract_token_expiry(result["access_token"])
                        if not self.token_expires_at:
                            self.token_expires_at = datetime.now() + timedelta(hours=1)
                        
                        logger.info(f"Token acquired successfully, expires at: {self.token_expires_at}")
                        return result["access_token"]
                        
                    except Exception as token_error:
                        if attempt < MAX_RETRY_ATTEMPTS - 1:
                            wait_time = INITIAL_RETRY_DELAY * (2 ** attempt)
                            logger.warning(f"Token acquisition error (attempt {attempt + 1}): {token_error}. Retrying in {wait_time}s")
                            time.sleep(wait_time)
                        else:
                            raise AuthenticationError(f"Token acquisition failed after {MAX_RETRY_ATTEMPTS} attempts") from token_error
                    
            except AuthenticationError:
                raise
            except Exception as e:
                logger.error(f"Unexpected error getting access token: {str(e)}", exc_info=True)
                raise AuthenticationError(f"Unexpected authentication error: {str(e)}") from e

    def _refresh_token_if_needed(self):
        """Refresh token if expired or expiring soon."""
        if self._is_token_expired():
            logger.info("Token expired or expiring soon, refreshing...")
            self.access_token = self._get_access_token()

    def _handle_throttling(self, response: requests.Response) -> bool:
        """Enhanced throttling handler with exponential backoff."""
        if response.status_code == 429:
            with self._rate_limit_lock:
                retry_after = int(response.headers.get("Retry-After", 1))
                
                if "TooManyRequests" in response.text or self.retry_count > 0:
                    wait_time = min(retry_after * (2 ** self.retry_count), MAX_RETRY_DELAY)
                    self.retry_count += 1
                else:
                    wait_time = retry_after
                    self.retry_count = 1
                
                logger.warning(f"Rate limit hit, waiting {wait_time} seconds (attempt {self.retry_count})")
                time.sleep(wait_time)
                self.last_retry_time = time.time()
                return True
        else:
            self.retry_count = 0
        return False

    def _validate_url(self, url: str) -> bool:
        """Validate URL format and security."""
        try:
            parsed = urlparse(url)
            if not parsed.scheme or not parsed.netloc:
                return False
            
            allowed_domains = ['graph.microsoft.com', 'graph.microsoft.us', 'microsoftgraph.com']
            if not any(domain in parsed.netloc.lower() for domain in allowed_domains):
                logger.warning(f"Potentially unsafe URL domain: {parsed.netloc}")
                return False
                
            return True
        except Exception:
            return False

    def _validate_api_response(self, response: requests.Response, expected_fields: List[str] = None) -> dict:
        """Validate API response structure and content."""
        try:
            content_type = response.headers.get('content-type', '').lower()
            if 'application/json' not in content_type and response.content:
                logger.warning(f"Unexpected content type: {content_type}")
            
            data = response.json() if response.content else {}
            
            if expected_fields:
                missing_fields = [field for field in expected_fields if field not in data]
                if missing_fields:
                    logger.warning(f"Missing expected fields in API response: {missing_fields}")
            
            if 'error' in data:
                error_info = data['error']
                error_code = error_info.get('code', 'Unknown')
                error_message = error_info.get('message', 'Unknown error')
                raise OneDriveError(f"API Error {error_code}: {error_message}")
            
            return data
            
        except ValueError as e:
            logger.error(f"Invalid JSON response: {e}")
            raise OneDriveError("API returned invalid JSON") from e
        except OneDriveError:
            raise
        except Exception as e:
            logger.error(f"Error validating API response: {e}")
            raise OneDriveError(f"Response validation error: {str(e)}") from e

    @retry_on_error(max_retries=3, initial_delay=1)
    def _make_request(self, url: str, method: str = "GET", timeout: int = REQUEST_TIMEOUT, stream: bool = False, **kwargs) -> requests.Response:
        """Enhanced request method with comprehensive error handling and retry logic."""
        self._refresh_token_if_needed()
        
        if not self._validate_url(url):
            logger.error(f"Invalid or unsafe URL: {url}")
            raise ValueError("Invalid URL format or unsafe domain")
        
        headers = {
            "Authorization": f"Bearer {self.access_token}",
            "Accept": "application/json",
            "Content-Type": "application/json;odata=verbose",
            "User-Agent": "OneDriveConnector/1.0"
        }
        
        if 'headers' in kwargs:
            headers.update(kwargs.pop('headers'))
        
        retryable_errors = [429, 500, 502, 503, 504]
        connection_errors = (
            requests.exceptions.ConnectionError,
            requests.exceptions.Timeout,
            requests.exceptions.ChunkedEncodingError
        )
        
        for attempt in range(MAX_RETRY_ATTEMPTS):
            try:
                if isinstance(timeout, int):
                    timeout_tuple = (CONNECT_TIMEOUT, timeout)
                else:
                    timeout_tuple = timeout
                
                response = requests.request(
                    method, 
                    url, 
                    headers=headers, 
                    timeout=timeout_tuple,
                    stream=stream,
                    **kwargs
                )
                
                if response.status_code == 429:
                    if self._handle_throttling(response):
                        continue
                
                if response.status_code in retryable_errors and attempt < MAX_RETRY_ATTEMPTS - 1:
                    wait_time = INITIAL_RETRY_DELAY * (2 ** attempt) + random.uniform(0, 1)
                    logger.warning(f"HTTP {response.status_code} error, retrying in {wait_time:.2f}s (attempt {attempt + 1})")
                    time.sleep(wait_time)
                    continue
                
                if response.status_code == 401:
                    logger.warning("Authentication failed, attempting token refresh")
                    with self._token_lock:
                        self.access_token = None
                        self._refresh_token_if_needed()
                        headers["Authorization"] = f"Bearer {self.access_token}"
                    if attempt < MAX_RETRY_ATTEMPTS - 1:
                        continue
                
                if response.status_code == 403:
                    error_text = response.text
                    if "Forbidden" in error_text or "Access denied" in error_text:
                        raise PermissionError(f"Insufficient permissions for {url}")
                
                response.raise_for_status()
                return response
                
            except connection_errors as e:
                if attempt < MAX_RETRY_ATTEMPTS - 1:
                    wait_time = INITIAL_RETRY_DELAY * (2 ** attempt) + random.uniform(0, 1)
                    logger.warning(f"Connection error: {str(e)}. Retrying in {wait_time:.2f}s (attempt {attempt + 1})")
                    time.sleep(wait_time)
                    continue
                else:
                    logger.error(f"Connection failed after {MAX_RETRY_ATTEMPTS} attempts: {str(e)}")
                    raise NetworkError(f"Network connection failed: {str(e)}") from e
            
            except requests.exceptions.HTTPError as e:
                if attempt < MAX_RETRY_ATTEMPTS - 1 and e.response.status_code in retryable_errors:
                    continue
                logger.error(f"HTTP error {e.response.status_code} for {url}: {str(e)}")
                raise NetworkError(f"HTTP error: {str(e)}") from e
            
            except requests.exceptions.RequestException as e:
                logger.error(f"Request failed for {url}: {str(e)}")
                raise NetworkError(f"Request failed: {str(e)}") from e

        raise NetworkError(f"Request failed after {MAX_RETRY_ATTEMPTS} attempts")

    def test_connection(self):
        """Test connection to Microsoft Graph with comprehensive validation."""
        try:
            url = f"{self.microsoft_graph_url}/me"
            response = self._make_request(url)
            data = self._validate_api_response(response, ['id'])
            logger.info("Connection test successful")
            return data
        except PermissionError as e:
            logger.error(f"Permission error during connection test: {str(e)}")
            return False
        except Exception as e:
            logger.error(f"Connection test failed: {str(e)}")
            return False

    def _app_permission(self, access_token: str) -> bool:
        """Check if token has app-only permissions with enhanced validation."""
        try:
            if not access_token or access_token.startswith("dummy_"):
                return self.test_mode
                
            token_parts = access_token.split('.')
            if len(token_parts) != 3:
                raise ValueError("Invalid JWT token format")
            
            decoded = jwt.decode(access_token, options={"verify_signature": False})
            has_roles = "roles" in decoded
            has_files_permission = "Files.Read.All" in decoded.get("roles", [])
            
            roles = decoded.get("roles", [])
            scopes = decoded.get("scp", "")
            logger.info(f"Token roles: {roles}, scopes: {scopes}")
            
            return has_roles and has_files_permission
            
        except Exception as e:
            logger.error(f"Error checking app permissions: {str(e)}", exc_info=True)
            return False

    def _load_roles(self) -> Dict[str, int]:
        """Load supported roles with validation."""
        roles = {"read": 1, "write": 2, "owner": 3}
        logger.debug(f"Loaded roles: {roles}")
        return roles

    def supports_groups(self) -> bool:
        """OneDrive does not support groups in this context."""
        return False

    def connect(self) -> bool:
        """Check if connected with comprehensive validation."""
        try:
            return (
                self.access_token is not None and 
                not self._is_token_expired() and 
                self.test_connection() is not False
            )
        except Exception as e:
            logger.error(f"Connection check failed: {str(e)}")
            return False

    def _check_file_accessibility(self, userid: str, driveid: str, fileid: str) -> bool:
        """Check if file is accessible before processing."""
        try:
            if not all([userid, driveid, fileid]):
                logger.warning("Missing required parameters for accessibility check")
                return False
                
            url = f"{self.microsoft_graph_url}/users/{quote(userid)}/drives/{quote(driveid)}/items/{quote(fileid)}"
            response = self._make_request(url)
            return response.status_code == 200
            
        except PermissionError:
            logger.warning(f"Insufficient permissions for file {fileid}")
            return False
        except requests.exceptions.HTTPError as e:
            if e.response and e.response.status_code == 404:
                logger.warning(f"File not found: {fileid}")
            return False
        except Exception as e:
            logger.error(f"Error checking file accessibility: {str(e)}")
            return False

    @contextmanager
    def _error_context(self, operation: str, **context):
        """Context manager for consistent error handling and logging."""
        try:
            logger.info(f"Starting operation: {operation}")
            yield
            logger.info(f"Completed operation: {operation}")
        except OneDriveError:
            raise
        except Exception as e:
            logger.error(f"Error in {operation}: {str(e)}", exc_info=True)
            raise OneDriveError(f"Operation '{operation}' failed: {str(e)}") from e

    def browse_files_sync(self, file_queue: Optional[Queue] = None) -> Dict:
        """Synchronous wrapper for browse_files with error handling."""
        with self._error_context("browse_files_sync"):
            return self.browse_files(file_queue)

    def download_file_streaming(self, file_path: str, chunk_size: int = MAX_CHUNK_SIZE) -> Generator[bytes, None, None]:
        """Stream file download to handle large files efficiently."""
        with self._error_context("download_file_streaming", file_path=file_path):
            if file_path == "Not Applicable":
                yield b"No Content Found"
                return
            
            if not self._validate_url(file_path):
                logger.error(f"Invalid file path: {file_path}")
                return
            
            if not file_path.endswith("/content"):
                file_path = f"{file_path}/content"
            
            response = self._make_request(file_path, method="GET", timeout=60, stream=True)
            
            total_size = 0
            hash_obj = hashlib.md5()
            
            try:
                for chunk in response.iter_content(chunk_size=chunk_size):
                    if chunk:
                        total_size += len(chunk)
                        hash_obj.update(chunk)
                        
                        if total_size > MAX_FILE_SIZE:
                            logger.warning(f"File {file_path} exceeds size limit: {total_size} bytes")
                            break
                        
                        yield chunk
                
                file_hash = hash_obj.hexdigest()
                logger.info(f"Downloaded {total_size} bytes, MD5: {file_hash}")
                
            finally:
                response.close()

    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        """Download file content with enhanced error handling and validation."""
        with self._error_context("download_file_sync", file_path=file_path):
            try:
                if file_path == "Not Applicable":
                    return b"No Content Found"
                
                file_data = bytearray()
                for chunk in self.download_file_streaming(file_path):
                    file_data.extend(chunk)
                
                if len(file_data) == 0:
                    logger.warning(f"Empty content for file {file_path}")
                    return b""
                
                return bytes(file_data)
                
            except OneDriveError:
                raise
            except Exception as e:
                logger.error(f"Failed to download file {file_path}: {str(e)}", exc_info=True)
                return None

    def get_site_users(self) -> List[Dict]:
        """Fetch all users or the signed-in user with comprehensive error handling."""
        with self._error_context("get_site_users"):
            all_users = []
            
            try:
                if not self._app_permission(self.access_token):
                    url = f"{self.microsoft_graph_url}/me"
                    response = self._make_request(url)
                    data = self._validate_api_response(response, ['id'])
                    
                    if not data.get('id'):
                        logger.warning(f"Current user has no ID: {data}")
                    else:
                        all_users.append(data)
                        logger.info(f"Retrieved current user: {data.get('mail', 'Unknown')}")
                else:
                    url = f"{self.microsoft_graph_url}/users"
                    page_count = 0
                    
                    while url and page_count < MAX_PAGES:
                        try:
                            response = self._make_request(url)
                            data = self._validate_api_response(response, ['value'])
                            
                            users_batch = data.get('value', [])
                            valid_users = []
                            
                            for user in users_batch:
                                if not user.get('id'):
                                    logger.warning(f"Skipping user with no ID: {user.get('mail', 'Unknown')}")
                                    continue
                                valid_users.append(user)
                            
                            all_users.extend(valid_users)
                            logger.info(f"Retrieved {len(valid_users)} valid users from page {page_count + 1}")
                            
                            url = data.get('@odata.nextLink')
                            page_count += 1
                            
                        except OneDriveError as e:
                            logger.warning(f"Error fetching users page {page_count + 1}: {str(e)}")
                            break
                
                logger.info(f"Total users retrieved: {len(all_users)}")
                return all_users
                
            except OneDriveError:
                raise
            except Exception as e:
                logger.error(f"Failed to retrieve site users: {str(e)}", exc_info=True)
                return []

    def fetch_all_folders_files_for_user(self, userid: str, folderId: Optional[str] = "root", seen: Optional[dict] = None, depth: int = 0) -> List[Dict]:
        """Fetch all folders and files for a user with comprehensive error handling."""
        with self._error_context("fetch_all_folders_files_for_user", userid=userid, folderId=folderId, depth=depth):
            try:
                if not userid:
                    logger.error("Missing userid")
                    return []
                
                if depth > MAX_RECURSION_DEPTH:
                    logger.warning(f"Max recursion depth {MAX_RECURSION_DEPTH} reached for folder {folderId}")
                    return []
                
                if seen is None:
                    seen = {}
                
                all_folders = []
                
                try:
                    url = f"{self.microsoft_graph_url}/users/{quote(userid)}/drive/items/{quote(folderId)}/children"
                    page_count = 0
                    
                    while url and page_count < MAX_PAGES:
                        try:
                            response = self._make_request(url)
                            data = self._validate_api_response(response)
                            
                            items = data.get('value', [])
                            all_folders.extend(items)
                            logger.debug(f"Fetched {len(items)} items from page {page_count + 1} for user {userid}")
                            
                            url = data.get('@odata.nextLink')
                            page_count += 1
                            
                        except OneDriveError as e:
                            logger.warning(f"Error fetching page {page_count + 1} for user {userid}: {str(e)}")
                            break
                            
                except OneDriveError as e:
                    logger.warning(f"Error fetching own files for user {userid}: {str(e)}")
                
                if folderId == "root":
                    try:
                        url = f"{self.microsoft_graph_url}/users/{quote(userid)}/drive/sharedWithMe"
                        page_count = 0
                        
                        while url and page_count < MAX_PAGES:
                            try:
                                response = self._make_request(url)
                                data = self._validate_api_response(response)
                                
                                shared_items = data.get('value', [])
                                all_folders.extend(shared_items)
                                logger.debug(f"Fetched {len(shared_items)} shared items from page {page_count + 1} for user {userid}")
                                
                                url = data.get('@odata.nextLink')
                                page_count += 1
                                
                            except OneDriveError as e:
                                logger.warning(f"Error fetching shared files page {page_count + 1} for user {userid}: {str(e)}")
                                break
                                
                    except OneDriveError as e:
                        logger.warning(f"Error fetching shared files for user {userid}: {str(e)}")
                
                for data in all_folders:
                    try:
                        if not data.get('id'):
                            logger.warning(f"Skipping item with no ID: {data.get('name', 'Unknown')}")
                            continue
                        
                        if "folder" in data:
                            if "remoteItem" in data:
                                drive_id = data.get("remoteItem", {}).get("parentReference", {}).get("driveId")
                                item_id = data.get("remoteItem", {}).get("id")
                                
                                if drive_id and item_id:
                                    try:
                                        shared_items = self._fetch_shared_folder_contents(userid, drive_id, item_id)
                                        for item in shared_items:
                                            if item.get('id') and item['id'] not in seen:
                                                seen[item["id"]] = item
                                            elif not item.get('id'):
                                                logger.warning(f"Skipping shared item with no ID: {item.get('name', 'Unknown')}")
                                    except OneDriveError as e:
                                        logger.warning(f"Error fetching shared folder contents for {data.get('name')}: {str(e)}")
                                else:
                                    logger.warning(f"Skipping shared folder {data.get('name', 'Unknown')}: missing driveId or itemId")
                            else:
                                folder_id = data.get('id')
                                if folder_id and depth < MAX_RECURSION_DEPTH:
                                    try:
                                        self.fetch_all_folders_files_for_user(userid, folder_id, seen, depth + 1)
                                    except OneDriveError as e:
                                        logger.warning(f"Error processing folder {folder_id}: {str(e)}")
                        
                        elif "file" in data:
                            file_id = data.get('id')
                            if file_id and file_id not in seen:
                                drive_id = (
                                    data.get('remoteItem', {}).get('parentReference', {}).get('driveId') or
                                    data.get('parentReference', {}).get('driveId')
                                )
                                
                                if drive_id and self._check_file_accessibility(userid, drive_id, file_id):
                                    seen[file_id] = data
                                else:
                                    logger.warning(f"File {data.get('name')} is not accessible, skipping")
                            elif not file_id:
                                logger.warning(f"Skipping file with no ID: {data.get('name', 'Unknown')}")
                        else:
                            logger.warning(f"Skipping item with no folder or file facet: {data.get('name', 'Unknown')}")
                    
                    except Exception as e:
                        logger.warning(f"Error processing item {data.get('name', 'Unknown')}: {str(e)}")
                        continue
                
                result_files = list(seen.values())
                logger.info(f"Retrieved {len(result_files)} files for user {userid} at depth {depth}")
                return result_files
                
            except OneDriveError:
                raise
            except Exception as e:
                logger.error(f"Error in fetch_all_folders_files_for_user: {str(e)}", exc_info=True)
                return []

    def _fetch_shared_folder_contents(self, userid: str, drive_id: str, item_id: str, depth: int = 0) -> List[Dict]:
        """Recursively fetch contents of a shared folder with depth limiting."""
        with self._error_context("fetch_shared_folder_contents", userid=userid, drive_id=drive_id, item_id=item_id):
            try:
                if not drive_id or not item_id:
                    logger.warning(f"Invalid drive_id ({drive_id}) or item_id ({item_id})")
                    return []
                
                if depth > MAX_RECURSION_DEPTH:
                    logger.warning(f"Max recursion depth reached for shared folder {item_id}")
                    return []
                
                all_files = []
                url = f"{self.microsoft_graph_url}/drives/{quote(drive_id)}/items/{quote(item_id)}/children"
                page_count = 0
                
                while url and page_count < MAX_PAGES:
                    try:
                        response = self._make_request(url)
                        data = self._validate_api_response(response)
                        
                        children = data.get("value", [])
                        
                        for child in children:
                            try:
                                if not child.get('id'):
                                    logger.warning(f"Skipping child item with no ID: {child.get('name', 'Unknown')}")
                                    continue
                                
                                if "folder" in child:
                                    nested_files = self._fetch_shared_folder_contents(
                                        userid, drive_id, child["id"], depth + 1
                                    )
                                    all_files.extend(nested_files)
                                else:
                                    all_files.append(child)
                                    
                            except Exception as e:
                                logger.warning(f"Error processing shared folder child {child.get('name', 'Unknown')}: {str(e)}")
                                continue
                        
                        url = data.get("@odata.nextLink")
                        page_count += 1
                        
                    except OneDriveError as e:
                        logger.warning(f"Error fetching shared folder contents page {page_count + 1}: {str(e)}")
                        break
                
                logger.debug(f"Retrieved {len(all_files)} files from shared folder {item_id}")
                return all_files
                
            except OneDriveError:
                raise
            except Exception as e:
                logger.error(f"Error fetching shared folder contents: {str(e)}", exc_info=True)
                return []

    def browse_files(self, file_queue: Optional[Queue] = None) -> List[Dict]:
        """Fetch all files for all users with comprehensive error handling and resilience."""
        with self._error_context("browse_files"):
            all_tenant_files = []
            failed_users = []
            successful_users = []
            
            all_users = self.get_site_users()
            logger.info(f"Processing {len(all_users)} users")
            
            for user in all_users:
                userid = user.get('id')
                user_email = user.get('mail', user.get('userPrincipalName', 'Unknown'))
                
                if not userid:
                    logger.warning(f"Skipping user with no ID: {user_email}")
                    failed_users.append(user_email)
                    continue
                
                try:
                    logger.info(f"Processing user: {user_email} (ID: {userid})")
                    all_files_for_user = self.fetch_all_folders_files_for_user(userid)
                    
                    if all_files_for_user:
                        data = {"user": userid, "files": all_files_for_user}
                        all_tenant_files.append(data)
                        successful_users.append(user_email)
                        logger.info(f"Successfully processed {len(all_files_for_user)} files for user {user_email}")
                    else:
                        logger.warning(f"No files found for user {user_email}")
                        successful_users.append(user_email)
                        
                except OneDriveError as e:
                    logger.error(f"OneDrive error processing user {user_email}: {str(e)}")
                    failed_users.append(user_email)
                    continue
                except Exception as e:
                    logger.error(f"Unexpected error processing user {user_email}: {str(e)}", exc_info=True)
                    failed_users.append(user_email)
                    continue
            
            logger.info(f"User processing complete: {len(successful_users)} successful, {len(failed_users)} failed")
            if failed_users:
                logger.warning(f"Failed users: {failed_users}")
            
            try:
                standard_format_files = self.standarized_files(all_tenant_files)
                logger.info(f"Total standardized documents: {len(standard_format_files)}")
                
                return standard_format_files
                
            except Exception as e:
                logger.error(f"Error standardizing files: {str(e)}", exc_info=True)
                raise OneDriveError(f"File standardization failed: {str(e)}") from e

    def standarized_files(self, all_files: List[Dict]) -> List[Dict]:
        """Convert files to standardized format with comprehensive error handling."""
        with self._error_context("standarized_files"):
            standardized_documents = []
            skipped_files = []
            processed_files = 0
            
            for data in all_files:
                try:
                    userid = data.get('user')
                    if not userid:
                        logger.warning("Skipping data with no user ID")
                        continue
                    
                    files = data.get('files', [])
                    logger.debug(f"Processing {len(files)} files for user {userid}")
                    
                    for file in files:
                        try:
                            file_id = file.get('id')
                            file_name = file.get('name', 'unknown')
                            
                            if not file_id or not file_name:
                                logger.warning(f"Skipping file with missing id or name: {file}")
                                skipped_files.append(f"Missing ID/name: {file_name}")
                                continue
                            
                            file_size = file.get('size', 0)
                            if file_size > MAX_FILE_SIZE:
                                logger.warning(f"Skipping file {file_name} due to size: {file_size} bytes")
                                skipped_files.append(f"Size too large: {file_name}")
                                continue
                            
                            driveid = (
                                file.get('remoteItem', {}).get('parentReference', {}).get('driveId') or
                                file.get('parentReference', {}).get('driveId')
                            )
                            if not driveid:
                                logger.warning(f"Skipping file {file_name} due to missing driveId")
                                skipped_files.append(f"Missing driveId: {file_name}")
                                continue
                            
                            download_url = f"{self.microsoft_graph_url}/users/{quote(userid)}/drives/{quote(driveid)}/items/{quote(file_id)}/content"
                            
                            try:
                                user_permission_detail, role_permissions = self.get_file_users(userid, driveid, file_id)
                                logger.debug(f"User permissions for file {file_id}: {user_permission_detail}")
                            except Exception as perm_error:
                                logger.warning(f"Error getting permissions for file {file_name}: {str(perm_error)}")
                                user_permission_detail, role_permissions = {}, []
                            
                            doc = {
                                "filename": file_name,
                                "file_source_path": download_url,
                                "origin": self.connector_type,
                                "user_permissions": list(user_permission_detail.keys()),
                                "role_permissions": role_permissions,
                                "metadata": {
                                    "file_id": file_id,
                                    "file_type": file.get('file', {}).get('mimeType'),
                                    "created_by": file.get('createdBy', {}).get('user', {}).get('displayName'),
                                    "created_date": file.get('createdDateTime'),
                                    "last_modified_by": file.get('lastModifiedBy', {}).get('user', {}).get('displayName'),
                                    "last_modified_date": file.get('lastModifiedDateTime'),
                                    "size": file_size,
                                    "web_url": file.get('webUrl'),
                                    "parent_folder_id": file.get('parentReference', {}).get('id'),
                                    "parent_folder_path": file.get('parentReference', {}).get('path'),
                                    "role_permissions": user_permission_detail,
                                    "user_id": userid,
                                    "drive_id": driveid,
                                    "file_id": file_id,
                                    "hash": file.get('file', {}).get('hashes', {})
                                }
                            }
                            
                            try:
                                content_bytes = self.download_file_sync(download_url)
                                if content_bytes is not None:
                                    doc['raw_content'] = base64.b64encode(content_bytes).decode('utf-8')
                                    logger.debug(f"Downloaded content for file {file_name} ({len(content_bytes)} bytes)")
                                else:
                                    doc['raw_content'] = None
                                    logger.warning(f"Failed to download content for file {file_name}")
                            except Exception as download_error:
                                logger.error(f"Error downloading file {file_name}: {str(download_error)}")
                                doc['raw_content'] = None
                            
                            standardized_documents.append(doc)
                            processed_files += 1
                            
                            logger.info(f"Successfully processed file: {file_name} (ID: {file_id}) for user {userid}")
                            
                        except Exception as file_error:
                            logger.error(f"Error processing file {file.get('name', 'Unknown')}: {str(file_error)}", exc_info=True)
                            skipped_files.append(f"Processing error: {file.get('name', 'Unknown')}")
                            continue
                
                except Exception as user_error:
                    logger.error(f"Error processing user data: {str(user_error)}", exc_info=True)
                    continue
            
            logger.info(f"File processing complete: {processed_files} processed, {len(skipped_files)} skipped")
            if skipped_files:
                logger.debug(f"Skipped files: {skipped_files[:10]}...")
            
            return standardized_documents

    def get_file_users(self, userid: str, driveid: str, fileid: str) -> tuple[Dict, List]:
        """Fetch users and roles associated with a file with comprehensive error handling."""
        with self._error_context("get_file_users", userid=userid, driveid=driveid, fileid=fileid):
            user_permissions = {}
            role_permissions = []
            valid_roles = self._load_roles()
            
            try:
                if not all([userid, driveid, fileid]):
                    logger.warning(f"Missing parameters: userid={userid}, driveid={driveid}, fileid={fileid}")
                    return {}, []
                
                url = f"{self.microsoft_graph_url}/users/{quote(userid)}/drives/{quote(driveid)}/items/{quote(fileid)}/permissions"
                
                try:
                    permissions_response = self._make_request(url)
                    data = self._validate_api_response(permissions_response)
                    
                except PermissionError:
                    logger.warning(f"Insufficient permissions to get file permissions for {fileid}")
                    return {}, []
                except requests.exceptions.HTTPError as e:
                    if e.response and e.response.status_code == 404:
                        logger.warning(f"File permissions not found for {fileid}")
                    return {}, []
                
                permissions = data.get('value', [])
                logger.debug(f"Found {len(permissions)} permission entries for file {fileid}")
                
                for permission in permissions:
                    try:
                        if permission.get('grantedTo', {}).get('user'):
                            user = permission['grantedTo']['user']
                            email = user.get('email')
                            if email:
                                roles = [role for role in permission.get('roles', []) if role in valid_roles]
                                if roles:
                                    if email not in user_permissions:
                                        user_permissions[email] = roles
                                    else:
                                        user_permissions[email].extend(roles)
                                        user_permissions[email] = list(set(user_permissions[email]))
                        
                        elif permission.get('grantedToIdentities', []):
                            for identity in permission['grantedToIdentities']:
                                user = identity.get('user')
                                if user:
                                    email = user.get('email')
                                    if email:
                                        roles = [role for role in permission.get('roles', []) if role in valid_roles]
                                        if roles:
                                            if email not in user_permissions:
                                                user_permissions[email] = roles
                                            else:
                                                user_permissions[email].extend(roles)
                                                user_permissions[email] = list(set(user_permissions[email]))
                        
                        elif permission.get('link'):
                            link_type = permission.get('link', {}).get('type', 'unknown')
                            logger.debug(f"Found link permission of type: {link_type}")
                            
                    except Exception as perm_error:
                        logger.warning(f"Error processing permission entry: {str(perm_error)}")
                        continue
                
                for roles in user_permissions.values():
                    for role in roles:
                        if role in valid_roles:
                            role_permissions.append(valid_roles[role])
                
                role_permissions = list(set(role_permissions))
                
                logger.debug(f"Final permissions for file {fileid}: users={len(user_permissions)}, roles={role_permissions}")
                return user_permissions, role_permissions
                
            except OneDriveError:
                raise
            except Exception as e:
                logger.error(f"Error fetching users for file {fileid}: {str(e)}", exc_info=True)
                return {}, []

class OnedriveConnector(BaseConnector):
    """Enhanced OneDrive connector with comprehensive error handling."""
    connector_type: Literal['onedrive'] = "onedrive"
    name: str = "OneDrive Connector"
    
    tenant_id: str = Field(..., description="Microsoft tenant ID")
    client_id: str = Field(..., description="Application client ID")
    certificate_base64: Optional[str] = Field(None, description="Base64 encoded certificate")
    certificate_password: Optional[str] = Field(None, description="Certificate password")
    test_mode: bool = Field(False, description="Enable test mode")
    
    _integration: Optional[OneDriveIntegration] = None

    def connect(self):
        """Initialize OneDriveIntegration with comprehensive error handling."""
        try:
            self._integration = OneDriveIntegration(
                tenant_id=self.tenant_id,
                client_id=self.client_id,
                certificate_base64=self.certificate_base64,
                certificate_password=self.certificate_password,
                test_mode=self.test_mode
            )
            
            if self._integration.access_token:
                if self._integration.test_connection() is not False:
                    logger.info("OneDrive Integration connected and verified successfully")
                    return True
                else:
                    logger.error("OneDrive Integration connection verification failed")
                    return False
            else:
                logger.error("OneDrive Integration failed to obtain access token")
                return False
                
        except AuthenticationError as e:
            logger.error(f"Authentication failed: {str(e)}")
            return False
        except OneDriveError as e:
            logger.error(f"OneDrive connection failed: {str(e)}")
            return False
        except Exception as e:
            logger.error(f"Unexpected connection error: {str(e)}", exc_info=True)
            return False

    def test_connection(self) -> bool:
        """Test connection with enhanced validation."""
        try:
            if self._integration is None:
                logger.error("Integration not initialized - call connect() first")
                return False
            
            result = self._integration.test_connection()
            if result and result is not False:
                logger.info("Connection test successful")
                return True
            else:
                logger.error("Connection test failed")
                return False
                
        except PermissionError as e:
            logger.error(f"Permission error during connection test: {str(e)}")
            return False
        except OneDriveError as e:
            logger.error(f"OneDrive error during connection test: {str(e)}")
            return False
        except Exception as e:
            logger.error(f"Unexpected error during connection test: {str(e)}", exc_info=True)
            return False

    def browse_files_sync(self, file_queue: Optional[Queue] = None) -> Dict[str, List]:
        """Browse files synchronously with enhanced error handling."""
        try:
            if self._integration is None:
                logger.error("Integration not initialized - call connect() first")
                return {"files": [], "groups": []}
            
            files = self._integration.browse_files(file_queue)
            return {"files": files, "groups": []}
            
        except OneDriveError as e:
            logger.error(f"OneDrive error browsing files: {str(e)}")
            return {"files": [], "groups": []}
        except Exception as e:
            logger.error(f"Unexpected error browsing files: {str(e)}", exc_info=True)
            return {"files": [], "groups": []}

    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        """Download file synchronously with enhanced error handling."""
        try:
            if self._integration is None:
                logger.error("Integration not initialized - call connect() first")
                return None
            
            return self._integration.download_file_sync(file_path)
            
        except OneDriveError as e:
            logger.error(f"OneDrive error downloading file: {str(e)}")
            return None
        except Exception as e:
            logger.error(f"Unexpected error downloading file: {str(e)}", exc_info=True)
            return None

    def get_file_users(self, userid: str, driveid: str, fileid: str) -> tuple[Dict, List]:
        """Get file users with enhanced error handling."""
        try:
            if self._integration is None:
                logger.error("Integration not initialized - call connect() first")
                return {}, []
            
            return self._integration.get_file_users(userid, driveid, fileid)
            
        except OneDriveError as e:
            logger.error(f"OneDrive error getting file users: {str(e)}")
            return {}, []
        except Exception as e:
            logger.error(f"Unexpected error getting file users: {str(e)}", exc_info=True)
            return {}, []

if __name__ == "__main__":
    try:
        connector = OnedriveConnector(
            tenant_id="123",
            client_id="123",
            certificate_base64="123",
            certificate_password="123",
            test_mode=True
        )
        
        if connector.connect():
            logger.info("Connector connected successfully")
            
            if connector.test_connection():
                logger.info("Connection test passed")
                
                result = connector.browse_files_sync()
                logger.info(f"Found {len(result.get('files', []))} files")
                
                all_data = connector.get_file_users(
                    userid="31bf8af35d3a1db7",
                    driveid="915ef3720d8cf483",
                    fileid="915EF3720D8CF483!s72af73ddcf114d8887cde4ee343e0406"
                )
                logger.info(f"File users data: {all_data}")
            else:
                logger.error("Connection test failed")
        else:
            logger.error("Failed to connect")
            
    except KeyboardInterrupt:
        logger.info("Operation interrupted by user")
    except Exception as e:
        logger.error(f"Main execution error: {str(e)}", exc_info=True)