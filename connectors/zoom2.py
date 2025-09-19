import os
import sys
import re
import logging
import hashlib
from datetime import datetime
from typing import Dict, Optional, List, Tuple, Any, Union, Literal
from queue import Queue
from functools import wraps
from urllib.parse import quote, urlparse, quote_plus
import base64
import requests
import jwt
from pydantic import Field, BaseModel, validator

# Add shared_utils to Python path
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

# Shared utility imports
from shared_utils.standard_document_model import StandardizedDocument
from shared_utils.logging_config import configure_logger
from shared_utils.connector_models import BaseConnector, retry_on_error

logger = configure_logger(__name__)

# Account ID : dQs-pMacRi6oSbOUcrLvCw
# Client ID : fkaKfBTqT2SCM8XOf5i7KA
# Client Password : 0KjiAkE8iHJmtvl8TjQg0mq3TE3paSDs


# Constants
DEFAULT_BATCH_SIZE = 300  # Zoom max page_size is 300
MAX_ATTACHMENT_SIZE = 25 * 1024 * 1024  # 25 MB
MAX_PAGES = 200  # Max pagination pages to prevent infinite loops
MAX_CONV_PAGES = 20  # Max for recordings per meeting (though not directly applicable)
MAX_ATTACH_PAGES = 10  # Max for recording files (though usually few)
REQUEST_TIMEOUT = 30  # Default timeout in seconds
DOWNLOAD_TIMEOUT = 60  # Longer for downloads
DANGEROUS_EXTENSIONS = ['.exe', '.scr', '.bat', '.cmd', '.pif', '.js', '.vbs']

class ZoomAPIError(Exception):
    """Custom exception for Zoom API errors"""
    def __init__(self, message: str, status_code: Optional[int] = None):
        self.status_code = status_code
        super().__init__(message)

class ZoomIntegration:
    def __init__(
        self,
        account_id: str,
        client_id: str,
        client_secret: str,
        batch_size: int = DEFAULT_BATCH_SIZE,
        max_attachment_size: int = MAX_ATTACHMENT_SIZE,
        enable_attachments: bool = True,
        from_date: Optional[str] = None,  # Format: YYYY-MM-DD
        to_date: Optional[str] = None,    # Format: YYYY-MM-DD
        test_mode: bool = True,
    ):
        self.connector_type = "zoom"
        self.name = "Zoom Connector"
        self.zoom_api_url = "https://api.zoom.us/v2"
        self.account_id = account_id
        self.client_id = client_id
        self.client_secret = client_secret
        self.batch_size = batch_size
        self.max_attachment_size = max_attachment_size
        self.enable_attachments = enable_attachments
        self.from_date = from_date
        self.to_date = to_date
        self.test_mode = test_mode
        self.access_token = None
        self.app_permission = False
        self.stats: Dict[str, int] = {
            'processed_users': 0,
            'processed_recordings': 0,
            'processed_attachments': 0,
            'errors': 0,
            'skipped_items': 0
        }

        # Validate parameters
        self._validate_init_params()

        # Get access token
        self.access_token = self._get_access_token()
        if self.access_token:
            self.app_permission = self._app_permission(self.access_token)

    def _validate_init_params(self):
        if not self.test_mode:
            if not self.account_id or not self.account_id.strip():
                raise ValueError("Invalid or missing account_id")
            if not self.client_id or not self.client_id.strip():
                raise ValueError("Invalid or missing client_id")
            if not self.client_secret or not self.client_secret.strip():
                raise ValueError("Invalid or missing client_secret")
        if self.batch_size < 1 or self.batch_size > 300:
            raise ValueError("batch_size must be between 1 and 300")
        if self.max_attachment_size < 0:
            raise ValueError("max_attachment_size cannot be negative")
        # Optional date validation
        if self.from_date:
            try:
                datetime.strptime(self.from_date, "%Y-%m-%d")
            except ValueError:
                raise ValueError("from_date must be in YYYY-MM-DD format")
        if self.to_date:
            try:
                datetime.strptime(self.to_date, "%Y-%m-%d")
            except ValueError:
                raise ValueError("to_date must be in YYYY-MM-DD format")

    def _get_access_token(self) -> Optional[str]:
        if self.test_mode:
            logger.info("Test mode enabled - returning dummy access token")
            return "dummy_zoom_access_token"
        
        try:
            url = "https://api.zoom.us/oauth/token"
            params = {
                "grant_type": "account_credentials",
                "account_id": self.account_id
            }
            auth = base64.b64encode(f"{self.client_id}:{self.client_secret}".encode()).decode()
            headers = {
                "Authorization": f"Basic {auth}"
            }
            response = requests.post(url, params=params, headers=headers, timeout=REQUEST_TIMEOUT)
            response.raise_for_status()
            data = response.json()
            return data.get("access_token")
        except requests.exceptions.HTTPError as he:
            logger.error(f"HTTP error getting access token: {str(he)}")
            return None
        except Exception as e:
            logger.error(f"Unexpected error getting access token: {str(e)}", exc_info=True)
            return None

    def _app_permission(self, access_token: str) -> bool:
        try:
            if self.test_mode:
                logger.info("Test mode - assuming app permissions")
                return False
            
            if not access_token:
                return False
            
            decoded = jwt.decode(access_token, options={"verify_signature": False})
            scopes = decoded.get("scope", "").split()
            # Check for admin-level scopes, e.g., recording:read:admin
            return any(scope.endswith(":admin") for scope in scopes)
        except Exception as e:
            logger.error(f"Error checking app permissions: {str(e)}")
            return False

    @retry_on_error(max_retries=3, initial_delay=1)
    def _make_request(
        self,
        url: str,
        method: str = "GET",
        headers: Optional[Dict] = None,
        params: Optional[Dict] = None,
        timeout: int = REQUEST_TIMEOUT
    ) -> requests.Response:
        if not self.access_token:
            raise ZoomAPIError("No access token available")
        default_headers = {
            "Authorization": f"Bearer {self.access_token}",
            "Accept": "application/json",
            "Content-Type": "application/json"
        }
        if headers:
            default_headers.update(headers)
        try:
            response = requests.request(method, url, headers=default_headers, params=params, timeout=timeout)
            response.raise_for_status()
            return response
        except requests.exceptions.HTTPError as he:
            raise ZoomAPIError(f"HTTP error: {str(he)}", status_code=response.status_code if 'response' in locals() else None) from he
        except requests.exceptions.Timeout:
            raise ZoomAPIError("Request timeout")
        except requests.exceptions.ConnectionError:
            raise ZoomAPIError("Connection error")
        except Exception as e:
            raise ZoomAPIError(f"Unexpected request error: {str(e)}")

    def test_connection(self) -> bool:
        if self.test_mode:
            logger.info("Test mode - skipping real connection test")
            return True

        try:
            url = f"{self.zoom_api_url}/users/me"
            response = self._make_request(url)
            return response.status_code == 200
        except ZoomAPIError as ze:
            logger.error(f"Connection test failed: {str(ze)}")
            return False
        except Exception as e:
            logger.error(f"Unexpected error in test_connection: {str(e)}")
            return False

    def supports_groups(self) -> bool:
        return False  # Can be True if implementing groups, but False for simplicity

    def get_site_users(self) -> List[Dict]:
        try:
            all_users = []
            if not self.app_permission:
                url = f"{self.zoom_api_url}/users/me"
                response = self._make_request(url)
                user_data = response.json()
                if user_data.get('id'):
                    all_users.append(user_data)
                else:
                    logger.warning("Skipping /me response without ID")
                    self.stats['skipped_items'] += 1
            else:
                url = f"{self.zoom_api_url}/users"
                params = {"page_size": self.batch_size, "status": "active"}
                page_count = 0
                while url and page_count < MAX_PAGES:
                    response = self._make_request(url, params=params)
                    data = response.json()
                    users_batch = data.get('users', [])
                    for user in users_batch:
                        if user.get('id'):
                            all_users.append(user)
                        else:
                            self.stats['skipped_items'] += 1
                            logger.warning("Skipping user without ID")
                    next_page_token = data.get('next_page_token')
                    if next_page_token:
                        params["next_page_token"] = next_page_token
                    else:
                        break
                    page_count += 1
            logger.info(f"Retrieved {len(all_users)} users")
            return all_users
        except ZoomAPIError as ze:
            if ze.status_code in [403, 404]:
                logger.warning(f"Permission denied or users not found: {str(ze)}")
            else:
                logger.error(f"Error retrieving users: {str(ze)}")
            self.stats['errors'] += 1
            return []
        except Exception as e:
            logger.error(f"Unexpected error getting users: {str(e)}", exc_info=True)
            self.stats['errors'] += 1
            return []

    def _find_all_recordings(self, user_id: str) -> List[Dict]:
        if not user_id or not user_id.strip():
            logger.warning("Empty user ID provided to _find_all_recordings")
            return []

        try:
            all_recordings = []  # List of meeting recordings
            url = f"{self.zoom_api_url}/users/{quote(user_id)}/recordings"
            params = {"page_size": self.batch_size}
            if self.from_date:
                params["from"] = self.from_date
            if self.to_date:
                params["to"] = self.to_date
            page_count = 0
            while url and page_count < MAX_PAGES:
                response = self._make_request(url, params=params)
                data = response.json()
                recordings_batch = data.get('meetings', [])
                for recording in recordings_batch:
                    if recording.get('uuid'):
                        all_recordings.append(recording)
                    else:
                        self.stats['skipped_items'] += 1
                        logger.warning("Skipping recording without UUID")
                next_page_token = data.get('next_page_token')
                if next_page_token:
                    params["next_page_token"] = next_page_token
                else:
                    break
                page_count += 1
            logger.info(f"Retrieved {len(all_recordings)} recordings for user {user_id}")
            return all_recordings
        except ZoomAPIError as ze:
            logger.error(f"Error fetching recordings for user {user_id}: {str(ze)}")
            self.stats['errors'] += 1
            return []
        except Exception as e:
            logger.error(f"Unexpected error fetching recordings for user {user_id}: {str(e)}", exc_info=True)
            self.stats['errors'] += 1
            return []

    def _validate_recording_data(self, recording_data: Dict) -> bool:
        try:
            required_fields = ['uuid', 'id']
            for field in required_fields:
                if not recording_data.get(field):
                    logger.warning(f"Recording missing required field '{field}': {recording_data.get('topic', 'No topic')}")
                    return False
            return True
        except Exception as e:
            logger.error(f"Error validating recording data: {str(e)}")
            return False

    def get_all_files_from_recording(self, user_id: str, recording_uuid: str) -> Tuple[List[Dict], List[str], List[Dict]]:
        if not user_id or not recording_uuid:
            logger.warning("User ID or Recording UUID is missing")
            return [], [], []

        try:
            # In Zoom, recording files are fetched directly in the recordings list
            # But to mirror structure, fetch the specific recording
            url = f"{self.zoom_api_url}/meetings/{quote_plus(quote_plus(recording_uuid))}/recordings"  # Double quote for UUIDs with /
            response = self._make_request(url)
            data = response.json()
            
            recording_files = data.get('recording_files', [])
            host_email = data.get('host_email', '')
            user_permissions = [host_email] if host_email else []
            attachment_list = [file.get('id') for file in recording_files if file.get('id')]

            # Process files
            processed_files = []
            for file in recording_files:
                processed_file, file_permissions, file_attachments = self._process_recording_file(file)
                if processed_file:
                    processed_files.append(processed_file)
                    user_permissions.extend(file_permissions)
                    attachment_list.extend(file_attachments)

            logger.info(f"Processed {len(processed_files)} files from recording {recording_uuid} for user {user_id}")
            return processed_files, list(set(user_permissions)), attachment_list

        except ZoomAPIError as e:
            logger.error(f"API error fetching recording {recording_uuid}: {str(e)}")
            self.stats['errors'] += 1
            return [], [], []
        except Exception as e:
            logger.error(f"Unexpected error fetching recording {recording_uuid}: {str(e)}", exc_info=True)
            self.stats['errors'] += 1
            return [], [], []

    def _process_recording_file(self, file: Dict) -> Tuple[Optional[Dict], List[str], List[str]]:
        try:
            file_id = file.get('id')
            if not file_id:
                logger.warning("File missing ID")
                return None, [], []
            
            # Permissions: empty for now, as we use host
            permissions = []

            # Build file data
            file_data = {
                "file_id": file_id,
                "file_type": file.get('file_type', 'unknown'),
                "recording_type": file.get('recording_type', 'unknown'),
                "download_url": file.get('download_url', ''),
                "size": file.get('file_size', 0),
            }

            return file_data, permissions, [file_id]

        except Exception as e:
            logger.error(f"Error processing recording file: {str(e)}", exc_info=True)
            return None, [], []

    def _safe_get_nested_value(self, data: Dict, path: str, default: Any = None) -> Any:
        keys = path.split('.')
        current = data
        for key in keys:
            if isinstance(current, dict):
                current = current.get(key, default)
            else:
                return default
        return current

    def find_all_recording_files(self, user_id: str, recording_uuid: str) -> List[Dict]:
        if not user_id or not recording_uuid:
            logger.warning("User ID or Recording UUID is missing for find_all_recording_files")
            return []

        try:
            url = f"{self.zoom_api_url}/meetings/{quote_plus(quote_plus(recording_uuid))}/recordings"
            response = self._make_request(url)
            data = response.json()

            recording_files = data.get('recording_files', [])

            # Validate files
            valid_files = []
            for file in recording_files:
                if self._validate_file_data(file):
                    valid_files.append(file)
                else:
                    self.stats['skipped_items'] += 1

            logger.info(f"Found {len(valid_files)} files for recording {recording_uuid} of user {user_id}")
            return valid_files

        except ZoomAPIError as e:
            if e.status_code == 404:
                logger.warning(f"Recording {recording_uuid} not found for user {user_id}")
            else:
                logger.error(f"Error fetching files for recording {recording_uuid}: {str(e)}")
            self.stats['errors'] += 1
            return []
        except Exception as e:
            logger.error(f"Unexpected error fetching files for recording {recording_uuid}: {str(e)}", exc_info=True)
            self.stats['errors'] += 1
            return []

    def _validate_file_data(self, file: Dict) -> bool:
        try:
            if not file.get('id'):
                logger.warning("File missing ID")
                return False

            if not file.get('download_url'):
                logger.warning("File missing download_url")
                return False

            size = file.get('file_size', 0)
            if size > self.max_attachment_size:
                logger.warning(f"File too large: {size} bytes")
                return False

            filename = file.get('file_type', '').lower() + '.' + file.get('recording_type', '').lower()
            if any(filename.endswith(ext) for ext in DANGEROUS_EXTENSIONS):
                logger.warning(f"Potentially dangerous file: {filename}")
                # Proceed but log

            return True

        except Exception as e:
            logger.error(f"Error validating file: {str(e)}")
            return False

    def download_file(self, download_url: str) -> Optional[bytes]:
        if not download_url:
            logger.warning("Missing download_url")
            return None

        try:
            response = self._make_request(download_url, timeout=DOWNLOAD_TIMEOUT)
            
            if not response.content:
                logger.warning(f"Empty file content from {download_url}")
                return b""

            content_size = len(response.content)
            if content_size > self.max_attachment_size:
                logger.error(f"File exceeds size limit: {content_size}")
                return None

            logger.info(f"Successfully downloaded file ({content_size} bytes) from {download_url}")
            return response.content

        except ZoomAPIError as e:
            if e.status_code == 404:
                logger.warning(f"File not found at {download_url}")
            else:
                logger.error(f"Failed to download file: {str(e)}")
            self.stats['errors'] += 1
            return None
        except Exception as e:
            logger.error(f"Unexpected error downloading file: {str(e)}", exc_info=True)
            self.stats['errors'] += 1
            return None

    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        return self.download_file(file_path)

    def format_recording_id(self, recording_uuid: str) -> str:
        if not recording_uuid or not recording_uuid.strip():
            logger.warning("Empty recording UUID provided")
            return "zoom-unknown"
        return f"zoom-{recording_uuid.strip()}"

    def format_meeting_id(self, meeting_id: str) -> str:
        if not meeting_id or not meeting_id.strip():
            logger.warning("Empty meeting ID provided")
            return "zoom-meeting-unknown"
        return f"zoom-meeting-{meeting_id.strip()}"

    def format_file_id(self, recording_uuid: str, file_id: Union[str, int]) -> str:
        if not recording_uuid or not file_id:
            logger.warning("Empty recording_uuid or file_id provided")
            return "zoom-file-unknown"
        return f"zoom-{recording_uuid.strip()}-file-{str(file_id)}"

    def browse_recordings(self, file_queue: Optional[Queue] = None) -> List[Dict]:
        try:
            standardized_recordings = []
            processed_recordings = set()  # Track to avoid duplicates
            
            # Reset statistics
            self.stats = {
                'processed_users': 0,
                'processed_recordings': 0,
                'processed_attachments': 0,
                'errors': 0,
                'skipped_items': 0
            }

            all_users = self.get_site_users()
            if not all_users:
                logger.warning("No users found")
                return []

            logger.info(f"Processing {len(all_users)} users")

            for user_idx, user in enumerate(all_users):
                try:
                    user_id = user.get('id')
                    user_name = user.get('email', 'Unknown')
                    
                    if not user_id:
                        logger.warning(f"Skipping user with no ID: {user}")
                        self.stats['skipped_items'] += 1
                        continue

                    logger.info(f"Processing user {user_idx + 1}/{len(all_users)}: {user_name}")

                    all_recordings_for_user = self._find_all_recordings(user_id)
                    if not all_recordings_for_user:
                        logger.info(f"No recordings found for user {user_name}")
                        continue

                    for rec_idx, recording in enumerate(all_recordings_for_user):
                        try:
                            recording_uuid = recording.get('uuid')
                            if not recording_uuid:
                                logger.warning(f"Skipping recording with no UUID: {recording.get('topic', 'No topic')}")
                                self.stats['skipped_items'] += 1
                                continue

                            if recording_uuid in processed_recordings:
                                logger.debug(f"Skipping duplicate recording {recording_uuid}")
                                continue
                                
                            processed_recordings.add(recording_uuid)
                            
                            # Process the recording
                            recording_doc = self._process_recording(user_id, recording, standardized_recordings)
                            if recording_doc:
                                if file_queue:
                                    file_queue.put(recording_doc)
                                standardized_recordings.append(recording_doc)

                            if rec_idx % 100 == 0 and rec_idx > 0:
                                logger.info(f"Processed {rec_idx} recordings for user {user_name}")

                        except Exception as e:
                            logger.error(f"Error processing recording {recording.get('uuid', 'unknown')}: {str(e)}", exc_info=True)
                            self.stats['errors'] += 1
                            continue

                    self.stats['processed_users'] += 1
                    logger.info(f"Completed user {user_name}: {len(all_recordings_for_user)} recordings processed")

                except Exception as e:
                    logger.error(f"Error processing user {user.get('email', 'Unknown')}: {str(e)}", exc_info=True)
                    self.stats['errors'] += 1
                    continue

            # Log final statistics
            logger.info(f"Browse recordings completed. Stats: {self.stats}")
            return standardized_recordings

        except Exception as e:
            logger.error(f"Error in browse_recordings: {str(e)}", exc_info=True)
            self.stats['errors'] += 1
            return []

    def _process_recording(self, user_id: str, recording: Dict, standardized_recordings: List[Dict]) -> Optional[Dict]:
        try:
            recording_uuid = recording.get('uuid')
            topic = recording.get('topic', 'No Topic')
            start_time = recording.get('start_time', '')

            if not recording_uuid:
                logger.warning(f"Missing required recording fields for {recording_uuid or 'unknown'}")
                return None

            # Get all files in the recording
            files, user_permissions, attachment_list = self.get_all_files_from_recording(user_id, recording_uuid)

            # Create metadata
            metadata = {
                "recording_uuid": self.format_recording_id(recording_uuid),
                "document_type": "meeting_recording",
                "user_permissions": user_permissions,
                "attachment_list": attachment_list,
                "files": files,
                "file_count": len(files),
                "processed_date": datetime.now().isoformat(),
                "topic": topic,
                "start_time": start_time,
                "duration": recording.get('duration', 0)
            }

            # Process attachments if enabled
            if self.enable_attachments and recording.get("recording_count", 0) > 0:
                self._process_recording_files(
                    user_id, recording_uuid, user_permissions, 
                    attachment_list, standardized_recordings
                )

            # Create main recording document (metadata as content)
            content_str = f"Topic: {topic}\nStart Time: {start_time}\nDuration: {recording.get('duration', 0)} minutes"
            raw_bytes = content_str.encode('utf-8', errors='ignore')
            recording_doc = {
                "unique_document_id": self.format_recording_id(recording_uuid),
                "filename": f"recording_{self._sanitize_filename(topic)}_{start_time.replace(':', '-')}.txt",
                "origin": self.connector_type,
                "file_content_raw": raw_bytes,
                "file_source_path": f"{self.zoom_api_url}/meetings/{quote_plus(quote_plus(recording_uuid))}/recordings",
                "content_hash": self._calculate_content_hash(raw_bytes),
                "storage_id": "zoom_recording",
                "metadata": metadata,
                "size": len(raw_bytes)
            }

            self.stats['processed_recordings'] += 1
            return recording_doc

        except Exception as e:
            logger.error(f"Error processing recording {recording.get('uuid', 'unknown')}: {str(e)}", exc_info=True)
            self.stats['errors'] += 1
            return None

    def _process_recording_files(self, user_id: str, recording_uuid: str, 
                                 user_permissions: List[str], attachment_list: List[str], 
                                 standardized_recordings: List[Dict]):
        try:
            all_files = self.find_all_recording_files(user_id, recording_uuid)
            
            for index, file in enumerate(all_files):
                try:
                    file_id = file.get('id')
                    file_type = file.get('file_type', 'unknown')
                    recording_type = file.get('recording_type', 'unknown')
                    filename = f"{recording_type}.{file_type.lower()}"
                    download_url = file.get('download_url')
                    
                    if not file_id or not download_url:
                        logger.warning(f"Skipping file with no ID or download_url: {filename} in recording {recording_uuid}")
                        self.stats['skipped_items'] += 1
                        continue

                    # Download file content
                    file_content_raw = self.download_file(download_url)
                    if file_content_raw is None:
                        logger.warning(f"Failed to download file: {filename} in recording {recording_uuid}")
                        self.stats['skipped_items'] += 1
                        continue

                    # Create file metadata
                    metadata_file = {
                        "recording_uuid": recording_uuid,
                        "document_type": "recording_file",
                        "file_index": index + 1,
                        "user_permissions": user_permissions,
                        "attachment_list": attachment_list,
                        "content_type": file_type,
                        "recording_type": recording_type,
                        "processed_date": datetime.now().isoformat()
                    }

                    # Create file document
                    file_doc = {
                        "unique_document_id": self.format_file_id(recording_uuid, index + 1),
                        "filename": self._sanitize_filename(filename),
                        "origin": self.connector_type,
                        "file_content_raw": file_content_raw,
                        "metadata": metadata_file,
                        "file_source_path": download_url,
                        "content_hash": self._calculate_content_hash(file_content_raw),
                        "storage_id": "zoom_file",
                        "size": len(file_content_raw)
                    }

                    standardized_recordings.append(file_doc)
                    self.stats['processed_attachments'] += 1

                except Exception as e:
                    logger.error(f"Error processing file {index} in recording {recording_uuid}: {str(e)}", exc_info=True)
                    self.stats['errors'] += 1
                    continue

        except Exception as e:
            logger.error(f"Error processing recording files for {recording_uuid}: {str(e)}", exc_info=True)
            self.stats['errors'] += 1

    def _sanitize_filename(self, filename: str) -> str:
        if not filename:
            return "unknown_file"
        
        sanitized = re.sub(r'[<>:"/\\|?*]', '_', filename)
        sanitized = sanitized.replace(' ', '_')
        
        if len(sanitized) > 200:
            name, ext = os.path.splitext(sanitized)
            sanitized = name[:190] + ext
        
        sanitized = sanitized.strip('._')
        if not sanitized:
            return "unknown_file"
        
        return sanitized

    def _calculate_content_hash(self, content: bytes) -> str:
        try:
            return hashlib.sha256(content).hexdigest()
        except Exception as e:
            logger.warning(f"Error calculating content hash: {str(e)}")
            return "hash_error"

    def browse_files_sync(self, file_queue: Optional[Queue] = None) -> Dict:
        try:
            files = self.browse_recordings(file_queue)
            return {
                "files": files,
                "groups": [],  # Since supports_groups is False
                "stats": self.stats,
                "total_files": len(files)
            }
        except Exception as e:
            logger.error(f"Error in browse_files_sync: {str(e)}", exc_info=True)
            self.stats['errors'] += 1
            return {
                "files": [],
                "groups": [],
                "stats": self.stats,
                "error": str(e)
            }

    def get_statistics(self) -> Dict:
        return self.stats.copy()


class ZoomConnector(BaseConnector):
    connector_type: Literal['zoom'] = "zoom"
    name: str = "Zoom"

    # Authentication Parameters with validation
    account_id: str = Field(..., description="Zoom account ID", min_length=1)
    client_id: str = Field(..., description="Application client ID", min_length=1)
    client_secret: str = Field(..., description="Application client secret", min_length=1)

    # Configuration options
    batch_size: int = Field(default=DEFAULT_BATCH_SIZE, description="Batch size for API requests", ge=1, le=300)
    max_attachment_size: int = Field(default=MAX_ATTACHMENT_SIZE, description="Maximum file size in bytes", ge=0)
    enable_attachments: bool = Field(default=True, description="Whether to process files")
    from_date: Optional[str] = Field(None, description="Start date for recordings (YYYY-MM-DD)")
    to_date: Optional[str] = Field(None, description="End date for recordings (YYYY-MM-DD)")
    test_mode: bool = Field(default=True, description="Enable test mode with dummy access token")

    # Private attribute to hold the integration instance
    _integration: Optional[ZoomIntegration] = None

    @validator('account_id', 'client_id', 'client_secret')
    def validate_non_empty(cls, v):
        if not v or not v.strip():
            raise ValueError("Field cannot be empty or whitespace")
        return v.strip()

    def connect(self) -> bool:
        try:
            self._integration = ZoomIntegration(
                account_id=self.account_id,
                client_id=self.client_id,
                client_secret=self.client_secret,
                batch_size=self.batch_size,
                max_attachment_size=self.max_attachment_size,
                enable_attachments=self.enable_attachments,
                from_date=self.from_date,
                to_date=self.to_date,
                test_mode=self.test_mode,
            )

            if self._integration.test_connection():
                logger.info("Zoom Integration connected successfully!")
                return True
            else:
                logger.error("Zoom Integration connection test failed!")
                return False

        except ValueError as ve:
            logger.error(f"Validation error during connect: {str(ve)}")
            return False
        except Exception as e:
            logger.error(f"Failed to connect to Zoom: {str(e)}", exc_info=True)
            return False

    def test_connection(self) -> bool:
        if not self._integration:
            return self.connect()
        try:
            return self._integration.test_connection()
        except Exception as e:
            logger.error(f"Connection test failed: {str(e)}", exc_info=True)
            return False

    def browse_files_sync(self, file_queue: Optional[Queue] = None) -> Dict:
        if not self._integration:
            if not self.connect():
                return {"files": [], "groups": [], "error": "Failed to connect"}
        try:
            result = self._integration.browse_files_sync(file_queue)
            logger.info("Browse files completed successfully")
            return result
        except Exception as e:
            logger.error(f"Error in browse_files_sync: {str(e)}", exc_info=True)
            return {"files": [], "groups": [], "error": str(e)}

    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        if not self._integration:
            if not self.connect():
                return None
        try:
            return self._integration.download_file_sync(file_path)
        except Exception as e:
            logger.error(f"Error downloading file {file_path}: {str(e)}", exc_info=True)
            return None

    def get_statistics(self) -> Dict:
        if self._integration:
            return self._integration.get_statistics()
        return {"processed_users": 0, "processed_recordings": 0, "processed_attachments": 0, "errors": 0, "skipped_items": 0}

    def supports_groups(self) -> bool:
        return False


if __name__ == "__main__":
    import sys
    
    # Example configuration - replace with actual values
    config = {
        "account_id": "your_account_id",
        "client_id": "your_client_id",
        "client_secret": "your_client_secret",
        "test_mode": True  # Set to True for testing with dummy token
    }
    
    try:
        connector = ZoomConnector(**config)
        
        if connector.connect():
            logger.info("Connected successfully!")
            
            if connector.test_connection():
                logger.info("Connection test passed!")
                
                # Browse files
                result = connector.browse_files_sync()
                logger.info(f"Found {result.get('total_files', 0)} files")
                logger.info(f"Processing stats: {result.get('stats', {})}")
                
                # Example download
                # file_bytes = connector.download_file_sync("some_valid_download_url")
                # if file_bytes:
                #     logger.info(f"Downloaded file of size {len(file_bytes)} bytes")
            else:
                logger.error("Connection test failed")
                sys.exit(1)
        else:
            logger.error("Failed to connect to Zoom")
            sys.exit(1)
            
    except Exception as e:
        logger.error(f"Application error: {str(e)}", exc_info=True)
        sys.exit(1)