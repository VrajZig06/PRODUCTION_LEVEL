import os
import sys
import re
import logging
import hashlib
from datetime import datetime
from typing import Dict, Optional, List, Tuple, Any, Union,Literal
from queue import Queue
from functools import wraps
from urllib.parse import quote, urlparse
import base64
import requests
import jwt
import msal
from cryptography.hazmat.primitives.serialization import pkcs12
from cryptography.hazmat.primitives import serialization, hashes
from cryptography.hazmat.backends import default_backend
from pydantic import Field, BaseModel, validator

# Add shared_utils to Python path
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

# Shared utility imports
from shared_utils.standard_document_model import StandardizedDocument
from shared_utils.logging_config import configure_logger
from shared_utils.connector_models import BaseConnector, retry_on_error

logger = configure_logger(__name__)

# Constants
DEFAULT_BATCH_SIZE = 100
MAX_ATTACHMENT_SIZE = 25 * 1024 * 1024  # 25 MB
MAX_PAGES = 200  # Max pagination pages to prevent infinite loops
MAX_CONV_PAGES = 20  # Max for conversations
MAX_ATTACH_PAGES = 10  # Max for attachments
REQUEST_TIMEOUT = 30  # Default timeout in seconds
DOWNLOAD_TIMEOUT = 60  # Longer for downloads
DANGEROUS_EXTENSIONS = ['.exe', '.scr', '.bat', '.cmd', '.pif', '.js', '.vbs']

class OutlookAPIError(Exception):
    """Custom exception for Outlook API errors"""
    def __init__(self, message: str, status_code: Optional[int] = None):
        self.status_code = status_code
        super().__init__(message)

class OutlookIntegration:
    def __init__(
        self,
        tenant_id: str,
        client_id: str,
        certificate_base64: str,
        certificate_password: Optional[str] = None,
        batch_size: int = DEFAULT_BATCH_SIZE,
        max_attachment_size: int = MAX_ATTACHMENT_SIZE,
        enable_attachments: bool = True,
    ):
        self.connector_type = "outlook"
        self.name = "Outlook Connector"
        self.microsoft_graph_url = "https://graph.microsoft.com/v1.0"
        self.tenant_id = tenant_id
        self.client_id = client_id
        self.certificate_base64 = certificate_base64
        self.certificate_password = certificate_password
        self.batch_size = batch_size
        self.max_attachment_size = max_attachment_size
        self.enable_attachments = enable_attachments
        self.test_mode = True
        self.access_token = None
        self.app_permission = False
        self.stats: Dict[str, int] = {
            'processed_users': 0,
            'processed_emails': 0,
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
            if not self.tenant_id or not self.tenant_id.strip():
                raise ValueError("Invalid or missing tenant_id")
            if not self.client_id or not self.client_id.strip():
                raise ValueError("Invalid or missing client_id")
            if not self.certificate_base64:
                raise ValueError("Missing certificate_base64")
        if self.batch_size < 1 or self.batch_size > 999:
            raise ValueError("batch_size must be between 1 and 999")
        if self.max_attachment_size < 0:
            raise ValueError("max_attachment_size cannot be negative")

    def _get_access_token(self) -> Optional[str]:
        if self.test_mode:
            logger.info("Test mode enabled - returning dummy access token")
            return """EwBYBMl6BAAUBKgm8k1UswUNwklmy2v7U/S+1fEAAb0eaqG5MHGqD8ZkOdliIDqbL5J0ZQH+SQqJCSQW5qm5gAjHdE189IP4jYiZwvFN8+oELsL0G//JxlBPVX/SKHt3dm0Ix0xHIL5yDBPlxW3nQf/ftHZPuXXN0gkxebKxhA8bYhULCkXR+FikBxlJQyympDOGiQuIiBeqPPwBmJGsRou5AnE3vBzDHI4M3P8g+2vzefjXQQN1/MBYrFBNC95cPHnDpQAe//E6+bN3Mn2eziSE2WkTUkN+OvkVY4ImzabOL9c3nCTLzujZVVCEiEP72m4jMcr8mk7LTqUiOxvEQyCV3MNI4ZE+t4ePUjVwfg4cHTV67MZeZxrf9T9bgQoQZgAAEK8Mm7SdSVILEJqqW78Pn3ogA9AMuwcvVHEWm47YkSkXqs5mftC6M0CVtD6uE8GhgJvPd+QDeDMSC5CoTusP3WlufLp2TQtxD2OXxODzr7PhHo0/wx3PYqjoMbaXDcKhZHeGb9fi12PN053EoXs+lruRf/ZCYt2Nd/0GFnmcsLh7i3Mb+LCrfF15bKOgiV3GYKlOJqzDWoUnWaSvkc3BrQCA3uqcFChBQxOcAuEWENMxabZiYjix5gVwwny3ABOAmbsKfmUMT2+X4046fag4YtwzaOsTuZsqb1h8Vvw06noFFEvIZKHciu/7ez+t6/ghd/pkD/ryFcKmPVl8+n7FilRQxoORdiA7F0+TQL7wEZEuksQs5HKp2dABMCOjRAuRbfGayMWaBkqG5xWEQXRUrhlsoivd4PFV+0l5C7pFbpXhC+ufu0qpP25MfbkJqoDfParwOVLaL/nIsPBuEPPjBuCESZj75Qpz/CWUn9NKdGyiv5Y/tBsha5rJeiPQD8A1AzGkD/slBk6H+aYVwNoEDa6Dj2wdKe4Y1ezUyRvb6kmgBadUJMgVUA5bQWmqoebd4TSaiUnUHeqy8Uarr12G56zQyW1oPhJIhamImD6fGQaiL+tS9a0ek3Xa1y8P9I5Y9a5XOGBEyYpZNG6dBqBnpDHFO7NHNrxSXTJ/9v6A05b1+5eI7X643cMx3sQiRcoe3HFSrS3u9oD1AtQbpv3+PZgzUPyeue+QxxPcrGklm3+wyokN3Jv/J/gkYr36jMM6aWV5/0vpQ2CtijOY5Eb4Qfb1L04UnHC1whRaqdU1jCRX4iIiIQQrVpKTq08Exa1qM6tvUDAz3aiUSz9wHoiefCEJQmPu1QTcq9a5r/Na77LkABMhj2Zqg3rvmSuGUUtGmgenlI3LGQtEZvFE/ylbihlMuZNfVM+mIUBESDUFXdA35u4Z5VJYobkEMdzQM/Ezf7Ha4Mkou27rCVhTbPrlIDDm69xu21DbpV4kEq025pLkMLzP04DpVTGCv0e80+GXlRDcUEH53fGTwUHPq3u+E6fCWBaCVBDFW6rkkSA2h8oVGZFqeniJo15DHIG804zCpLRUXQM="""
        
        try:
            pfx_data = base64.b64decode(self.certificate_base64)
            private_key, certificate, _ = pkcs12.load_key_and_certificates(
                pfx_data,
                self.certificate_password.encode() if self.certificate_password else None,
                default_backend()
            )
            thumbprint = certificate.fingerprint(hashes.SHA1()).hex()
            private_key_pem = private_key.private_bytes(
                encoding=serialization.Encoding.PEM,
                format=serialization.PrivateFormat.PKCS8,
                encryption_algorithm=serialization.NoEncryption()
            ).decode("utf-8")

            authority = f"https://login.microsoftonline.com/{self.tenant_id}"
            app = msal.ConfidentialClientApplication(
                self.client_id,
                authority=authority,
                client_credential={"private_key": private_key_pem, "thumbprint": thumbprint}
            )
            result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])

            if "access_token" in result:
                return result["access_token"]
            else:
                error_desc = result.get('error_description', 'Unknown error')
                raise OutlookAPIError(f"Failed to acquire token: {error_desc}")

        except base64.binascii.Error:
            logger.error("Invalid base64-encoded certificate")
            return None
        except ValueError as ve:
            logger.error(f"Certificate loading error: {str(ve)}")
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
            
            token_parts = access_token.split('.')
            if len(token_parts) != 3:
                return False
            decoded = jwt.decode(access_token, options={"verify_signature": False})
            return "roles" in decoded and "Mail.Read.All" in decoded.get("roles", [])
        except Exception as e:
            logger.error(f"Error checking app permissions: {str(e)}")
            return False

    @retry_on_error(max_retries=3, initial_delay=1)
    def _make_request(
        self,
        url: str,
        method: str = "GET",
        headers: Optional[Dict] = None,
        timeout: int = REQUEST_TIMEOUT
    ) -> requests.Response:
        if not self.access_token:
            raise OutlookAPIError("No access token available")
        default_headers = {
            "Authorization": f"Bearer {self.access_token}",
            "Accept": "application/json",
            "Content-Type": "application/json;odata=verbose"
        }
        if headers:
            default_headers.update(headers)
        try:
            response = requests.request(method, url, headers=default_headers, timeout=timeout)
            response.raise_for_status()
            return response
        except requests.exceptions.HTTPError as he:
            raise OutlookAPIError(f"HTTP error: {str(he)}", status_code=response.status_code if 'response' in locals() else None) from he
        except requests.exceptions.Timeout:
            raise OutlookAPIError("Request timeout")
        except requests.exceptions.ConnectionError:
            raise OutlookAPIError("Connection error")
        except Exception as e:
            raise OutlookAPIError(f"Unexpected request error: {str(e)}")

    def test_connection(self) -> bool:
        if self.test_mode:
            logger.info("Test mode - skipping real connection test")
            return True

        try:
            url = f"{self.microsoft_graph_url}/me" if not self.app_permission else f"{self.microsoft_graph_url}/users?$top=1"
            response = self._make_request(url)
            return response
        except OutlookAPIError as oe:
            logger.error(f"Connection test failed: {str(oe)}")
            return False
        except Exception as e:
            logger.error(f"Unexpected error in test_connection: {str(e)}")
            return False

    def supports_groups(self) -> bool:
        return False

    def connect(self) -> bool:
        return self.access_token is not None

    def get_site_users(self) -> List[Dict]:
        try:
            all_users = []
            if not self.app_permission:
                url = f"{self.microsoft_graph_url}/me"
                response = self._make_request(url)
                user_data = response.json()
                if user_data.get('id'):
                    all_users.append(user_data)
                else:
                    logger.warning("Skipping /me response without ID")
                    self.stats['skipped_items'] += 1
            else:
                url = f"{self.microsoft_graph_url}/users?$top={self.batch_size}"
                page_count = 0
                while url and page_count < MAX_PAGES:
                    response = self._make_request(url)
                    data = response.json()
                    users_batch = data.get('value', [])
                    for user in users_batch:
                        if user.get('id'):
                            all_users.append(user)
                        else:
                            self.stats['skipped_items'] += 1
                            logger.warning("Skipping user without ID")
                    url = data.get('@odata.nextLink')
                    page_count += 1
            logger.info(f"Retrieved {len(all_users)} users")
            return all_users
        except OutlookAPIError as oe:
            if oe.status_code in [403, 404]:
                logger.warning(f"Permission denied or users not found: {str(oe)}")
            else:
                logger.error(f"Error retrieving users: {str(oe)}")
            self.stats['errors'] += 1
            return []
        except Exception as e:
            logger.error(f"Unexpected error getting users: {str(e)}", exc_info=True)
            self.stats['errors'] += 1
            return []

    def _find_mailfolders(self, user_id: str) -> List[Dict]:
        if not user_id or not user_id.strip():
            logger.warning("Invalid user_id for _find_mailfolders")
            return []
        try:
            all_folders = []
            url = f"{self.microsoft_graph_url}/users/{quote(user_id)}/mailfolders?$top={self.batch_size}"
            page_count = 0
            while url and page_count < MAX_PAGES:
                response = self._make_request(url)
                data = response.json()
                folders_batch = data.get('value', [])
                for folder in folders_batch:
                    if folder.get('id'):
                        all_folders.append(folder)
                    else:
                        self.stats['skipped_items'] += 1
                        logger.warning("Skipping folder without ID")
                url = data.get('@odata.nextLink')
                page_count += 1
            logger.info(f"Retrieved {len(all_folders)} mail folders for user {user_id}")
            return all_folders
        except OutlookAPIError as oe:
            logger.error(f"Error fetching folders for user {user_id}: {str(oe)}")
            self.stats['errors'] += 1
            return []
        except Exception as e:
            logger.error(f"Unexpected error fetching folders for user {user_id}: {str(e)}", exc_info=True)
            self.stats['errors'] += 1
            return []

    def _find_all_mails(self, user_id: str) -> List[Dict]:
        if not user_id or not user_id.strip():
            logger.warning("Empty user ID provided to _find_all_mails")
            return []

        try:
            all_mails = []
            mailfolders = self._find_mailfolders(user_id)
            
            if not mailfolders:
                logger.info(f"No mail folders found for user {user_id}")
                return []

            for folder in mailfolders:
                folder_id = folder.get('id')
                folder_name = folder.get('displayName', 'Unknown')
                
                if not folder_id:
                    logger.warning(f"Skipping folder with missing ID: {folder}")
                    self.stats['skipped_items'] += 1
                    continue
                    
                try:
                    folder_mails = self._fetch_folder_mails(user_id, folder_id, folder_name)
                    all_mails.extend(folder_mails)
                    
                except Exception as e:
                    logger.error(f"Error fetching mails from folder {folder_name}: {str(e)}")
                    self.stats['errors'] += 1
                    continue

            logger.info(f"Retrieved {len(all_mails)} total mails for user {user_id}")
            return all_mails
            
        except Exception as e:
            logger.error(f"Error fetching mails for user {user_id}: {str(e)}", exc_info=True)
            self.stats['errors'] += 1
            return []

    def _fetch_folder_mails(self, user_id: str, folder_id: str, folder_name: str) -> List[Dict]:
        folder_mails = []
        
        url = (f"{self.microsoft_graph_url}/users/{quote(user_id)}/mailFolders/{quote(folder_id)}/messages?"
               f"$select=id,subject,from,toRecipients,ccRecipients,bccRecipients,sentDateTime,"
               f"hasAttachments,bodyPreview,conversationId,importance,isRead&$top={self.batch_size}")
        
        page_count = 0
        while url and page_count < MAX_PAGES:
            try:
                response = self._make_request(url)
                data = response.json()
                
                mails_batch = data.get('value', [])
                if not mails_batch:
                    break
                
                # Validate and filter mails
                valid_mails = []
                for mail in mails_batch:
                    if self._validate_mail_data(mail):
                        valid_mails.append(mail)
                    else:
                        self.stats['skipped_items'] += 1
                
                folder_mails.extend(valid_mails)
                url = data.get('@odata.nextLink')
                page_count += 1
                
                if page_count % 10 == 0:  # Log progress every 10 pages
                    logger.info(f"Processed {page_count} pages from folder {folder_name} for user {user_id}")
                    
            except OutlookAPIError as e:
                if e.status_code == 404:
                    logger.warning(f"Folder {folder_name} not found or no access for user {user_id}")
                    break
                elif e.status_code == 403:
                    logger.warning(f"No permission to access folder {folder_name} for user {user_id}")
                    break
                else:
                    logger.error(f"API error fetching folder {folder_name}: {str(e)}")
                    self.stats['errors'] += 1
                    break
            except Exception as e:
                logger.error(f"Unexpected error fetching folder {folder_name}: {str(e)}", exc_info=True)
                self.stats['errors'] += 1
                break
                    
        logger.info(f"Retrieved {len(folder_mails)} mails from folder {folder_name} for user {user_id}")
        return folder_mails

    def _validate_mail_data(self, mail_data: Dict) -> bool:
        try:
            required_fields = ['id', 'conversationId']
            for field in required_fields:
                if not mail_data.get(field):
                    logger.warning(f"Mail missing required field '{field}': {mail_data.get('subject', 'No subject')}")
                    return False
            
            # Check for reasonable data
            mail_id = mail_data.get('id', '')
            if len(mail_id) < 10:  # IDs should be reasonably long
                logger.warning(f"Mail ID appears invalid: {mail_id}")
                return False
                
            return True
            
        except Exception as e:
            logger.error(f"Error validating mail data: {str(e)}")
            return False

    def get_all_messages_from_same_conversations(self, user_id: str, conv_id: str) -> Tuple[List[Dict], List[str], List[str]]:
        if not user_id or not conv_id:
            logger.warning("User ID or Conversation ID is missing")
            return [], [], []

        try:
            all_messages = []
            user_permissions = set()  # Use set to avoid duplicates
            attachment_list = []

            url = (f"{self.microsoft_graph_url}/users/{quote(user_id)}/messages?"
                   f"$filter=conversationId eq '{conv_id}'&"
                   "$expand=attachments&"
                   "$select=id,subject,from,toRecipients,ccRecipients,bccRecipients,sentDateTime,hasAttachments,body,bodyPreview&"
                   f"$top={self.batch_size}")

            page_count = 0
            while url and page_count < MAX_CONV_PAGES:
                try:
                    response = self._make_request(url)
                    data = response.json()
                    
                    messages_batch = data.get('value', [])
                    if not messages_batch:
                        break
                    
                    all_messages.extend(messages_batch)
                    url = data.get('@odata.nextLink')
                    page_count += 1
                    
                except OutlookAPIError as e:
                    logger.error(f"API error fetching conversation {conv_id}: {str(e)}")
                    self.stats['errors'] += 1
                    break
                except Exception as e:
                    logger.error(f"Unexpected error fetching conversation {conv_id}: {str(e)}", exc_info=True)
                    self.stats['errors'] += 1
                    break

            # Process messages
            processed_messages = []
            for message in all_messages:
                try:
                    processed_msg, msg_permissions, msg_attachments = self._process_conversation_message(message)
                    if processed_msg:
                        processed_messages.append(processed_msg)
                        user_permissions.update(msg_permissions)
                        attachment_list.extend(msg_attachments)
                        
                except Exception as e:
                    logger.error(f"Error processing message {message.get('id', 'unknown')} in conversation {conv_id}: {str(e)}")
                    self.stats['errors'] += 1
                    continue

            logger.info(f"Processed {len(processed_messages)} messages from conversation {conv_id} for user {user_id}")
            return processed_messages, list(user_permissions), attachment_list

        except Exception as e:
            logger.error(f"Failed to retrieve messages for conversation {conv_id}: {str(e)}", exc_info=True)
            self.stats['errors'] += 1
            return [], [], []

    def _process_conversation_message(self, message: Dict) -> Tuple[Optional[Dict], List[str], List[str]]:
        try:
            message_id = message.get('id')
            if not message_id:
                logger.warning("Message missing ID")
                return None, [], []
            
            # Extract user permissions safely
            permissions = set()
            
            # From field
            from_addr = self._safe_get_nested_value(message, 'from.emailAddress.address')
            if from_addr:
                permissions.add(from_addr)
            
            # To recipients
            for recipient in message.get('toRecipients', []):
                email = self._safe_get_nested_value(recipient, 'emailAddress.address')
                if email:
                    permissions.add(email)
            
            # CC recipients
            for recipient in message.get('ccRecipients', []):
                email = self._safe_get_nested_value(recipient, 'emailAddress.address')
                if email:
                    permissions.add(email)
                    
            # BCC recipients
            for recipient in message.get('bccRecipients', []):
                email = self._safe_get_nested_value(recipient, 'emailAddress.address')
                if email:
                    permissions.add(email)

            # Process attachments
            attachment_ids = []
            attachments_info = []
            
            if message.get("hasAttachments") and self.enable_attachments:
                for i, att in enumerate(message.get("attachments", [])):
                    if att.get("id") and att.get("name"):
                        attachment_ids.append(att.get("id"))
                        attachments_info.append({
                            "filename": att.get("name"),
                            "document_id": self.format_attachment_id(message_id, i + 1),
                            "size": att.get("size", 0),
                            "contentType": att.get("contentType", "unknown")
                        })

            # Build message data
            message_data = {
                "message_id": self.format_message_id(message_id),
                "subject": message.get('subject', '(No subject)'),
                "from": from_addr or '(Unknown sender)',
                "to": [self._safe_get_nested_value(r, 'emailAddress.address') for r in message.get('toRecipients', []) if self._safe_get_nested_value(r, 'emailAddress.address')],
                "cc": [self._safe_get_nested_value(r, 'emailAddress.address') for r in message.get('ccRecipients', []) if self._safe_get_nested_value(r, 'emailAddress.address')],
                "bcc": [self._safe_get_nested_value(r, 'emailAddress.address') for r in message.get('bccRecipients', []) if self._safe_get_nested_value(r, 'emailAddress.address')],
                "content": self._safe_get_nested_value(message, 'body.content', '') or message.get('bodyPreview', ''),
                "date": message.get('sentDateTime'),
                "attachments": attachments_info,
                "importance": message.get('importance', 'normal'),
                "isRead": message.get('isRead', False)
            }

            return message_data, list(permissions), attachment_ids

        except Exception as e:
            logger.error(f"Error processing conversation message: {str(e)}", exc_info=True)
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

    def find_all_attachments(self, user_id: str, msg_id: str) -> List[Dict]:
        if not user_id or not msg_id:
            logger.warning("User ID or Message ID is missing for find_all_attachments")
            return []

        try:
            all_attachments = []
            url = f"{self.microsoft_graph_url}/users/{quote(user_id)}/messages/{quote(msg_id)}/attachments"

            page_count = 0
            while url and page_count < MAX_ATTACH_PAGES:
                try:
                    response = self._make_request(url)
                    data = response.json()

                    attachments_batch = data.get('value', [])
                    if not attachments_batch:
                        break

                    # Validate attachments
                    valid_attachments = []
                    for attachment in attachments_batch:
                        if self._validate_attachment_data(attachment):
                            valid_attachments.append(attachment)
                        else:
                            self.stats['skipped_items'] += 1

                    all_attachments.extend(valid_attachments)
                    url = data.get('@odata.nextLink')
                    page_count += 1

                except OutlookAPIError as e:
                    if e.status_code == 404:
                        logger.warning(f"Message {msg_id} not found for user {user_id}")
                        break
                    else:
                        logger.error(f"Error fetching attachments for message {msg_id}: {str(e)}")
                        self.stats['errors'] += 1
                        break
                except Exception as e:
                    logger.error(f"Unexpected error fetching attachments for message {msg_id}: {str(e)}", exc_info=True)
                    self.stats['errors'] += 1
                    break

            logger.info(f"Found {len(all_attachments)} attachments for message {msg_id} of user {user_id}")
            return all_attachments

        except Exception as e:
            logger.error(f"Error fetching attachments for message {msg_id}: {str(e)}", exc_info=True)
            self.stats['errors'] += 1
            return []

    def _validate_attachment_data(self, attachment: Dict) -> bool:
        try:
            # Required fields
            if not attachment.get('id'):
                logger.warning("Attachment missing ID")
                return False

            if not attachment.get('name'):
                logger.warning("Attachment missing name")
                return False

            # Check size limits
            size = attachment.get('size', 0)
            if size > self.max_attachment_size:
                logger.warning(f"Attachment {attachment.get('name')} too large: {size} bytes")
                return False

            if size == 0:
                logger.warning(f"Attachment {attachment.get('name')} has zero size")
                # Proceed but log

            # Check for suspicious file types
            filename = attachment.get('name', '').lower()
            if any(filename.endswith(ext) for ext in DANGEROUS_EXTENSIONS):
                logger.warning(f"Potentially dangerous attachment: {filename}")
                # Proceed but log

            return True

        except Exception as e:
            logger.error(f"Error validating attachment: {str(e)}")
            return False

    def download_attachments(self, msg_id: str, user_id: str, attachment_id: str) -> Optional[bytes]:
        if not all([msg_id, user_id, attachment_id]):
            logger.warning("Missing required parameters for download_attachments")
            return None

        try:
            url = f"{self.microsoft_graph_url}/users/{quote(user_id)}/messages/{quote(msg_id)}/attachments/{quote(attachment_id)}/$value"
            
            response = self._make_request(url, timeout=DOWNLOAD_TIMEOUT)
            
            if not response.content:
                logger.warning(f"Empty attachment content for {attachment_id} in message {msg_id}")
                return b""

            # Validate content size
            content_size = len(response.content)
            if content_size > self.max_attachment_size:
                logger.error(f"Attachment {attachment_id} exceeds size limit: {content_size}")
                return None

            logger.info(f"Successfully downloaded attachment {attachment_id} ({content_size} bytes) for message {msg_id}")
            return response.content

        except OutlookAPIError as e:
            if e.status_code == 404:
                logger.warning(f"Attachment {attachment_id} not found in message {msg_id}")
            else:
                logger.error(f"Failed to download attachment {attachment_id}: {str(e)}")
            self.stats['errors'] += 1
            return None
        except Exception as e:
            logger.error(f"Unexpected error downloading attachment {attachment_id}: {str(e)}", exc_info=True)
            self.stats['errors'] += 1
            return None

    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        try:
            if not file_path or not file_path.strip():
                logger.warning("Empty file path provided to download_file_sync")
                return None

            # Validate URL format
            parsed = urlparse(file_path)
            if not parsed.scheme or not parsed.netloc:
                logger.error(f"Invalid file path format: {file_path}")
                return None

            response = self._make_request(file_path, timeout=DOWNLOAD_TIMEOUT)
            
            if not response.content:
                logger.warning(f"Empty content from {file_path}")
                return b""

            content_size = len(response.content)
            if content_size > self.max_attachment_size * 2:  # Double limit for general files
                logger.error(f"File {file_path} exceeds size limit: {content_size}")
                return None

            return response.content

        except OutlookAPIError as e:
            logger.error(f"API error downloading file {file_path}: {str(e)}")
            self.stats['errors'] += 1
            return None
        except Exception as e:
            logger.error(f"Failed to download file {file_path}: {str(e)}", exc_info=True)
            self.stats['errors'] += 1
            return None

    def format_mail_id(self, mail_id: str) -> str:
        if not mail_id or not mail_id.strip():
            logger.warning("Empty mail ID provided")
            return "outlook-unknown"
        return f"outlook-{mail_id.strip()}"

    def format_conversation_id(self, conversation_id: str) -> str:
        if not conversation_id or not conversation_id.strip():
            logger.warning("Empty conversation ID provided")
            return "outlook-conv-unknown"
        return f"outlook-conv-{conversation_id.strip()}"

    def format_message_id(self, message_id: str) -> str:
        if not message_id or not message_id.strip():
            logger.warning("Empty message ID provided")
            return "outlook-msg-unknown"
        return f"outlook-msg-{message_id.strip()}"

    def format_attachment_id(self, msg_id: str, attachment_id: Union[str, int]) -> str:
        if not msg_id or not attachment_id:
            logger.warning("Empty msg_id or attachment_id provided")
            return "outlook-att-unknown"
        return f"outlook-msg-{msg_id.strip()}-att-{str(attachment_id)}"

    def browse_mails(self, file_queue: Optional[Queue] = None) -> List[Dict]:
        try:
            standardized_mails = []
            processed_conversations = set()  # Track to avoid duplicates
            
            # Reset statistics
            self.stats = {
                'processed_users': 0,
                'processed_emails': 0,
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
                    user_name = user.get('displayName', user.get('userPrincipalName', 'Unknown'))
                    
                    if not user_id:
                        logger.warning(f"Skipping user with no ID: {user}")
                        self.stats['skipped_items'] += 1
                        continue

                    logger.info(f"Processing user {user_idx + 1}/{len(all_users)}: {user_name}")

                    all_mails_for_user = self._find_all_mails(user_id)
                    if not all_mails_for_user:
                        logger.info(f"No mails found for user {user_name}")
                        continue

                    for mail_idx, mail in enumerate(all_mails_for_user):
                        try:
                            conversation_id = mail.get('conversationId')
                            if not conversation_id:
                                logger.warning(f"Skipping mail with no conversation ID: {mail.get('subject', 'No subject')}")
                                self.stats['skipped_items'] += 1
                                continue

                            # Skip if already processed this conversation
                            if conversation_id in processed_conversations:
                                logger.debug(f"Skipping duplicate conversation {conversation_id}")
                                continue
                                
                            processed_conversations.add(conversation_id)
                            
                            # Process the conversation
                            conversation_doc = self._process_mail_conversation(user_id, mail, standardized_mails)
                            if conversation_doc:
                                if file_queue:
                                    file_queue.put(conversation_doc)
                                standardized_mails.append(conversation_doc)

                            # Progress logging
                            if mail_idx % 100 == 0 and mail_idx > 0:
                                logger.info(f"Processed {mail_idx} mails for user {user_name}")

                        except Exception as e:
                            logger.error(f"Error processing mail {mail.get('id', 'unknown')}: {str(e)}", exc_info=True)
                            self.stats['errors'] += 1
                            continue

                    self.stats['processed_users'] += 1
                    logger.info(f"Completed user {user_name}: {len(all_mails_for_user)} mails processed")

                except Exception as e:
                    logger.error(f"Error processing user {user.get('displayName', 'Unknown')}: {str(e)}", exc_info=True)
                    self.stats['errors'] += 1
                    continue

            # Log final statistics
            logger.info(f"Browse mails completed. Stats: {self.stats}")
            return standardized_mails

        except Exception as e:
            logger.error(f"Error in browse_mails: {str(e)}", exc_info=True)
            self.stats['errors'] += 1
            return []

    def _process_mail_conversation(self, user_id: str, mail: Dict, standardized_mails: List[Dict]) -> Optional[Dict]:
        try:
            message_id = mail.get('id')
            subject_email = mail.get('subject', 'No Subject')
            conversation_id = mail.get('conversationId')
            file_content_raw = mail.get('bodyPreview', '')

            if not message_id or not conversation_id:
                logger.warning(f"Missing required mail fields for mail {message_id or 'unknown'}")
                return None

            # Get all messages in the conversation
            messages, user_permissions, attachment_list = self.get_all_messages_from_same_conversations(
                user_id, conversation_id
            )

            if not messages:
                logger.warning(f"No messages found in conversation {conversation_id}")
                return None

            # Create metadata
            metadata = {
                "conversation_id": self.format_conversation_id(conversation_id),
                "document_type": "email_conversation",
                "user_permissions": user_permissions,
                "attachment_list": attachment_list,
                "messages": messages,
                "message_count": len(messages),
                "processed_date": datetime.now().isoformat()
            }

            # Process attachments if enabled
            if self.enable_attachments and mail.get("hasAttachments"):
                self._process_mail_attachments(
                    user_id, message_id, conversation_id, user_permissions, 
                    attachment_list, standardized_mails
                )

            # Create main conversation document
            raw_bytes = file_content_raw.encode('utf-8', errors='ignore') if file_content_raw else b""
            conversation_doc = {
                "unique_document_id": self.format_conversation_id(conversation_id),
                "filename": f"conversation_{self._sanitize_filename(subject_email)}.eml",
                "origin": self.connector_type,
                "file_content_raw": raw_bytes,
                "file_source_path": f"{self.microsoft_graph_url}/users/{quote(user_id)}/messages/{quote(message_id)}",
                "content_hash": self._calculate_content_hash(raw_bytes),
                "storage_id": "outlook_conversation",
                "metadata": metadata,
                "size": len(raw_bytes)
            }

            self.stats['processed_emails'] += 1
            return conversation_doc

        except Exception as e:
            logger.error(f"Error processing mail conversation {conversation_id}: {str(e)}", exc_info=True)
            self.stats['errors'] += 1
            return None

    def _process_mail_attachments(self, user_id: str, message_id: str, conversation_id: str, 
                                  user_permissions: List[str], attachment_list: List[str], 
                                  standardized_mails: List[Dict]):
        try:
            all_attachments = self.find_all_attachments(user_id, message_id)
            
            for index, attachment in enumerate(all_attachments):
                try:
                    attachment_id = attachment.get('id')
                    filename = attachment.get('name', f'attachment_{index + 1}')
                    
                    if not attachment_id:
                        logger.warning(f"Skipping attachment with no ID: {filename} in message {message_id}")
                        self.stats['skipped_items'] += 1
                        continue

                    # Download attachment content
                    file_content_raw = self.download_attachments(message_id, user_id, attachment_id)
                    if file_content_raw is None:
                        logger.warning(f"Failed to download attachment: {filename} in message {message_id}")
                        self.stats['skipped_items'] += 1
                        continue

                    # Create attachment metadata
                    metadata_attachment = {
                        "conversation_id": conversation_id,
                        "parent_message_id": message_id,
                        "document_type": "attachment",
                        "attachment_index": index + 1,
                        "user_permissions": user_permissions,
                        "attachment_list": attachment_list,
                        "content_type": attachment.get('contentType', 'unknown'),
                        "processed_date": datetime.now().isoformat()
                    }

                    # Create attachment document
                    file_source_path = f"{self.microsoft_graph_url}/users/{quote(user_id)}/messages/{quote(message_id)}/attachments/{quote(attachment_id)}/$value"
                    
                    attachment_doc = {
                        "unique_document_id": self.format_attachment_id(message_id, index + 1),
                        "filename": self._sanitize_filename(filename),
                        "origin": self.connector_type,
                        "file_content_raw": file_content_raw,
                        "metadata": metadata_attachment,
                        "file_source_path": file_source_path,
                        "content_hash": self._calculate_content_hash(file_content_raw),
                        "storage_id": "outlook_attachment",
                        "size": len(file_content_raw)
                    }

                    standardized_mails.append(attachment_doc)
                    self.stats['processed_attachments'] += 1

                except Exception as e:
                    logger.error(f"Error processing attachment {index} in message {message_id}: {str(e)}", exc_info=True)
                    self.stats['errors'] += 1
                    continue

        except Exception as e:
            logger.error(f"Error processing mail attachments for message {message_id}: {str(e)}", exc_info=True)
            self.stats['errors'] += 1

    def _sanitize_filename(self, filename: str) -> str:
        if not filename:
            return "unknown_file"
        
        # Remove or replace invalid characters
        sanitized = re.sub(r'[<>:"/\\|?*]', '_', filename)
        sanitized = sanitized.replace(' ', '_')
        
        # Limit length
        if len(sanitized) > 200:
            name, ext = os.path.splitext(sanitized)
            sanitized = name[:190] + ext
        
        # Ensure it doesn't start/end with invalid chars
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
            files = self.browse_mails(file_queue)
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


class OutlookConnector(BaseConnector):
    connector_type: Literal['outlook'] = "outlook"
    name: str = "Outlook"

    # Authentication Parameters with validation
    tenant_id: str = Field(..., description="Microsoft tenant ID", min_length=1)
    client_id: str = Field(..., description="Application client ID", min_length=1)
    certificate_base64: Optional[str] = Field(None, description="Base64 encoded certificate for cert auth")
    certificate_password: Optional[str] = Field(None, description="Certificate password if required")

    # Configuration options
    batch_size: int = Field(default=DEFAULT_BATCH_SIZE, description="Batch size for API requests", ge=1, le=999)
    max_attachment_size: int = Field(default=MAX_ATTACHMENT_SIZE, description="Maximum attachment size in bytes", ge=0)
    enable_attachments: bool = Field(default=True, description="Whether to process attachments")
    test_mode: bool = Field(default=True, description="Enable test mode with dummy access token")

    # Private attribute to hold the integration instance
    _integration: Optional[OutlookIntegration] = None

    def validate_non_empty(cls, v):
        if not v or not v.strip():
            raise ValueError("Field cannot be empty or whitespace")
        return v.strip()

    def validate_cert(cls, v, values):
        if not values.get('test_mode') and not v:
            raise ValueError("certificate_base64 is required when test_mode is False")
        if v:
            try:
                base64.b64decode(v)
            except base64.binascii.Error:
                raise ValueError("Invalid base64 for certificate")
        return v

    def connect(self) -> bool:
        try:
            self._integration = OutlookIntegration(
                tenant_id=self.tenant_id,
                client_id=self.client_id,
                certificate_password=self.certificate_password,
                certificate_base64=self.certificate_base64,
                batch_size=self.batch_size,
                max_attachment_size=self.max_attachment_size,
                enable_attachments=self.enable_attachments,
            )

            if self._integration.test_connection():
                logger.info("Outlook Integration connected successfully!")
                return True
            else:
                logger.error("Outlook Integration connection test failed!")
                return False

        except ValueError as ve:
            logger.error(f"Validation error during connect: {str(ve)}")
            return False
        except Exception as e:
            logger.error(f"Failed to connect to Outlook: {str(e)}", exc_info=True)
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
        return {"processed_users": 0, "processed_emails": 0, "processed_attachments": 0, "errors": 0, "skipped_items": 0}

    def supports_groups(self) -> bool:
        return False


if __name__ == "__main__":
    import sys
    
    # Example configuration - replace with actual values
    config = {
        "tenant_id": "your_tenant_id",
        "client_id": "your_client_id",
        "certificate_base64": "your_base64_encoded_certificate",
        "certificate_password": "your_certificate_password",
        "test_mode": True  # Set to True for testing with dummy token
    }
    
    try:
        connector = OutlookConnector(**config)
        
        if connector.connect():
            logger.info("Connected successfully!")
            
            if connector.test_connection():
                logger.info("Connection test passed!")
                
                # Browse files
                result = connector.browse_files_sync()
                logger.info(f"Found {result.get('total_files', 0)} files")
                logger.info(f"Processing stats: {result.get('stats', {})}")
                
                # Example download
                # file_bytes = connector.download_file_sync("some_valid_file_path")
                # if file_bytes:
                #     logger.info(f"Downloaded file of size {len(file_bytes)} bytes")
            else:
                logger.error("Connection test failed")
                sys.exit(1)
        else:
            logger.error("Failed to connect to Outlook")
            sys.exit(1)
            
    except Exception as e:
        logger.error(f"Application error: {str(e)}", exc_info=True)
        sys.exit(1)