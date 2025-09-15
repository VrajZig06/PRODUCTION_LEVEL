import os
import sys

# Add shared_utils to Python path
import sys
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))
from datetime import datetime, timedelta  # Added timedelta

import io
import base64
from datetime import datetime
import requests
import traceback
import time
from queue import Full, Queue
from functools import wraps
from urllib.parse import urlparse, quote

import jwt

from typing import Dict, Optional, List, BinaryIO, Union, Literal,Set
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

# Custom decorator for token refresh
def token_refresh_required(func):
    """Decorator to handle token refresh on 401 errors"""
    @wraps(func)
    def wrapper(self, *args, **kwargs):
        max_retries = 2
        for attempt in range(max_retries):
            try:
                return func(self, *args, **kwargs)
            except requests.exceptions.HTTPError as e:
                if e.response.status_code == 401 and attempt < max_retries - 1:
                    logger.warning(f"Token expired (401), refreshing token. Attempt {attempt + 1}/{max_retries}")
                    self._refresh_access_token()
                    continue
                else:
                    raise
            except Exception as e:
                if attempt < max_retries - 1:
                    logger.warning(f"Request failed, retrying. Attempt {attempt + 1}/{max_retries}. Error: {str(e)}")
                    continue
                else:
                    raise
        return None
    return wrapper

# TeamIntegration Class 
class TeamIntegration:
    def __init__(self,  tenant_id: str, client_id: str, certificate_base64: str, certificate_password: str):

        # Connector Type
        self.connector_type = "Teams"
        self.name = f"Teams Connector"

        # Microsoft URL
        self.microsoft_graph_url = "https://graph.microsoft.com/v1.0" 

        # Mode for Testing
        self.test_mode = True

        # Authentication parameters
        self.tenant_id = tenant_id
        self.client_id = client_id
        self.certificate_base64 = certificate_base64
        self.certificate_password = certificate_password

        # Access Token
        self.access_token = None

        # Validate all Constructor Attributes
        if not all([self.tenant_id,self.client_id,self.certificate_base64,self.certificate_password]):
            missing_vars = []
            if not self.tenant_id: missing_vars.append("tenant_id")
            if not self.client_id: missing_vars.append("client_id")
            if not self.certificate_base64 : missing_vars.append("certificate_base64")
            if not self.certificate_password : missing_vars.append("certificate_password")
            raise ValueError(f"Missing required parameters for OutlookIntegration: {', '.join(missing_vars)}")


    # Get Access Token
    def _get_access_token(self):
        """Obtains an access token using certificate-based authentication."""
        try:

            if self.test_mode:
                logger.info("Test mode enabled - returning dummy access token")
                return """EwBYBMl6BAAUBKgm8k1UswUNwklmy2v7U/S+1fEAAY6sv+HxtCOog+oIkU/F/Bga+c5nziDeoQqV2siIpXeCOHdUDfKjJ3DWFIx6lWb0L9LZfDHuBHPF1kTovQFlJsbcoJvwMaO73lM+nyejaIvi/AoSkQROHoJqpfOXgxz+DvoEAcOfpwXFf8eqKpqkf9WGJ6OLkePmNToWTGnet5UOdtAQzRrx81/ohh6+NLopac34huZdVzwDnj/RMLb/4YyKrj2GpocfKr0GQ/fRwgwRHkLB3L6fn1tR5pf5+6u9V8XYlVzgQNs6ocqNKX4ubARVkAQkoGbu4KP0kq4laa+/vYCAcasTfvX1bkwMnTv+4kBaPE69YWQcUahPhwqKjJgQZgAAEAV9G4++5MWyark09xTyNmUgAxP/JVdzFB2uwMHuE3DvKGRmQBpv70v7jjP06SNwQc6jk3qL0otPcvGOhPcIjMJQNnnS3NyNiXMZbVvIA+GyMn2y8EZ9IgCYrvWcVZeoM8N1jEh38/hqaLbOs0/lgX8I9rPuvJvGkOYbIdcTeta8Kz2AqUKHEEqmY/qgPzmcAdCfv9YI/XadcU3ZWE8mc0OOuStsQVvHwR9B52g5JatiW6CnYTZBnjSDGtuEOVRGg1bR40dYEVHRC5nMofvJczy0rTrxpbJJ79aB93DnQqpEqH1ofSuFcGwXEK9038wLlhFFZ1ej8n67KLEr0L0cPLcjf63aHABdBrjR2IS40tPOJgxNNBmv1ICqeypIgGCsojbSKPaliaB4dsGNiUlnbJctAzi11ifNMF+gw62E2suI9eHfVjmfxY+saBrDS5c7imOHnzx7TrfnDlmu0XBw51PIxMtwMpCu3A3bYgHh+GYLYmWO3t8DE84LkKgf1uSpnXGvJUuXmczBxO0mLKvZ5CQK7qdz/YxA2d38uSdeGguWQICB68O43JkNP+wIh/XR/FfU80EvolVhewbJoqM7dc4NnVu0kgUJzxo9mXY5asK5Zq961fsGclHTG2lZMZ5cKA2sx35vobEhbpbovMPebrHtb11PAnnGtwPim7OwzK1Vbuuna9w1t6JSpbCM30fWUdlUX9z02qv3jupY//sHsdL4BJmJN0KAf9YaQ72JU/a3OasXrM8SzyNX1++sWoZrK2EkdxnTbK0TtVZTmcWWjBLvtllyTTZCt+t+mrELPkvScgk+3OTh5xVpfC+yXPU+oBNtmlkGhTKQ+W2KJOsXR7vHE7EmgBvl3ndLK3Pn5XAUzdy6TRxtsEqmApLsUH+7K5ueOgGqnDYCX1vwcLfxhmUQOfJNZhMB3aUuUwaRD3GOzfJTG0iClDAWavC4B/BRTcoHqzXr+D85UT3rDYwU1cNztxwpnjHBNjzwt3MO+WrYEGR1KXv1FJJ6/HNGZfyStepf7gz3NsbFYtoxnmOps0WpJ+33WUwFCxgaO0adlKv9EgrRUpTi6T/mX1LVSc9Zn64ZXQM="""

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
            raise RuntimeError("Failed to obtain access token") from e


    # Method : Make Request with Retry Logic
    @retry_on_error(max_retries=3, initial_delay=1)
    def _make_request(self, url: str, method: str = "GET") -> requests.Response:
        """Makes an authenticated request to Outlook REST API."""

        if self.access_token is None:
            self.access_token = self._get_access_token

        headers = {
            "Authorization": f"Bearer {self.access_token}",
            "Accept": "application/json",
            "Content-Type": "application/json;odata=verbose"
        }

        response = requests.request(method, url, headers=headers)
        response.raise_for_status()
        return response 
    
    # Method: Test Connection
    def test_connection(self):
        """
        Tests the connection by fetching users.
        """
        try:
            url = f"{self.microsoft_graph_url}/users?$top=1"
            response = self._make_request(url)
            if response.status_code == 200:
                logger.info("Connection test successful")
                return True
            else:
                logger.warning(f"Connection test failed with status {response.status_code}")
                return False
        except Exception as e:
            logger.error(f"Connection test failed: {str(e)}")
            return False
        
    # Method : Microsoft Teams Groups
    def support_group(self):
        return False
    
    # Method : Connect 
    def connect(self) -> bool:
        """Connect to Teams - already done in __init__"""
        self.access_token = self._get_access_token()
        return self.access_token is not None
    
    # Method : Downlaod all attachments content
    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        """Synchronous wrapper for download_file"""
        try:
            if file_path is None:
                logger.warning("File path is None, cannot download file.")
                return b""

            response = self._make_request(file_path)
            response.raise_for_status()
            return response.content # raw file byte
        
        except Exception as e:
            logger.error(f"Failed to download attachment for message {file_path}: {str(e)}", exc_info=True)
            return None
    
    # Get All Users with Pagination
    def get_all_users(self):
        try:
            url = f"{self.microsoft_graph_url}/users"
            data = []
            while url:
                response = self._make_request(url)
                if response.status_code != 200:
                    logger.error(f"Failed to fetch users: {response.status_code}")
                    return []
                json_data = response.json()
                if 'error' in json_data:
                    logger.error(f"API error: {json_data['error']}")
                    return []
                data.extend(json_data.get('value', []))
                url = json_data.get('@odata.nextLink')
            return data
        except Exception as e:
            logger.error(f"Error fetching users: {str(e)}")
            return []

    # Get All Team IDs for Tenant with Pagination and Efficiency
    def get_all_teams(self):
        try:
            team_ids = set()
            all_users = self.get_all_users()
            if not all_users:
                logger.warning("No users found - cannot fetch teams")
                return []

            for user in all_users:
                user_id = user.get('id')
                if not user_id or not isinstance(user_id, str):
                    logger.warning("Invalid user ID - skipping")
                    continue

                url = f"{self.microsoft_graph_url}/users/{user_id}/joinedTeams"
                data = []
                while url:
                    response = self._make_request(url)
                    if response.status_code != 200:
                        logger.warning(f"Failed to fetch teams for user {user_id}: {response.status_code}")
                        break
                    json_data = response.json()
                    if 'error' in json_data:
                        logger.error(f"API error for user {user_id}: {json_data['error']}")
                        break
                    data.extend(json_data.get('value', []))
                    url = json_data.get('@odata.nextLink')

                for team in data:
                    team_id = team.get('id')
                    if team_id and isinstance(team_id, str) and team_id not in team_ids:
                        team_ids.add(team_id)
                    else:
                        logger.warning(f"Invalid or duplicate team ID: {team_id}")

            return list(team_ids)
        except Exception as e:
            logger.error(f"Error fetching teams: {str(e)}")
            return []
        
    # Get All Channels for Particular Team with Pagination
    def all_channels_for_team(self, team_id: str):
        if not team_id or not isinstance(team_id, str):
            logger.warning("Invalid team_id - skipping")
            return []
        try:
            url = f"{self.microsoft_graph_url}/teams/{team_id}/channels"
            data = []
            while url:
                response = self._make_request(url)
                if response.status_code != 200:
                    logger.warning(f"Failed to fetch channels for team {team_id}: {response.status_code}")
                    return []
                json_data = response.json()
                if 'error' in json_data:
                    logger.error(f"API error for team {team_id}: {json_data['error']}")
                    return []
                data.extend(json_data.get('value', []))
                url = json_data.get('@odata.nextLink')
            return data
        except Exception as e:
            logger.error(f"Error fetching channels for team {team_id}: {str(e)}")
            return []
        
    # Get All Channel Users with Pagination
    def get_all_channel_users(self, team_id: str, channel_id: str):
        if not team_id or not channel_id or not isinstance(team_id, str) or not isinstance(channel_id, str):
            logger.warning("Invalid team_id or channel_id - skipping")
            return []
        try:
            url = f"{self.microsoft_graph_url}/teams/{team_id}/channels/{channel_id}/members"
            data = []
            while url:
                response = self._make_request(url)
                if response.status_code != 200:
                    logger.warning(f"Failed to fetch members for channel {channel_id}: {response.status_code}")
                    return []
                json_data = response.json()
                if 'error' in json_data:
                    logger.error(f"API error for channel {channel_id}: {json_data['error']}")
                    return []
                data.extend(json_data.get('value', []))
                url = json_data.get('@odata.nextLink')
            emails = [member.get('email', 'Unknown') for member in data if member.get('email')]  # Skip missing emails
            return emails
        except Exception as e:
            logger.error(f"Error fetching members for channel {channel_id}: {str(e)}")
            return []

    # Standardized All Attachments
    def get_all_attachments_formatted(self, attachments_list: List[Dict], parent_message_id: str, channel_members: List[str], file_queue: Optional[Queue] = None):
        try:
            formatted_attachments = []
            for attachment in attachments_list or []:  # Handle empty list
                content_url = attachment.get('contentUrl')
                if not content_url or not isinstance(content_url, str):
                    logger.warning(f"Missing or invalid contentUrl for attachment {attachment.get('id')} - skipping")
                    continue

                # parsed_url = urlparse(content_url)
                # if 'sharepoint.com' not in parsed_url.netloc and 'onedrive.com' not in parsed_url.netloc:
                #     logger.info(f"Skipping external attachment: {content_url}")
                #     continue  # External - skip download

                file_content_raw = self.download_file_sync(content_url)
                if file_content_raw is None:
                    continue  # Failed download - skip

                file_info = {
                    "file_source_path": content_url,
                    "filename": attachment.get('name', 'unknown'),
                    "unique_document_id": f"teams-msg-{parent_message_id}-att-{attachment.get('id', 'unknown')}",
                    "origin": "teams",
                    "storage_id": f"teams-msg-{parent_message_id}-att-{attachment.get('id', 'unknown')}",
                    "file_content_raw": file_content_raw,
                    "metadata": {
                        "conversation_id": f"teams-conv-{parent_message_id}",
                        "parent_message_id": parent_message_id,
                        "document_type": "attachment",
                        "user_permissions": channel_members,
                        "attachment_list": []  # Empty as per original
                    }
                }

                if file_queue:
                    try:
                        file_queue.put_nowait(file_info)  # Non-blocking
                    except Full:
                        logger.warning("Queue full - skipping put")
                formatted_attachments.append(file_info)

            return formatted_attachments
        except Exception as e:
            logger.error(f"Error formatting attachments for message {parent_message_id}: {str(e)}", exc_info=True)
            return []

    # Get All Parent Messages with Pagination and Resets
    def browse_file_sync(self, file_queue: Optional[Queue] = None):
        try:
            all_documents = []
            teams = self.get_all_teams()
            if not teams:
                logger.warning("No teams found - returning empty")
                return all_documents

            for team in teams:
                all_channels = self.all_channels_for_team(team)
                if not all_channels:
                    logger.warning(f"No channels for team {team} - skipping")
                    continue

                for channel in all_channels:
                    channel_id = channel.get('id')
                    if not channel_id:
                        logger.warning("Channel missing ID - skipping")
                        continue

                    # Fetch parent messages with pagination
                    url = f"{self.microsoft_graph_url}/teams/{team}/channels/{channel_id}/messages?$filter=replyToId eq null"
                    parent_messages = []
                    while url:
                        response = self._make_request(url)
                        if response.status_code != 200:
                            logger.warning(f"Failed to fetch parent messages for channel {channel_id}: {response.status_code}")
                            break
                        json_data = response.json()
                        if 'error' in json_data:
                            logger.error(f"API error for channel {channel_id}: {json_data['error']}")
                            break
                        parent_messages.extend(json_data.get('value', []))
                        url = json_data.get('@odata.nextLink')

                    channel_members = self.get_all_channel_users(team, channel_id)

                    for parent_message in parent_messages:
                        parent_message_id = parent_message.get('id')
                        if not parent_message_id:
                            logger.warning("Parent message missing ID - skipping")
                            continue

                        # Reset per message
                        attachment_ids_list = []
                        all_attachments = []

                        # Attachments in parent message
                        attachments = parent_message.get('attachments', [])
                        attachment_ids_list.extend([att.get('id') for att in attachments if att.get('id')])
                        all_attachments.extend(attachments)

                        # Fetch replies with pagination
                        url = f"{self.microsoft_graph_url}/teams/{team}/channels/{channel_id}/messages/{parent_message_id}/replies"
                        replies = []
                        while url:
                            response = self._make_request(url)
                            if response.status_code != 200:
                                logger.warning(f"Failed to fetch replies for message {parent_message_id}: {response.status_code}")
                                break
                            json_data = response.json()
                            if 'error' in json_data:
                                logger.error(f"API error for message {parent_message_id}: {json_data['error']}")
                                break
                            replies.extend(json_data.get('value', []))
                            url = json_data.get('@odata.nextLink')

                        replies_messages = []
                        for reply in replies:
                            reply_id = reply.get('id')
                            if not reply_id:
                                continue

                            # Attachments in reply
                            reply_attachments = reply.get('attachments', [])
                            attachment_ids_list.extend([att.get('id') for att in reply_attachments if att.get('id')])
                            all_attachments.extend(reply_attachments)

                            reply_message = {
                                "message_id": f"msg-{parent_message_id}-reply-{reply_id}",
                                "subject": reply.get('subject', "Unknown"),
                                "from": reply.get('from', {}).get('user', {}).get('userPrincipalName', "Unknown"),
                                "content": reply.get('body', {}).get('content', ""),
                                "attachments": [
                                    {
                                        "filename": att.get('name', "unknown"),
                                        "document_id": f"teams-msg-{parent_message_id}-att-{att.get('id', 'unknown')}",
                                        "contentType": att.get('contentType', "unknown")
                                    } for att in reply_attachments
                                ]
                            }
                            replies_messages.append(reply_message)

                        # Parent message file info
                        file_info = {
                            "file_source_path": f"teams/{team}/channels/{channel_id}/messages/{parent_message_id}",
                            "filename": parent_message.get('subject', "Unknown"),
                            "unique_document_id": f"teams-{parent_message_id}",
                            "content_hash": parent_message.get('body', {}).get('content', ""),
                            "origin": "Teams",
                            "storage_id": f"teams/{team}/channels/{channel_id}/messages/{parent_message_id}",
                            "metadata": {
                                "conversation_id": f"teams-conv-{parent_message_id}",
                                "document_type": "teams_conversations",
                                "user_permissions": channel_members or [],
                                "attachments_list": attachment_ids_list,
                                "messages": replies_messages
                            }
                        }

                        all_documents.append(file_info)
                        if file_queue:
                            try:
                                file_queue.put_nowait(file_info)
                            except Full:
                                logger.warning("Queue full - skipping put for parent message")

                        # Attachments
                        formatted_attachments = self.get_all_attachments_formatted(all_attachments, parent_message_id, channel_members, file_queue)
                        all_documents.extend(formatted_attachments)

            return all_documents
        except Exception as e:
            logger.error(f"Error in browse_file_sync: {str(e)}", exc_info=True)
            return []

# Teams Connector (updated with validation)
class TeamsConnector(BaseConnector):
    connector_type: Literal['teams'] = "teams"
    name: str = "Teams"

    # Authentication Parameters
    tenant_id: str = Field(..., description="Microsoft tenant ID")
    client_id: str = Field(..., description="Application client ID")
    certificate_base64: Optional[str] = Field(None, description="Base64 encoded certificate for cert auth")
    certificate_password: Optional[str] = Field(None, description="Certificate password if required")

    # Private attribute to hold the integration instance
    _integration: Optional[TeamIntegration] = None

    # Connect Method
    def connect(self):
        if not all([self.tenant_id, self.client_id, self.certificate_base64, self.certificate_password]):
            logger.error("Missing required authentication parameters")
            return False
        self._integration = TeamIntegration(
            tenant_id=self.tenant_id,
            client_id=self.client_id,
            certificate_password=self.certificate_password,
            certificate_base64=self.certificate_base64
        )
        if self._integration.connect():
            logger.info("Teams Integration Connected Successfully!")
            return True
        else:
            logger.error("Teams Integration failed to Connect!")
            return False

    # Test the Connection
    def test_connection(self):
        try:
            if self._integration is None:
                if not self.connect():
                    return False
            return self._integration.test_connection()
        except Exception as e:
            logger.error(f"Test connection failed: {str(e)}")
            return False

    # Browse Files Sync
    def browse_files_sync(self):
        try:
            if not self._integration:
                if not self.connect():
                    return {"files": [], "error": "Failed to connect"}
            file_queue = Queue(maxsize=1000)  # Example limit to prevent overflow
            files = self._integration.browse_file_sync(file_queue)
            if not files:
                logger.warning("No files found")
            return {"files": files, "groups": []}
        except Exception as e:
            logger.error(f"Error in browse_files_sync: {str(e)}")
            return {"files": [], "error": str(e)}

    # Download File Sync
    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        try:
            if not self._integration:
                if not self.connect():
                    return None
            return self._integration.download_file_sync(file_path)
        except Exception as e:
            logger.error(f"Error downloading file {file_path}: {str(e)}", exc_info=True)
            return None