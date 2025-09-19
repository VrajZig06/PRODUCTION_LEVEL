import os
import sys
import requests
import time

# Add shared_utils to Python path
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

from typing import Dict, Optional, List, Union, Literal
from pydantic import Field
from queue import Queue
from urllib.parse import quote
from datetime import datetime, date
from shared_utils.logging_config import configure_logger
from shared_utils.connector_models import retry_on_error,BaseConnector

# Choose between mock and real SQL based on environment
USE_MOCK_SQL = os.getenv('USE_MOCK_SQL', 'true').lower() == 'true'

if USE_MOCK_SQL:
    from shared_utils.MockSQLDatabaseUtils import save_role_to_db, save_roles_batch_to_db, get_roles_by_origin
else:
    # In production, this would import from the real SQLDatabaseUtils
    from shared_utils.SQLDatabaseUtils import save_role_to_db, save_roles_batch_to_db, get_roles_by_origin





logger = configure_logger(__name__)

class ZoomIntegration:
    def __init__(self, account_id: str, client_id: str, client_secret: str):
        self.connector_type = "Zoom"
        self.name = "Zoom Connector"
        self.zoom_base_url = "https://api.zoom.us/v2"
        self.account_id = account_id
        self.client_id = client_id
        self.client_secret = client_secret
        self.access_token = None
        self.expire_in = None

        if self.account_id and self.client_id and self.client_secret:
            self.access_token = self._get_access_token()
            if self.access_token:
                logger.info("Access Token Set Successfully!")
        else:
            missing_vars = []
            if not self.account_id:
                missing_vars.append("Account ID")
            if not self.client_id:
                missing_vars.append("Client ID")
            if not self.client_secret:
                missing_vars.append("Client Secret")
            raise ValueError(f"Missing required parameters for ZoomIntegration: {', '.join(missing_vars)}")

    def _get_access_token(self):
        """Obtains an access token using Server-to-Server OAuth."""
        try:
            url = "https://zoom.us/oauth/token"
            response = requests.post(
                url,
                params={"grant_type": "account_credentials", "account_id": self.account_id},
                auth=(self.client_id, self.client_secret)
            )
            response.raise_for_status()
            data = response.json()
            if data.get("access_token"):
                logger.info("Access Token Fetched Successfully!")
                self.expire_in = data.get("expires_in")
                return data.get("access_token")
            else:
                logger.error(f"Failed to fetch access token: {data}")
                return None
        except requests.exceptions.RequestException as e:
            logger.error(f"Error fetching access token: {e}")
            return None

    def zoom_safe_uuid(self, raw_uuid: str) -> str:
        """Return a safe-encoded UUID for Zoom API calls."""
        once = quote(raw_uuid, safe="")
        # If UUID starts with '/' or contains '//' → must double encode
        if raw_uuid.startswith("/") or "//" in raw_uuid:
            return quote(once, safe="")
        return once

    @retry_on_error(max_retries=3, initial_delay=1)
    def _make_request(self, url: str, method: str = "GET", params: dict = None, data: dict = None) -> requests.Response:
        """Makes an authenticated request to Zoom API."""
        headers = {"Authorization": f"Bearer {self.access_token}", "Accept": "application/json"}
        # Only include Content-Type for POST/PUT requests
        if method in ["POST", "PUT"]:
            headers["Content-Type"] = "application/json"
        try:
            response = requests.request(method, url, headers=headers, params=params, json=data)
            if response.status_code == 401:
                logger.warning("Access token expired or invalid, refreshing...")
                self.access_token = self._get_access_token()
                if not self.access_token:
                    raise ValueError("Failed to refresh access token")
                headers["Authorization"] = f"Bearer {self.access_token}"
                response = requests.request(method, url, headers=headers, params=params, json=data)
            response.raise_for_status()
            return response
        except requests.exceptions.HTTPError as e:
            logger.error(f"HTTP error in request to {url}: {e.response.status_code} - {e.response.text}")
            raise
        except Exception as e:
            logger.error(f"Error in request to {url}: {e}")
            raise

    def connect(self):
        try:
            if self.access_token and self.test_connection():
                logger.info("Zoom Connector connected successfully!")
                return True
            else:
                logger.error("Zoom Connector failed to connect!")
                return False
        except Exception as e:
            logger.error(f"Connection error: {e}")
            return False

    def test_connection(self):
        try:
            url = f"{self.zoom_base_url}/users/me"
            response = self._make_request(url)
            return response.status_code == 200
        except Exception as e:
            logger.error(f"Test connection error: {e}")
            return False

    def get_all_users(self):
        """Fetches all users in the Zoom account. Requires user:read:admin scope."""
        try:
            users = []
            next_page_token = ""
            url = f"{self.zoom_base_url}/users"
            while True:
                params = {"page_size": 300, "next_page_token": next_page_token}
                response = self._make_request(url, params=params)
                data = response.json()
                users.extend(data.get('users', []))
                next_page_token = data.get("next_page_token", "")
                if not next_page_token:
                    break
            logger.info(f"Fetched {len(users)} users")
            return users
        except Exception as e:
            logger.error(f"Error fetching users: {e}")
            return []
        
    # get all recordings for particular user 
    def get_all_meetings_for_user(self,user_id:str):
        try:
            url = f"{self.zoom_base_url}/users/{user_id}/recordings"
            response = self._make_request(url)
            data = response.json()
            all_recordings_files = data.get('meetings')
            return all_recordings_files
        except requests.exceptions.HTTPError as e:
            logger.error(f"Error : {e}")
            return []
        except Exception as e:
            logger.error(f"Error : {e}")
            return []
        
    # Get All User Permission
    def get_all_user_permission(self):
        try:
            url = f"{self.zoom_base_url}/roles"
            response = self._make_request(url)
            data = response.json()
            return data
        except requests.exceptions.HTTPError as e:
            logger.error(f"Error : {e}")
            return []
        except Exception as e:
            logger.error(f"Error : {e}")
            return []
        
    # Get Role Name from role id 
    def get_role_name(self,role_id: int):
        try:
            url = f"{self.zoom_base_url}/roles"
            response = self._make_request(url)
            data = response.json()
            all_roles = data.get('roles')
            role_name = [role.get('id') == role_id for role in all_roles]
            return role_name[0]
        except Exception as e:
            logger.error(f"Error : {e}")
            return None
        
    # Get All Roles Name
    def get_all_roles_name(self):
        try:
            seen = set()
            all_users = self.get_all_users()
            for user in all_users:
                role_id = user.get('')
                role_name = self.get_role_name()
            
        except requests.exceptions.HTTPError as e:
            logger.error(f"Error : {e}")
            return []
        except Exception as e:
            logger.error(f"Error : {e}")
            return []
    
    # get all existing roles
    def _load_existing_roles(self) -> Dict[str, Dict]:
        """Load existing roles from the database."""
        try:
            roles = get_roles_by_origin("zoom") # ->   [{},{}]
            role_map = {role.get('name'): role for role in roles}
            logger.info(f"Loaded {len(role_map)} existing roles from database")
            return role_map
        except Exception as e:
            logger.error(f"Error loading existing roles from database: {str(e)}", exc_info=True)
            return {}
    
    def _ensure_role_exists(self, role_name: str, members: List[str]) -> Optional[int]:
        """
        Ensure the IAM role exists in the database and return its ID.
        If it doesn't exist, create it.
        """
        # Check cache first
        if role_name in self.role_id_cache:
            return self.role_id_cache[role_name]

        # Check preloaded roles
        if role_name in self.existing_roles:
            role_id = self.existing_roles[role_name].get("id")
            if role_id:
                self.role_id_cache[role_name] = role_id
                return role_id

        try:
            role_id = save_role_to_db(
                name=role_name,
                origin="onedrive",
                description=f"onedrive roles added.",
                created_by="system"
            )
            logger.info(f"Role Id Added: {role_id}")
            if role_id:
                self.role_id_cache[role_name] = role_id
                self.existing_roles[role_name] = {"id": role_id, "name": role_name}
                logger.info(f"Created new role '{role_name}' with ID {role_id}")
                return role_id
            else:
                logger.error(f"Failed to save role '{role_name}' to DB")
        except Exception as e:
            logger.error(f"Error ensuring role {role_name} exists: {str(e)}", exc_info=True)

        return None
        
    # Get All Transcripts Files
    def browse_file_sync(self,file_queue : Queue):
        try:
            all_user = self.get_all_users()
            
            all_files = []

            for user in all_user:
                user_id = user.get('id')
                role_id = user.get('role_id')
                role_name = self.get_role_name(role_id)
                role_id = self._ensure_role_exists(role_name)
                                
                all_meetings = self.get_all_meetings_for_user(user_id)
                
                for meeting in all_meetings:
                    meeting_id = meeting.get('id')
                    # meeting_uuid = meeting.get('uuid')
                    meeting_topic = meeting.get('topic')
                    meeting_recording_files = meeting.get('recording_files')

                    if len(meeting_recording_files) > 0:
                        transcript_and_chat_files = [ file.get('file_type') == "TRANSCRIPT" or file.get('file_type') == "CHAT" for file in meeting_recording_files ]

                        for file in transcript_and_chat_files:
                            file_info = {
                                "file_source_path" : file.get('download_url'),
                                "filename" : f"{meeting_topic.replace(" ","_")}-{meeting_id}",
                                "unique_document_id" : f"{meeting_topic.replace(" ","_")}-{meeting_id}-doc-{file.get('id')}",
                                "origin" : "zoom",
                                "user_permission" : [user.get('email')],
                                "role_permission" : [role_id],
                                "metadata" : {
                                    "id" : file.get('id'),
                                    "meeting_id" : f"zoom-{meeting_id}-{user_id}",
                                    "file_type" : file.get('file_type'),
                                    "file_size" : file.get('file_size'),
                                    "meeting_duration" : file.get('duration')
                                }
                                
                            }
                            
                            if file_queue:
                                file_queue.put(file_info)
                            
                            all_files.append(file_info)
                            
            return all_files

        except requests.exceptions.HTTPError as e:
            logger.error(f"Error : {e}")
            return []
        except Exception as e:
            logger.error(f"Error : {e}")
            return []
    
    # Downlaod File Sync
    def download_file_sync(self,file_path:str):
        try:
            if file_path is None:
                logger.error(f"Error : File Path is wrong!")
                return
            
            # Downlaod the content
            response = self._make_request(file_path)
            return response.content

        except requests.exceptions.HTTPError as e:
            logger.error(f"Error : {e}")
            return []
        except Exception as e:
            logger.error(f"Error : {e}")
            return []
        


class ZoomConnector(BaseConnector):
    connector_type: Literal['zoom'] = "zoom"
    name: str = "Zoom Connector"

    # Authentication Paramater
    account_id: str = Field(...,description="This is Account Id get from App.")
    client_id : str = Field(...,description="This is Client Id that get from App")
    client_secret : str = Field(...,description="This is Client secret get from App")

    # ZoomIntegration class's Instance
    _integration = Optional[ZoomIntegration] = None

    # connect Method
    def connect(self):
        self._integration = ZoomIntegration(
            account_id=self.account_id,
            client_id=self.client_id,
            client_secret=self.client_secret
        )
        
        # Check for Access Token Access 
        if self._integration.access_token is not None:
            logger.info("Zoom Connector Connected Successfully!")
            return True
        else:
            logger.info("Zoom Connector Failed to Connect!")
            return False
        
    # test connection 
    def test_connection(self):
        try:
            if self._integration is None:
                logger.error("Please Call Connect Method to connect Zoom!")
            if self._integration.test_connection():
                logger.info("Test Connection of Zoom Successfully!")
            else:
                logger.error("Test Connection Failed with Zoom")
        except requests.exceptions.HTTPError as e:
            logger.error(f"Error : {e}")
        except Exception as e:
            logger.error(f"Error : {e}")
            
    # Browse file sync
    def browse_files_sync(self, file_queue = None):
        try:
            all_files = self._integration.browse_file_sync(file_queue)
            return {
                "files" : all_files,
                "groups" : []
            }
        except requests.exceptions.HTTPError as e:
            logger.error(f"Error : {e}")
            return {"files" : [], "groups" : []}
        except Exception as e:
            logger.error(f"Error : {e}")
            return {"files" : [], "groups" : []}
        
    # download file 
    def download_file_sync(self, file_path):
        try:
            if file_path is None:
                logger.error("File Path is empty!")
                return
            
            return self._integration.download_file_sync(file_path)
        except Exception as e:
            logger.error(f"Error : {e}")
            return b''


if __name__ == "__main__":
    print("Welcome to Zoom")
    integration = ZoomIntegration(
        account_id="dQs-pMacRi6oSbOUcrLvCw",
        client_id="fkaKfBTqT2SCM8XOf5i7KA",
        client_secret="tjaFXiTPLy0G4EgHdAr8OyWp5Alubj4G"
    )

    print(integration.get_all_users())
    print(integration.get_all_user_permission())
    




  

  