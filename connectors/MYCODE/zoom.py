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
from urllib.parse import urlparse, quote,quote_plus
from datetime import date

import jwt
import uuid
import base64
import requests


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

# Account ID : dQs-pMacRi6oSbOUcrLvCw
# Client ID : fkaKfBTqT2SCM8XOf5i7KA
# Client Secret : 3dHWMiPIAmNFpEVLl0mjBGTiZXRHcJf3

logger = configure_logger(__name__)

class ZoomIntegration:
  def __init__(self,account_id:str,client_id:str,client_secret:str):

    # Connector Type
    self.connector_type = "Zoom"
    self.name = "Zoom Connector"

    # Zoom URL
    self.zoom_base_url = "https://api.zoom.us/v2" 

    # Authentication Parameter 
    self.account_id = account_id
    self.client_id = client_id
    self.client_secret = client_secret

    # Access Token
    self.access_token = None
    self.expire_in = None

    if self.account_id and self.client_id and self.client_secret:
      self.access_token = self._get_access_token()
      if self.access_token is not None : logger.info("Access Token Set Successfully!")

    # Validate All Constuctor Attributes
    if not all([self.account_id,self.client_id,self.client_secret]):
      missing_vars = []
      if not self.account_id: missing_vars.append("Account ID")
      if not self.client_id :missing_vars.append("Client ID")
      if not self.client_secret : missing_vars.append("Client Secret")

      raise ValueError(f"Missing Required Parameters for ZoomIntegration : {", ".join(missing_vars)}")


  # Generate Access Token
  def _get_access_token(self):
    """Obtains an access token using certificate-based authentication."""
    try:
        url = "https://zoom.us/oauth/token"
        response = requests.post(url,
        params={"grant_type": "account_credentials", "account_id": self.account_id},
        auth=(self.client_id, self.client_secret))

        data = response.json()

        if data.get("access_token"): logger.info("Access Token Fetched Successfully!")
        else: logger.info("Access Token not fetched Successfully!")

        # Set Expirein time
        self.expire_in = data.get("expires_in")

        # access token
        access_token = data.get("access_token")

        return access_token
    except Exception as e:
      logger.error(f"Error : {e}")
      

  def zoom_safe_uuid(self, raw_uuid: str) -> str:
    """Return a safe-encoded UUID for Zoom API calls."""
    once = quote(raw_uuid, safe="")
    # If UUID starts with '/' or contains '//' → must double encode
    if raw_uuid.startswith("/") or "//" in raw_uuid:
        return quote(once, safe="")
    return once

  # Method : Make Request with Retry Logic
  @retry_on_error(max_retries=3, initial_delay=1)
  def _make_request(self, url: str, method: str = "GET",params : dict = {}) -> requests.Response:
        """Makes an authenticated request to Outlook REST API."""
        headers = {
            "Authorization": f"Bearer {self.access_token}",
            "Accept": "application/json",
            "Content-Type": "application/json"
        }

        response = requests.request(method, url, headers=headers,params=params) 
        response.raise_for_status()
        return response 

  # Connect Method 
  def connect(self):
    try:
      if self.access_token is not None:
        logger.info("Zoom Connector Connect Successfully!")
        return True
      else:
        logger.info("Zoom Connector failed to Connect!")
        return False
    except Exception as e:
      logger.error(f"Error : {e}")
      return False
    
  # Test Connection by making requests
  def test_connection(self):
    try:
      url = "https://api.zoom.us/v2/users/me"
      response = self._make_request(url)
      data = response.json()
      if response.status_code != 200 : return False
      return True
    except Exception as e:
      logger.error(f"Error : {e}")

  # Get All Users 
  def get_all_users(self):  
    """
    Permission : user:read:admin, user:read
    """
    try:
      users = []
      next_page_token = ""
      while True:

        url = f"{self.zoom_base_url}/users"

        # Pagination Handling
        params = {
          "page_size": 30,
          "next_page_token": next_page_token
        }

        response = self._make_request(url,params=params)
        data = response.json()

        users.extend(data.get('users',[]))

        # Stop if no more pages
        next_page_token = data.get("next_page_token", "")
        if not next_page_token:
            break

      return users
    
    except Exception as e:
      logger.error(f"Error : {e}")
      return []
    
  # Get All User's Past Meetings
  def get_all_meetings(self):
    """
    Permission : meeting:read:admin
    """
    today = date.today().strftime("%Y-%m-%d")
    meetings = []
    users = self.get_all_users()

    try:
      for user in users:
        user_id = user.get('id')
        next_page_token = ""

        while True:
          url = f"{self.zoom_base_url}/users/{user_id}/meetings?from=2025-08-01&to={today}"
          params = { 
            "page_size": 30,
            "next_page_token": next_page_token
          }
          response = self._make_request(url,params=params)
          data = response.json()
          meetings.extend(data.get('meetings'))

          # Stop if no more pages
          next_page_token = data.get("next_page_token", "")
          if not next_page_token:
              break  
            
        logger.info(f"{len(meetings)} Meetings are fetched Successfully!")
        return meetings

    except Exception as e:
      logger.error(f"Error : {e}")  
      return []
    
  def get_meeting_details(self, meeting_id: str):
        """Fetches details for a specific meeting using /meetings/{meetingId}. Requires meeting:read or meeting:read:admin."""
        try:
            meeting_id = self.zoom_safe_uuid(meeting_id)
            url = f"{self.zoom_base_url}/meetings/{meeting_id}"
            response = self._make_request(url)
            meeting_details = response.json()
            logger.info(f"Fetched details for meeting ID {meeting_id}: {meeting_details.get('topic')}")
            return meeting_details
        except requests.exceptions.HTTPError as e:
            logger.error(f"HTTP error fetching meeting {meeting_id}: {e.response.status_code} - {e.response.text}")
            return None
        except Exception as e:
            logger.error(f"Error fetching meeting {meeting_id}: {e}")
            return None
          
          
  def get_participants(self,meeting_uuid):
    try:
      encoded_uuid = self.zoom_safe_uuid(meeting_uuid)
      url = f"{self.zoom_base_url}/past_meetings/{encoded_uuid}/participants"
      response = self._make_request(url)
      data = response.json()
      return data
    except Exception as e:
      logger.error(f"Erorr : {e}")
      return []
      
          
if __name__ == "__main__":
  print("Welcome to Zooms")
  _integration = ZoomIntegration("dQs-pMacRi6oSbOUcrLvCw","fkaKfBTqT2SCM8XOf5i7KA","3dHWMiPIAmNFpEVLl0mjBGTiZXRHcJf3")
  _integration.connect()
  all_meetings = _integration.get_all_meetings()
  print(f"Meetings : {all_meetings}")
  
  
  # for meeting in all_meetings:
  #   details = _integration.get_meeting_details(meeting.get('id'))
  participants = _integration.get_participants("pgjrLQK9SHWFl0Od2W0j6g==")
  print(participants)
  
    # ------------ METHODS FOR USE -----------------
  

    # def get_all_meetings(self):
    #     """Fetches all past meetings for all users. Requires meeting:read:admin scope."""
    #     today = date.today().strftime("%Y-%m-%d")
    #     meetings = []
    #     users = self.get_all_users()
    #     try:
    #         for user in users:
    #             user_id = user.get('id')
    #             if not user_id:
    #                 logger.warning(f"Skipping user with missing ID: {user}")
    #                 continue
    #             next_page_token = ""
    #             url = f"{self.zoom_base_url}/users/{user_id}/meetings"
    #             while True:
    #                 params = {"type": "past", "page_size": 300, "from": "2025-08-01", "to": today}
    #                 response = self._make_request(url, params=params)
    #                 data = response.json()
    #                 meetings.extend(data.get('meetings', []))
    #                 next_page_token = data.get("next_page_token", "")
    #                 if not next_page_token:
    #                     break
    #         logger.info(f"Fetched {len(meetings)} meetings")
    #         return meetings
    #     except Exception as e:
    #         logger.error(f"Error fetching meetings: {e}")
    #         return []

    # def get_meeting_details(self, meeting_id: str):
    #     """
    #     Fetches details for a specific meeting using /meetings/{meetingId}. Requires meeting:read or meeting:read:admin.
        
    #     Output:
    #     {
    #       "uuid": "pgjrLQK9SHWFl0Od2W0j6g==",
    #       "id": 95675943477,
    #       "host_id": "EkIR0flsQ4yhj0hgqu85bg",
    #       "host_email": "vrajm@zignuts.com",
    #       "assistant_id": "",
    #       "topic": "Test Meeting",
    #       "type": 2,
    #       "status": "waiting",
    #       "start_time": "2025-09-18T05:00:00Z",
    #       "duration": 15,
    #       "timezone": "Asia/Calcutta",
    #       "agenda": "",
    #       "created_at": "2025-09-18T04:55:25Z",
    #       "start_url": "https://zoom.us/s/95675943477?zak=...",
    #       "join_url": "https://zoom.us/j/95675943477?pwd=EN5HPwNDPSvvZldaaup4PRR8e9ggxy.1",
    #       "password": "HK9f7u",
    #       "h323_password": "806744",
    #       "pstn_password": "806744",
    #       "encrypted_password": "EN5HPwNDPSvvZldaaup4PRR8e9ggxy.1",
    #       "settings": {
    #         "host_video": true,
    #         "participant_video": true,
    #         "cn_meeting": false,
    #         "in_meeting": false,
    #         "join_before_host": true,
    #         "jbh_time": 0,
    #         "mute_upon_entry": false,
    #         "watermark": false,
    #         "use_pmi": false,
    #         "approval_type": 2,
    #         "audio": "both",
    #         "auto_recording": "none",
    #         "auto_add_recording_to_video_management": {
    #           "enable": false
    #         },
    #         "enforce_login": false,
    #         "enforce_login_domains": "",
    #         "alternative_hosts": "",
    #         "alternative_host_update_polls": false,
    #         "alternative_host_manage_meeting_summary": false,
    #         "alternative_host_manage_cloud_recording": false,
    #         "close_registration": false,
    #         "show_share_button": false,
    #         "allow_multiple_devices": false,
    #         "registrants_confirmation_email": true,
    #         "waiting_room": false,
    #         "request_permission_to_unmute_participants": false,
    #         "registrants_email_notification": true,
    #         "meeting_authentication": false,
    #         "encryption_type": "enhanced_encryption",
    #         "approved_or_denied_countries_or_regions": {
    #           "enable": false
    #         },
    #         "breakout_room": {
    #           "enable": false
    #         },
    #         "internal_meeting": false,
    #         "continuous_meeting_chat": {
    #           "enable": false,
    #           "auto_add_invited_external_users": false,
    #           "auto_add_meeting_participants": false
    #         },
    #         "participant_focused_meeting": false,
    #         "push_change_to_calendar": false,
    #         "resources": [],
    #         "allow_host_control_participant_mute_state": false,
    #         "alternative_hosts_email_notification": true,
    #         "show_join_info": false,
    #         "device_testing": false,
    #         "focus_mode": false,
    #         "meeting_invitees": [
    #           {
    #             "email": "harshk@zignuts.com",
    #             "internal_user": false
    #           }
    #         ],
    #         "private_meeting": false,
    #         "email_notification": true,
    #         "host_save_video_order": false,
    #         "sign_language_interpretation": {
    #           "enable": false
    #         },
    #         "email_in_attendee_report": false
    #       },
    #       "creation_source": "web_portal",
    #       "pre_schedule": false
    #     }

    #     """
    #     try:
    #         url = f"{self.zoom_base_url}/meetings/{meeting_id}"  # Numeric ID, no encoding needed
    #         response = self._make_request(url)
    #         meeting_details = response.json()
    #         logger.info(f"Fetched details for meeting ID {meeting_id}: {meeting_details.get('topic')}")
    #         return meeting_details
    #     except requests.exceptions.HTTPError as e:
    #         logger.error(f"HTTP error fetching meeting {meeting_id}: {e.response.status_code} - {e.response.text}")
    #         return None
    #     except Exception as e:
    #         logger.error(f"Error fetching meeting {meeting_id}: {e}")
    #         return None

    # def get_participants_in_meetings(self, meeting_uuid: str):
    #     """Fetches participants for a past meeting using /past_meetings/{meetingUUID}/participants."""
    #     try:
    #         encoded_uuid = self.zoom_safe_uuid(meeting_uuid)
    #         url = f"{self.zoom_base_url}/past_meetings/{encoded_uuid}/participants"
    #         participants = []
    #         next_page_token = ""
    #         while True:
    #             params = {"page_size": 300, "next_page_token": next_page_token}
    #             response = self._make_request(url, params=params)
    #             data = response.json()
    #             participants.extend(data.get('participants', []))
    #             next_page_token = data.get("next_page_token", "")
    #             if not next_page_token:
    #                 break
    #         logger.info(f"Fetched {len(participants)} participants for meeting UUID {meeting_uuid}")
    #         return participants
    #     except requests.exceptions.HTTPError as e:
    #         logger.error(f"HTTP error fetching participants for UUID {meeting_uuid}: {e.response.status_code} - {e.response.text}")
    #         return []
    #     except Exception as e:
    #         logger.error(f"Error fetching participants for UUID {meeting_uuid}: {e}")
    #         return []
          
    # def get_recordings_in_meetings(self,meeting_uuid):
    #   try:
    #     encoded_uuid = self.zoom_safe_uuid(meeting_uuid)
    #     url = f"{self.zoom_base_url}/meetings/{encoded_uuid}/chat"
    #     response = self._make_request(url)
    #     data = response.json()
    #     return data
    #   except requests.exceptions.HTTPError as e:
    #     logger.error(f"HTTP error fetching attachments for UUID {meeting_uuid}: {e.response.status_code} - {e.response.text}")
        