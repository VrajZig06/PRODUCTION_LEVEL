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


# OutlookIntegration class
class OutlookIntegration:

    # Take Tenant Id and Client Id and Client Secret as Optional Field for Testing
    def __init__(self, tenant_id: str, client_id: str, certificate_base64: str, certificate_password: str):
        # Connector Type
        self.connector_type = "outlook"
        self.name = f"Outlook Connector"

        # Microsoft URL
        self.microsoft_graph_url = "https://graph.microsoft.com/v1.0" 

        # Mode is for Testing
        self.test_mode = False

        # Authentication parameters
        self.tenant_id = tenant_id
        self.client_id = client_id
        self.certificate_base64 = certificate_base64
        self.certificate_password = certificate_password

        # Access token
        self.access_token = self._get_access_token()

        # App Permission
        self.app_permission = self._app_permission(self.access_token)

        # Validate all constructor attributes
        if not all([self.tenant_id, self.client_id, self.certificate_base64,self.certificate_password ]):
            missing_vars = []
            if not self.tenant_id: missing_vars.append("tenant_id")
            if not self.client_id: missing_vars.append("client_id")
            if not self.certificate_base64: missing_vars.append("certificate_base64")
            if not self.certificate_password: missing_vars.append("certificate_password")           
            raise ValueError(f"Missing required parameters for OutlookIntegration: {', '.join(missing_vars)}")
        
    # Get Access Token by OAUTH2.0 with Certificate Based Authentication
    def _get_access_token(self) -> str:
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
                if "Mail.Read.All" in decoded["roles"]:
                    # App-only token
                    self.app_permission = True
                    return True
            else:
                # Delegated token
                self.app_permission = False

        except Exception as e:
            logger.error(f"Error fetching app permissions: {str(e)}", exc_info=True)
            return None

    def supports_groups(self) -> bool:
        return False
    
    # Method : Outlook Connection
    def connect(self) -> bool:
        """Connect to SharePoint - already done in __init__"""
        return self.access_token is not None

    # Method : Get all mails in Standarized Format
    def browse_files_sync(self, file_queue: Optional[Queue] = None) -> Dict:
        """Synchronous wrapper for browse_drive"""
        return self.browse_mails(file_queue)
    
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
        
    
    # Method : Finds All MailFolders Name for User
    def _find_mailfolders(self,userid:str) -> List[Dict]: 
        """
        Fetch All MailFolders Based on User ID
        """
        try:
            all_mailfolder = []
            
            url = f"{self.microsoft_graph_url}/users/{userid}/mailfolders"

            while url:
                response = self._make_request(url)
                data = response.json()
                all_mailfolder.extend(data.get('value', []))

                url = data.get('@odata.nextLink')
            
            return all_mailfolder

        except Exception as e:
            logger.error(f"Error fetching app permissions: {str(e)}", exc_info=True)
            return None
    

    # Method : Fetch All Mails of every Users in tenant 
    def _find_all_mails(self,user_id:str) -> List[Dict]:
        
        """
        GET /users/{user-id}/mailFolders/{folder-id}/messages

        All Messages from all Mailfolders of User.
        """

        try:
            all_mails = []
            # Fetch All Mails Folders(Inbox,Archived,etc)
            all_mailfolders = self._find_mailfolders(user_id)

            for folder in all_mailfolders:
                folder_id = folder.get('id')

                url = f"{self.microsoft_graph_url}/users/{user_id}/mailFolders/{folder_id}/messages"

                while url:
                    response = self._make_request(url)
                    data = response.json()
                    all_mails.extend(data.get('value'))
                    url = data.get('@odata.nextLink')

            return all_mails

        except Exception as e:
            logger.error(f"Error fetching app permissions: {str(e)}", exc_info=True)
            raise RuntimeError("Failed to fetch app permissions") from e

    # Method : Fetch all Messages which in sameconversations
    def get_all_messages_from_same_conversations(self,user_id:str,conv_id:str):
        messages_for_same_conversations = []
        all_messages = []

        if not user_id or not conv_id:
            logger.warning("User ID or Conversation ID is not provided.")   
            return messages_for_same_conversations

        try:
            user_permissions = []
            attachment_list = []

            url = (
                f"https://graph.microsoft.com/v1.0/users/{user_id}/messages?"
                f"$filter=conversationId eq '{conv_id}'&"
                "$expand=attachments&"
                "$select=id,subject,from,toRecipients,ccRecipients,sentDateTime,hasAttachments,body"
            )

            while url:
              response = self._make_request(url)
              data = response.json()
              all_messages.extend(data.get('value'))
              url = data.get('@odata.nextLink')

            

            for message in all_messages:
                # user permissions
                user_permissions.append(message.get('from').get('emailAddress').get('address'))
                user_permissions.extend([recipientEmail.get('emailAddress').get('address') for recipientEmail in message.get('toRecipients')] )
                user_permissions.extend([ccRecipient.get('emailAddress').get('address') for ccRecipient in message.get('ccRecipients')])
                user_permissions.extend([bccRecipient.get('emailAddress').get('address') for bccRecipient in message.get('bccRecipients', [])])

                # if has Attachments then add to attachment list
                if message.get("hasAttachments"):
                    for att in message.get("attachments", []):
                        attachment_list.append(att.get("id"))

                message_id = self.format_message_id(message.get('id'))
                subject = message.get('subject')
                _from = message.get('from').get('emailAddress').get('address')
                to = [recipientEmail.get('emailAddress').get('address') for recipientEmail in message.get('toRecipients')] 
                date = message.get('sentDateTime')
                attachments = [
                    {
                        "filename": att.get("name"),
                        "document_id": self.format_attachment_id(message.get('id'), i + 1),
                        "size": att.get("size"),
                        # "metadata":{
                        #     "user_permissions": list(set(user_permissions)),
                        #     "parent_message_id": message_id,
                        #     "coneversation_id": self.format_conversation_id(conv_id),
                        # }
                    }
                    for i, att in enumerate(message.get("attachments", []))
                  ]
                conversation_message_format = {
                    "message_id" : message_id,
                    "subject" : subject,
                    "from" : _from,
                    "to" : to,
                    "cc" : [ccRecipient.get('emailAddress').get('address') for ccRecipient in message.get('ccRecipients')],
                    "content" : message.get('body').get('content'),
                    "date":date,
                    "attachments" : attachments
                }

                messages_for_same_conversations.append(conversation_message_format)

            return messages_for_same_conversations,user_permissions,attachment_list

        except Exception as e:
            logger.error(f"Failed to retrieve messages for conversation {conv_id}: {str(e)}", exc_info=True)

    # Method : Used to fetch All Attachmenst in Particular Message
    def find_all_attachments(self,user_id:str,msg_id:str) -> List[Dict]:
      """
      GET /users/{user-id}/messages/{message-id}/attachments

      {
        "value": [
          {
            "@odata.type": "#microsoft.graph.fileAttachment",
            "id": "AAMkADh...",
            "name": "report.pdf",
            "contentType": "application/pdf",
            "size": 45236,
            "isInline": false,
            "contentBytes": "JVBERi0xLjMKJ..."  // Base64 encoded
          }
        ]
      }

      """
      try:
          all_attachments = []

          url = f"{self.microsoft_graph_url}/users/{user_id}/messages/{msg_id}/attachments"

          while url:
              response = self._make_request(url)
              data = response.json()
              all_attachments.extend(data.get('value'))

              url = data.get('@odata.nextLink')

          return all_attachments
      
      except Exception as e:
          logger.error(f"Error fetching app permissions: {str(e)}", exc_info=True)
          raise RuntimeError("Failed to fetch app permissions") from e
        
    # Method : Download Attachments from message
    def download_attachments(self,msg_id:str,user_id:str,attachment_id:str):
        try:
            url = f"{self.microsoft_graph_url}/users/{user_id}/messages/{msg_id}/attachments/{attachment_id}/$value"

            response = self._make_request(url)

            # return bytes of attachment
            return response.content # raw file byte
        
        except Exception as e:
            logger.error(f"Failed to download attachment for message {msg_id}: {str(e)}", exc_info=True)
            raise RuntimeError("Failed to download attachment") from e

    # Method : Format the Mail ID 
    def format_mail_id(self, mail_id: str) -> str:
        """
        Format the mail ID to a standard format.
        """
        return f"outlook-{mail_id.strip()}"
    
    # Method : Format the Conversation ID
    def format_conversation_id(self, conversation_id: str) -> str:
        """
        Format the conversation ID to a standard format.
        """
        return f"outlook-conv-{conversation_id.strip()}"

    # Method : Format the Message ID
    def format_message_id(self, message_id: str) -> str:
        """
        Format the message ID to a standard format.
        """
        return f"outlook-msg-{message_id.strip()}"
    
    # Method : Format Attachment ID
    def format_attachment_id(self,msg_id:str, attachment_id: str) -> str:
        """
        Format the attachment ID to a standard format.
        """
        return f"outlook-msg-{msg_id}-att-{attachment_id}"
    
     # Fetch all Mails for All User's and Individual
    def browse_mails(self,file_queue:Optional[Queue] = None ):
        try:
            Standarized_mails = []

            all_users = self.get_site_users()

            for user in all_users:
                 userid = user.get('id')
                 all_mails_for_user = self._find_all_mails(userid)
                 for mail in all_mails_for_user:
                     message_id = mail.get('id') 
                     subject_email = mail.get('subject','email')
                     conversation_id = mail.get('conversationId')
                     file_content_raw = mail.get('bodyPreview')
                     messages,user_permissions,attachment_list = self.get_all_messages_from_same_conversations(userid,conversation_id)
                     metadata = {
                        "conversation_id": self.format_conversation_id(conversation_id),
                        "document_type": "email_conversation",
                        "user_permissions": list(set(user_permissions)),
                        "attachment_list": attachment_list,
                        "messages": messages
                      }
                     
                     #  Attachments Standardization
                     if mail.get("hasAttachments"):
                      all_attachments = self.find_all_attachments(userid,message_id) 
                      for index,attachment in enumerate(all_attachments):
                          attachment_id = attachment.get('id')
                          file_source_path = f"{self.microsoft_graph_url}/users/{userid}/messages/{message_id}/attachments/{attachment_id}/$value"
                          file_content_raw = self.download_file_sync(file_source_path)
                          content_hash = self.download_attachments(message_id,userid,attachment_id)
                        #   file_source_path = f"{self.microsoft_graph_url}/users/{userid}/messages/{message_id}"
                          
                          metadata_attachment = {
                            #   "conversation_id"  : self.format_conversation_id(conversation_id),
                              "conversation_id" : conversation_id,
                            #   "parent_message_id"  : self.format_message_id(message_id=message_id),
                              "parent_message_id" : message_id,
                              "document_type" : "attachment",
                              "attachment_index"  : index + 1,
                              "user_permissions" : list(set(user_permissions)),
                              "attachment_list": attachment_list

                          }

                          attachment_doc = {
                            "unique_document_id" : self.format_attachment_id(msg_id=message_id,attachment_id=index + 1),
                            "filename" : attachment.get('name'),
                            "origin" : self.connector_type,
                            "file_content_raw" : file_content_raw,
                            "metadata" : metadata_attachment,
                            "file_source_path" : file_source_path,
                            "content_hash" : content_hash,
                            "storage_id" : "123"
                          }

                          Standarized_mails.append(attachment_doc)

                     mail_doc = {
                          "unique_document_id" : self.format_conversation_id(conversation_id),
                          "filename" : f"conversation_{subject_email.replace(' ', '_')}.eml",
                          "origin" : self.connector_type,
                          "file_content_raw" : file_content_raw,
                          "file_source_path" : f"{self.microsoft_graph_url}/users/{userid}/messages/{message_id}",
                          "content_hash" : "content_hash",
                          "storage_id" : "123",
                          "metadata" : metadata
                     }

                     Standarized_mails.insert(0,mail_doc)

            if file_queue is not None:
                for doc in Standarized_mails:
                    file_queue.put(doc) # Put each document into the queue

            return Standarized_mails
                                  
        except Exception as e:
          logger.error(f"Error fetching app permissions: {str(e)}", exc_info=True)
          return None
        

# Connector of Outlook App
class OutlookConnector(BaseConnector):
    connector_type: Literal['outlook'] = "outlook"
    name : str = "Outlook"

    # Authentication Parameter
    tenant_id: str = Field(..., description="Microsoft tenant ID")
    client_id: str = Field(..., description="Application client ID")
    certificate_base64: Optional[str] = Field(None, description="Base64 encoded certificate for cert auth")
    certificate_password: Optional[str] = Field(None, description="Certificate password if required")

    # Private attribute to hold the integration instance
    _integration: Optional[OutlookIntegration] = None

    # connect method
    def connect(self):
        self._integration = OutlookIntegration(
            tenant_id= self.tenant_id,
            client_id= self.client_id,
            certificate_password= self.certificate_password,
            certificate_base64= self.certificate_base64
        )

        if self._integration.access_token is not None:
            logger.info("Outlook Integration Connected Successfully!")
            return True
        else:
            logger.error("Outlook Integration failed to Connect!")
            return False
        
    
    # test the connection
    def test_connection(self):
        try:
            if self._integration is None:
                logger.error("Please Call Connect Method First!")
            if self._integration.test_connection() is not None:
                logger.info("Connection Test successfully!")
            else:
                logger.error("Test Connection not Successfully!")

        except Exception as e:
            logger.error(f"Erorr: {e}")        

    # Browse File Sync
    def browse_files_sync(self):
        try:
            if not self._integration:
                if not self.connect():
                    return {"files": [], "error": "Failed to connect"}
                
            if self._integration.browse_files_sync() is None:
                logger.error("No Files are Founds.")
            else:
                logger.info("All Browse files are found!")
                return {"files" : self._integration.browse_files_sync(), "groups" : []}
                
        except Exception as e:
            logger.error(f"Error : {e}")
            return None
        
    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        try:
            if not self._integration:
                if not self.connect():
                    return None
                
            return self._integration.download_file_sync(file_path)
        
        except Exception as e:
            logger.error(f"Error downloading file {file_path}: {str(e)}", exc_info=True)
            return None


if __name__ == "__main__":
    # Example usage
    connector = OutlookConnector(
        tenant_id="your_tenant_id",
        client_id="your_client_id",
        certificate_base64="your_base64_encoded_certificate",
        certificate_password="your_certificate_password"
    )
    
    if connector.connect():
        connector.test_connection()
        files = connector.download_file_sync("path/to/your/file")
        print(files)
    else:
        print("Failed to connect to Outlook.")