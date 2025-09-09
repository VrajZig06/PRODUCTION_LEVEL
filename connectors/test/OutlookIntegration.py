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
import jwt

# Authentication imports
import msal
from cryptography.hazmat.primitives.serialization import pkcs12
from cryptography.hazmat.primitives import serialization, hashes
from cryptography.hazmat.backends import default_backend

# Add shared_utils to Python path
import sys
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

from shared_utils.connector_models import retry_on_error
from shared_utils.logging_config import configure_logger
from shared_utils.standard_document_model import StandardizedDocument

logger = configure_logger(__name__)

class OutlookIntegration:
  def __init__(self):
      self.microsoft_graph_url = "https://graph.microsoft.com/v1.0"
      self.access_token = self._get_access_token()
      self.accessible = self._app_permission(self.access_token)
      self.user_email_map = self._build_user_email_map()
      self.connector_type = "outlook"

  def _get_access_token(self):
    return """EwBIBMl6BAAUBKgm8k1UswUNwklmy2v7U/S+1fEAASdU2/tik68kBirrsRo4PyFspcPe8PhvNUIdHkxx6tyrmCiKHZ1R/BE2kJkNdVXbcPylI0GSH5gImx91n+OQmqZzl2ParX9GOa+Q00bjYO/G94VWx1xNVHZVg32XpYqC7Bs7jGVECp2jjyJAQcqammxp2TuhCNLjIgBCnB7xgnpMQup5EbZPy0TKUeoRDkAaUvd4dsj9Q6o+q13HQjxCv1uXPH/Rv2GgcgsM/HxmdX12wHzSqa/rlB+uE5IOnlqpLEVaknKfwxEofJg2DG94DN5QsI3iiGgledv67MyC9H2jUzUbp+JTL8WIvx+AR29eCQPJtvfVhKy6GI2wSCpoPX8QZgAAEIKnj4V42V+wDJTxeKk1L/0QA9DA4IfPeAo4E78Q3JL63+pWaGDSTGmM2/GFFf8Aun2VByyWDeFXbOUy+vNK1qj1bk67aXSnvbkVlffV2PgdTzxe4vPeKRVitm2gkhjzHpK13wBvtdIV3Qpqh3LSDkceRzwv7CEuHzjJZK2Q0CraNRPDkWzCCQpQYR+Ec1PkK5wgBW3XA5RZpyf/k5nPeAlTZu6xnzR8NK8C+hMdl/8GolVKQ36oGtkIeAW+IVEz/yCZrctuPDWXPN1PHT4h6m+gfn4HdZHw8WpO7WVyNUqLToOIuJfeWOOvMlipjuPTws2jMPSTyxVlsHTdCHMXn7P8j3d37DkPgMpxiUBL4V0WzbXt8gnks+aQC/a6IGon/IsvO4iD8SDjuL5H5gSdvZbGwroDWgVLaZCKMqccU55OCspZjXXmSxnjLnIF74wDLna41+1DZ3clpCa4xKYXJZdZP5qVQ/oX9G0e6m4FlwAWAyyrWbppxAAoNlGaiHQfD/sK5Lo/DEq/RsVtTUk1qs8Kxz+53x3syPBYPasQQgbzMQzlz1uAAHiVurNE44KEqVAGjO/YPkNt95mNzxY7/PR3QI3HJaj6ePDT/xrT5LdYaR2Drmkh+swI2wMYdxrz7qPqDV3f4cP9vGE+xJ5dRnbEJVKX4+ws3mjhwC3pgloEjQtyWrhuDvbm9/cpsXZ8Fx45LqheD4AD8sH8zglRL8BW5D9QqK32+1un9PrHLRdjqosLfHGe7nHMdTV/y+owqBc+ngGveGPc1RalALndP+oflwT5RKk96d/cNfmPK/LpXR7cwYaOKsjoyP17ZE+0oeYfcgQfvaaxAhqBfMWsXiKFheGrnZ3HUMvkW11G76wyoDnm/t2nSaY8XlMnfjeCzgZ3K5Dhryw+f01ukawGA7yUUZosRXDIJkkDpnbvI7I5FfcIgsqvNApDAtzo+9PG8Y3ovjIquJCsfD67gjRu4cIs2PtYfqRSbPTTYFxCtYKvLe2H7KjM5YQI9u25lVBfMdFfpXQVEbI6tccOaMgYbhIq8wvk/xqCR6nSEVuU/b+JOOBJAw=="""
     
  def connect(self):
     if self.access_token is not None:
        return True
     else:
        return False
     
  @retry_on_error(max_retries=3, initial_delay=1)
  def _make_request(self, url: str, method: str = "GET") -> requests.Response:
        """Makes an authenticated request to SharePoint REST API."""
        headers = {
            "Authorization": f"Bearer {self.access_token}",
            "Content-Type": "application/json;odata=verbose"
        }
        
        response = requests.request(method, url, headers=headers)
        response.raise_for_status()
        return response

  def _test_connection(self) -> bool:
        """Tests the connection to SharePoint."""
        try:
            url = f"{self.microsoft_graph_url}/me"
            response = self._make_request(url)
            data = response.json()
            logger.info(f"Successfully connected to Outlook: {data['mail']}")
            return True
        except Exception as e:
            logger.error(f"Error connecting to SharePoint: {str(e)}", exc_info=True)
            return False
        
      # Method : Fetch Permission from Access Token
  def _app_permission(self, access_token) -> None:
      """
      Decode an access token (JWT) and return app-only permissions (roles) or delegated scopes.
      Returns:
          dict: {"type": "app-only"/"delegated", "permissions": [...]}
      """
      return False
            
  # Method : Fetch All Users
  def get_site_users(self) -> List[Dict]:
        try:
            all_users = []

            if self.accessible:
                url = f"{self.microsoft_graph_url}/users"   
                while url:
                    response = self._make_request(url)
                    data = response.json()
                    all_users.extend(data['value'])
                    url = data.get('@odata.nextLink')
            else:
                url = f"{self.microsoft_graph_url}/me"
                response = self._make_request(url)
                data = response.json()
                all_users.append(data)
                
            return all_users
        
        except Exception as e:
            logger.error(f"Failed to retrieve site users: {str(e)}", exc_info=True)
            return []

  # Method : Build User Email Map 
  def _build_user_email_map(self) -> Dict[str, str]:
        """
        Build a map of user display names to email addresses from Microsoft Graph users.
        output example : 
            user_email_map = {
                "John Doe": "john.doe@contoso.com",
                "Jane Smith": "jane.smith@contoso.com"
            }
        """
        user_email_map = {}
        try:
            users = self.get_site_users()
            
            for user in users:
                try:
                    user_name = user.get("displayName")
                    user_email = user.get("mail") or user.get("userPrincipalName")
                    # user_id = user.get("id")
                    
                    # Only add users with valid names and emails
                    if user_name and user_email:
                        user_email_map[user_name] = user_email

                except Exception as parse_error:
                    logger.warning(f"Skipping invalid user record: {user} - Error: {str(parse_error)}")
            
            logger.info(f"Built user email map with {len(user_email_map)} entries")
            return user_email_map
        except Exception as e:
            logger.error(f"Error building user email map: {str(e)}", exc_info=True)
            return {}

  # Method : Finds All MailFolders Name for User
  def _find_mailfolders(self,user_id:str) -> List[Dict]: 
        """
        {
          "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#users('12345678-abcd')/mailFolders",
          "@odata.nextLink": "https://graph.microsoft.com/v1.0/users/12345678-abcd/mailFolders?$skip=100",
          "value": [
            {
              "id": "AQMkADAwATMwMAItM...",
              "displayName": "Inbox",
              "childFolderCount": 2,
              "unreadItemCount": 15,
              "totalItemCount": 120
            },
            {
              "id": "AQMkADAwATMwMAItN...",
              "displayName": "Sent Items",
              "childFolderCount": 0,
              "unreadItemCount": 0,
              "totalItemCount": 50
            }
            // ... up to page limit
          ]
        }
        """
        try:
            all_mailfolder = []

            all_user = self.get_site_users()[0]
            
            url = f"{self.microsoft_graph_url}/users/{all_user.get("id")}/mailfolders"

            while url:
                response = self._make_request(url)
                data = response.json()
                all_mailfolder.extend(data.get('value', []))

                url = data.get('@odata.nextLink')
            
            return all_mailfolder

        except Exception as e:
            logger.error(f"Error fetching app permissions: {str(e)}", exc_info=True)
            raise

# Method : Finds All MailFolders for User 
  def _find_all_mails(self,userid) -> List[Dict]:
        
        """
        GET /users/{user-id}/mailFolders/{folder-id}/messages

        {
        "value": [
            {
              "id": "AAMkAGI2...",
              "subject": "Meeting Tomorrow",
              "bodyPreview": "Reminder: Meeting scheduled...",
              "receivedDateTime": "2025-09-04T08:30:00Z",
              "sentDateTime": "2025-09-04T08:29:00Z",
              "isRead": false,
              "importance": "normal",
              "conversationId": "AAQkAGI2...",
              "hasAttachments": true,
              "webLink": "https://outlook.office365.com/owa/?ItemID=..."
              "from": {
                "emailAddress": {
                  "name": "John Doe",
                  "address": "john.doe@contoso.com"
                }
              },
              "toRecipients": [
                {
                  "emailAddress": {
                    "name": "Vraj Makvana",
                    "address": "vraj@contoso.com"
                  }
                }
              ]
            }
          ]
        }

        """

        try:
            
            all_user = self.get_site_users()[0]
            user_id = all_user.get("id")

            all_mails = []
            # Fetch All Mails Folders(Inbox,Archived,etc)
            all_mailfolders = self._find_mailfolders(userid)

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
            raise
        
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

  # Method : Get All Messages from Same Conversaions
  def get_all_messages_from_same_conversations(self,user_id,conv_id) -> List[Dict]:
        """
        GET https://graph.microsoft.com/v1.0/users/{user-id}/messages?
        $filter=conversationId eq '{conversationId}'&
        $select=id,subject,from,toRecipients,ccRecipients,bccRecipients,sentDateTime,bodyPreview&
        $expand=attachments

        Output : {
            "value": [
                {
                "id": "AAMkAGIAAA...",
                "subject": "Project Update",
                "from": {
                    "emailAddress": {
                    "name": "Alice Smith",
                    "address": "alice@company.com"
                    }
                },
                "toRecipients": [
                    {
                    "emailAddress": {
                        "name": "Team",
                        "address": "team@company.com"
                    }
                    }
                ],
                "ccRecipients": [],
                "bccRecipients": [],
                "sentDateTime": "2024-01-15T10:00:00Z",
                "attachments": [
                    {
                    "id": "AAMkAGIAAA-att-1",
                    "name": "report.pdf",
                    "contentType": "application/pdf",
                    "size": 245632,
                    "isInline": false
                    },
                    {
                    "id": "AAMkAGIAAA-att-2",
                    "name": "data.xlsx",
                    "contentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    "size": 123456,
                    "isInline": false
                    }
                ]
                },
                {
                "id": "AAMkAGIAAB...",
                "subject": "Re: Project Update",
                "from": {
                    "emailAddress": {
                    "name": "Bob Johnson",
                    "address": "bob@company.com"
                    }
                },
                "toRecipients": [
                    {
                    "emailAddress": {
                        "name": "Alice Smith",
                        "address": "alice@company.com"
                    }
                    },
                    {
                    "emailAddress": {
                        "name": "Team",
                        "address": "team@company.com"
                    }
                    }
                ],
                "ccRecipients": [],
                "bccRecipients": [],
                "sentDateTime": "2024-01-15T11:00:00Z",
                "attachments": [
                    {
                    "id": "AAMkAGIAAB-att-1",
                    "name": "revised_report.pdf",
                    "contentType": "application/pdf",
                    "size": 256789,
                    "isInline": false
                    }
                ]
                }
            ]
            }

        
        """
        messages_for_same_conversations = []
        all_messages = []

        # all_user = self.get_site_users()[0]
        # user_id = all_user.get("id")
        # conv_id = 'AQQkADAwATNiZmYAZS05ZmM4LTcwOTkALTAwAi0wMAoAEABp8S9euSAkQbOVaAqwK1PY'
        subject = "Test Y"

        folders = ["inbox", "sentitems"]

        if not user_id or not conv_id:
            logger.warning("User ID or Conversation ID is not provided.")   
            return messages_for_same_conversations

        try:
            url = (
                f"https://graph.microsoft.com/v1.0/users/{user_id}/messages?"
                f" $filter=conversationId eq '{conv_id}'&"
                # f" $filter=subject eq '{subject}'&"
                "$expand=attachments&"
                "$select=id,subject,from,toRecipients,ccRecipients,sentDateTime,hasAttachments,bodyPreview"
             )

            while url:
                  response = self._make_request(url)
                  data = response.json()
                  all_messages.extend(data.get('value'))
                  url = data.get('@odata.nextLink')

            for message in all_messages:
                message_id = self.format_message_id(message.get('id'))
                subject = message.get('subject')
                _from = message.get('from').get('emailAddress').get('address')
                to = [recipientEmail.get('emailAddress').get('address') for recipientEmail in message.get('toRecipients')] 
                date = message.get('sentDateTime')
                body = message.get("bodyPreview")
                attachments = [
                    {
                        "filename": att.get("name"),
                        "document_id": self.format_attachment_id(message.get('id'), i + 1),
                        "size": att.get("size")
                    }
                    for i, att in enumerate(message.get("attachments", []))
                  ]
                body = message.get('body')
                conversation_message_format = {
                    "message_id" : message_id,
                    "subject" : subject,
                    "from" : _from,
                    "to" : to,
                    "date":date,
                    "attachments" : attachments
                }

                messages_for_same_conversations.append(conversation_message_format)

            return messages_for_same_conversations

        except Exception as e:
            logger.error(f"Failed to retrieve messages for conversation {conv_id}: {str(e)}", exc_info=True)

# Used to fetch All Attachmenst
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
          raise
        
    # Method : Download Attachments from message
  def download_attachments(self,msg_id:str,user_id:str,attachment_id:str):
        try:
            url = f"{self.microsoft_graph_url}/users/{user_id}/messages/{msg_id}/attachments/{attachment_id}/$value"

            response = self._make_request(url)

            # return bytes of attachment
            return base64.b64encode(response.content).decode("utf-8") # raw file byte
        
        except Exception as e:
            logger.error(f"Failed to download attachment for message {msg_id}: {str(e)}", exc_info=True)
            raise

  def browse_mails_sync(self,file_queue : Optional[Queue]) -> List[StandardizedDocument]:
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
                     messages = self.get_all_messages_from_same_conversations(userid,conversation_id)
                     metadata = {
                        "conversation_id": self.format_conversation_id(conversation_id),
                        "document_type": "email_conversation",
                        "messages": messages
                      }
                     
                     #  Attachments Standardization
                     if mail.get("hasAttachments"):
                      all_attachments = self.find_all_attachments(userid,message_id) 
                      for index,attachment in enumerate(all_attachments):
                          attachment_id = attachment.get('id')
                          file_content_raw = self.download_attachments(message_id,userid,attachment_id)
                          
                          
                          metadata_attachment = {
                              "conversation_id"  : self.format_conversation_id(conversation_id),
                              "parent_message_id"  : self.format_message_id(message_id=message_id),
                              "document_type" : "attachment",
                              "attachment_index"  : index + 1
                          }

                          attachment_doc = StandardizedDocument(
                            unique_document_id = self.format_attachment_id(msg_id=message_id,attachment_id=index + 1),
                            filename = attachment.get('name'),
                            origin = self.connector_type,
                            file_content_raw = "file_content_raw",
                            metadata = metadata_attachment,
                            file_source_path="NOn",
                            storage_id="123",
                            content_hash=file_content_raw,
                            # user_permissions=all_users,
                            # role_permissions=[]
                          )

                          Standarized_mails.append(attachment_doc)
                    
                     mail_doc = StandardizedDocument(
                          unique_document_id=self.format_conversation_id(conversation_id),
                          filename=f"conversation_{subject_email}.eml",
                          origin=self.connector_type,
                          file_content_raw=file_content_raw,
                          file_source_path="NOn",
                          storage_id="123",
                          content_hash="123",
                          metadata=metadata,
                        #   user_permissions=all_users,
                        #   role_permissions=[]
                     )

                     Standarized_mails.insert(0,mail_doc)

            if file_queue is not None:
                for doc in Standarized_mails:
                    file_queue.put(doc) # Put each document into the queue

            return Standarized_mails
                                  
        except Exception as e:
          logger.error(f"Error fetching app permissions: {str(e)}", exc_info=True)
          raise


  def supports_groups(self) -> bool:
        """SharePoint supports fetching groups"""
        return False

