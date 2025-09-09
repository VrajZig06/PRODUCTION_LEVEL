# Add shared_utils to Python path
import os
import sys
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '../..')))

from typing import Literal,Optional

from connectors.test.OutlookIntegration import OutlookIntegration
from shared_utils.connector_models import BaseConnector

class OutlookConnector(BaseConnector):
  connector_type: Literal["outlook"] = "outlook"
  name : str = "Outlook Connector"
  _integration : Optional[OutlookIntegration] = None

  def connect(self):
    self._integration = OutlookIntegration()
    return self._integration.connect()
  
  def test_connection(self):
    if self._integration._test_connection():
      print("Test Connection Successfully")
    else:
      print("Access Token Expire!")

  def hasPermission(self):
    return self._integration.accessible
  
  def get_site_users(self):
    print(self._integration.get_site_users())

  
  def browse_mails(self):
    return self._integration.browse_mails_sync(file_queue=None)
  

  
  
  
if __name__ == "__main__":
  print("Welcome,Vraj...")
  connector = OutlookConnector()

  # Connect Connector
  connector.connect()

  # Test Connection Method
  connector.test_connection()

  # Has Permission
  print("Has App Permission : ",connector.hasPermission())

  # Get Site users
  print("Get All Sites Users : ",connector.get_site_users())

  # User Email Map
  print("User Email Map : ",connector._integration.user_email_map)

  # Mail Folders
  # print("All Mail Folders : ",connector._integration._find_mailfolders())

  # Find All Mails
  # print("All Mails : ",connector._integration._find_all_mails())


# Get all Messages from Same Conversation
  # print(connector._integration.get_all_messages_from_same_conversations())

  # Browse Mails
  print("Browse Mails : ",connector.browse_mails())
  