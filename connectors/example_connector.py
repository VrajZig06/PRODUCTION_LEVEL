"""
Example Connector Template
==========================

This is a template for creating new connectors. 
Copy this file and implement the required methods for your data source.

Key Requirements:
1. Implement all methods marked with NotImplementedError
2. Return StandardizedDocument objects with proper permissions
3. Support group fetching if your data source has groups/roles

Input: Connection parameters (API keys, URLs, etc.)
Output: StandardizedDocuments with content and permissions
"""

from typing import Dict, List, Optional, Any, Literal
from queue import Queue
from pydantic import Field
import logging
import os
import sys

# Add shared_utils to path
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

from shared_utils.connector_models import BaseConnector

# Configure logging
logger = logging.getLogger(__name__)


class ExampleConnector(BaseConnector):
    """
    Example connector template for new data sources.
    
    Replace 'example' with your connector name (e.g., 'box', 'gitlab', 's3')
    """
    
    # REQUIRED: Set your connector type (must be unique)
    connector_type: Literal["example"] = "example"
    
    # REQUIRED: Define your connection parameters
    # These are the fields users will need to provide to connect to your data source
    api_key: str = Field(..., description="API key for authentication")
    api_url: str = Field(..., description="API endpoint URL")
    workspace_id: Optional[str] = Field(None, description="Optional workspace/tenant ID")
    
    # Optional: Add any configuration parameters
    max_file_size: int = Field(default=100_000_000, description="Maximum file size to process (bytes)")
    file_extensions: List[str] = Field(
        default=['.pdf', '.docx', '.txt', '.pptx'],
        description="File extensions to process"
    )
    
    # Private attributes (not exposed to users)
    _client: Optional[Any] = None  # Your API client instance
    _authenticated: bool = False
    
    def connect(self) -> bool:
        """
        Establish connection to the data source.
        
        This method should:
        1. Authenticate with the service
        2. Verify credentials are valid
        3. Store any session tokens or client objects
        
        Returns:
            bool: True if connection successful, False otherwise
        """
        try:
            # Example implementation:
            # self._client = YourAPIClient(
            #     api_key=self.api_key,
            #     api_url=self.api_url
            # )
            # self._authenticated = self._client.authenticate()
            # return self._authenticated
            
            # For template, just return True
            logger.info(f"Connecting to {self.connector_type} at {self.api_url}")
            self._authenticated = True
            return True
            
        except Exception as e:
            logger.error(f"Failed to connect to {self.connector_type}: {e}")
            return False
    
    def test_connection(self) -> bool:
        """
        Test if the connection is working.
        
        This should make a simple API call to verify connectivity.
        """
        if not self._authenticated:
            return self.connect()
        
        try:
            # Example: Make a simple API call
            # response = self._client.get_user_info()
            # return response is not None
            
            return self._authenticated
            
        except Exception as e:
            logger.error(f"Connection test failed: {e}")
            return False
    
    def supports_groups(self) -> bool:
        """
        Indicate if this connector can fetch groups/roles from the source.
        
        Returns:
            bool: True if the data source has groups/roles that can be fetched
        """
        # Set to True if your data source has groups, teams, or roles
        # that can be enumerated (e.g., Active Directory groups, Slack teams)
        return False
    
    def get_groups(self) -> List[str]:
        """
        Fetch all groups/roles from the data source.
        
        Only implement if supports_groups() returns True.
        
        Returns:
            List[str]: List of group/role names
        """
        if not self.supports_groups():
            return []
        
        try:
            groups = []
            
            # Example implementation:
            # response = self._client.list_groups()
            # for group in response:
            #     groups.append(group['name'])
            
            logger.info(f"Found {len(groups)} groups in {self.connector_type}")
            return groups
            
        except Exception as e:
            logger.error(f"Failed to fetch groups: {e}")
            return []
    
    def browse_files_sync(self, file_queue: Optional[Queue] = None) -> Dict[str, Any]:
        """
        Browse and list all files in the data source.
        
        This method should:
        1. List all accessible files
        2. Extract permissions for each file
        3. Return file metadata without downloading content
        
        Args:
            file_queue: Optional queue to put files in as they're discovered
        
        Returns:
            Dict with:
            - 'files': List of file info dictionaries
            - 'error': Error message if something went wrong (optional)
        """
        if not self._authenticated:
            if not self.connect():
                return {"files": [], "error": "Failed to connect"}
        
        try:
            files = []
            
            # Example implementation:
            # for file in self._client.list_files(workspace_id=self.workspace_id):
            #     # Check file extension filter
            #     if self.file_extensions:
            #         ext = os.path.splitext(file['name'])[1].lower()
            #         if ext not in self.file_extensions:
            #             continue
            #     
            #     # Extract permissions
            #     user_permissions = []
            #     role_permissions = []
            #     
            #     # Get users with access (email addresses)
            #     for user in file.get('shared_with_users', []):
            #         user_permissions.append(user['email'])
            #     
            #     # Get groups with access (group names)
            #     for group in file.get('shared_with_groups', []):
            #         role_permissions.append(group['name'])
            #     
            #     file_info = {
            #         'name': file['name'],
            #         'path': file['path'],
            #         'id': file['id'],  # Unique ID from source system
            #         'size': file.get('size', 0),
            #         'modified': file.get('modified_time'),
            #         'user_permissions': user_permissions,
            #         'role_permissions': role_permissions,
            #         # Any additional metadata
            #         'metadata': {
            #             'created_by': file.get('created_by'),
            #             'version': file.get('version')
            #         }
            #     }
            #     
            #     files.append(file_info)
            #     
            #     if file_queue:
            #         file_queue.put(file_info)
            
            # Template implementation - return empty list
            logger.info(f"Found {len(files)} files in {self.connector_type}")
            
            return {
                'files': files,
                'total_files': len(files),
                'connector_name': self.name,
                'connector_type': self.connector_type
            }
            
        except Exception as e:
            logger.error(f"Error browsing files: {e}", exc_info=True)
            return {'files': [], 'error': str(e)}
    
    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        """
        Download the content of a specific file.
        
        Args:
            file_path: Path or ID of the file to download
        
        Returns:
            bytes: File content as bytes, or None if download failed
        """
        if not self._authenticated:
            if not self.connect():
                return None
        
        try:
            # Example implementation:
            # response = self._client.download_file(file_path)
            # if response:
            #     return response.content
            # return None
            
            # Template implementation - return empty bytes
            logger.warning(f"download_file_sync not implemented for {self.connector_type}")
            return b"Example file content"
            
        except Exception as e:
            logger.error(f"Failed to download file {file_path}: {e}")
            return None
    
    # Optional: Async versions (can just wrap sync versions)
    async def browse_files(self, file_queue: Optional[Queue] = None) -> Dict[str, Any]:
        """Async version of browse_files_sync"""
        import asyncio
        return await asyncio.to_thread(self.browse_files_sync, file_queue)
    
    async def download_file(self, file_path: str) -> Optional[bytes]:
        """Async version of download_file_sync"""
        import asyncio
        return await asyncio.to_thread(self.download_file_sync, file_path)


# Example usage and testing
if __name__ == "__main__":
    # This allows testing the connector standalone
    connector = ExampleConnector(
        name="Test Example Connector",
        api_key="test-key",
        api_url="https://api.example.com"
    )
    
    # Test connection
    if connector.connect():
        print("✓ Connected successfully")
        
        # Test browsing files
        result = connector.browse_files_sync()
        print(f"Found {len(result['files'])} files")
        
        # Test group support
        if connector.supports_groups():
            groups = connector.get_groups()
            print(f"Found {len(groups)} groups")
    else:
        print("✗ Failed to connect")