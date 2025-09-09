"""
Connector models for different data sources.
These objects encapsulate connection parameters and metadata for various connectors.
"""
import os
import asyncio
import logging
import base64
import time
import requests
from queue import Queue
from functools import wraps
from urllib.parse import quote, urljoin
from typing import Dict, Any, Optional, List, Union, Literal
from pydantic import BaseModel, Field, PrivateAttr, field_validator
from datetime import datetime
from enum import Enum

# Authentication imports for SharePoint
try:
    import msal
    from cryptography.hazmat.primitives.serialization import pkcs12
    from cryptography.hazmat.primitives import serialization, hashes
    from cryptography.hazmat.backends import default_backend
    SHAREPOINT_DEPS_AVAILABLE = True
    
    # Import the centralized SharePoint utility - try both import paths
    SharePointFileIntegration = None
    try:
        # Try Docker container path first (SharePointSyncUtils.py is at /app level)
        import sys
        import os
        app_root_path = os.path.abspath(os.path.join(os.path.dirname(__file__), '..'))
        if app_root_path not in sys.path:
            sys.path.insert(0, app_root_path)
        from connectors.sharepoint import SharePointFileIntegration
        logging.info("Successfully imported SharePointFileIntegration from app root path")
    except ImportError:
        try:
            # Try direct import (if SharePointSyncUtils is in same directory)
            from connectors.sharepoint import SharePointFileIntegration
            logging.info("Successfully imported SharePointFileIntegration from direct path")
        except ImportError:
            try:
                # Fall back to main app path
                from connectors.sharepoint import SharePointFileIntegration
                logging.info("Successfully imported SharePointFileIntegration from main app path")
            except ImportError:
                logging.warning("SharePointFileIntegration class not found in any path, but dependencies are available")
                # Don't set SHAREPOINT_DEPS_AVAILABLE = False here since msal/cryptography are available
            
except ImportError as e:
    SHAREPOINT_DEPS_AVAILABLE = False
    SharePointFileIntegration = None
    # Log the specific import error for debugging
    logging.warning(f"SharePoint dependencies not available: {e}")

from .logging_config import configure_logger

logger = configure_logger(__name__)

def retry_on_error(max_retries=3, initial_delay=1):
    """Decorator for retrying operations that might fail due to network issues."""
    def decorator(func):
        # @wraps function is used to preserve metadata.
        @wraps(func)
        def wrapper(*args, **kwargs):
            delay = initial_delay
            last_exception = None
            
            for attempt in range(max_retries):
                try:
                    if attempt > 0:
                        logger.info(f"Retry attempt {attempt + 1} after {delay} seconds...")
                        time.sleep(delay)
                    return func(*args, **kwargs)
                except Exception as e:
                    last_exception = e
                    logger.error(f"Request failed: {str(e)}")
                    delay *= 2  # Exponential backoff
                    continue
            
            logger.error(f"Failed after {max_retries} attempts")
            raise last_exception
        return wrapper
    return decorator

class BaseConnector(BaseModel):
    """Base connector configuration"""
    connector_type: str  # Will be overridden as Literal in subclasses
    name: str = Field(..., description="Human-readable name for this connector")
    description: Optional[str] = Field(None, description="Description of this connector")
    created_at: datetime = Field(default_factory=datetime.now)
    updated_at: datetime = Field(default_factory=datetime.now)
    is_active: bool = Field(default=True, description="Whether this connector is active")
    
    # Runtime state (not persisted) - using PrivateAttr for Pydantic V2
    _access_token: Optional[str] = PrivateAttr(default=None)
    _user_email_map: Dict[str, str] = PrivateAttr(default_factory=dict)
    _role_id_cache: Dict[str, int] = PrivateAttr(default_factory=dict)
    
    # not accepting any other data 
    model_config = {
        "extra": "forbid"  # Replaces underscore_attrs_are_private in V2
    }
    
    def connect(self) -> bool:
        """Connect to the data source. Override in subclasses."""
        raise NotImplementedError("Subclasses must implement connect()")
    
    def test_connection(self) -> bool:
        """Test connection to the data source. Override in subclasses."""
        raise NotImplementedError("Subclasses must implement test_connection()")
    
    def browse_files_sync(self, file_queue: Optional[Queue] = None) -> Dict[str, Any]:
        """Browse files in the data source synchronously. Override in subclasses."""
        raise NotImplementedError("Subclasses must implement browse_files_sync()")
    
    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        """Download file content synchronously. Override in subclasses."""
        raise NotImplementedError("Subclasses must implement download_file_sync()")
    
    async def browse_files(self, file_queue: Optional[Queue] = None) -> Dict[str, Any]:
        """Browse files in the data source. Override in subclasses."""
        raise NotImplementedError("Subclasses must implement browse_files()")
    
    async def download_file(self, file_path: str) -> Optional[bytes]:
        """Download file content. Override in subclasses."""
        raise NotImplementedError("Subclasses must implement download_file()")

class SharePointConnector(BaseConnector):
    """SharePoint connector configuration that delegates logic to SharePointFileIntegration."""
    connector_type: Literal["sharepoint"] = "sharepoint"
    
    # Authentication parameters
    tenant_id: str = Field(..., description="Microsoft tenant ID")
    client_id: str = Field(..., description="Application client ID")
    certificate_base64: Optional[str] = Field(None, description="Base64 encoded certificate for cert auth")
    certificate_password: Optional[str] = Field(None, description="Certificate password if required")
    client_secret: Optional[str] = Field(None, description="Client secret for secret auth")
    
    # Connection parameters
    site_url: str = Field(..., description="SharePoint site URL")
    folder_path: str = Field(default="Documents", description="Folder path to sync from")
    
    # Sync configuration
    sync_interval_seconds: int = Field(default=3600, description="Sync interval in seconds")
    include_permissions: bool = Field(default=True, description="Whether to sync file permissions")
    file_extensions: List[str] = Field(default=['.pdf', '.docx', '.pptx', '.txt'], description="File extensions to sync")
    
    # Private attribute to hold the integration instance
    _integration_instance: Optional[SharePointFileIntegration] = PrivateAttr(default=None)

    model_config = {
        "json_encoders": {
            datetime: lambda v: v.isoformat()
        }
    }
    
    def connect(self) -> bool:
        """Connect and authenticate by creating an instance of SharePointFileIntegration."""
        if not SHAREPOINT_DEPS_AVAILABLE:
            logger.error("SharePoint dependencies not available. Install 'msal' and 'cryptography'.")
            return False
        
        try:
            # Instantiate the integration utility with the connector's own data
            self._integration_instance = SharePointFileIntegration(
                site_url=self.site_url,
                folder_path=self.folder_path,
                tenant_id=self.tenant_id,
                client_id=self.client_id,
                certificate_base64=self.certificate_base64,
                certificate_password=self.certificate_password
            )
            logger.info(f"Successfully connected to SharePoint connector: {self.name}")
            return True
        except Exception as e:
            logger.error(f"Failed to connect to SharePoint: {e}", exc_info=True)
            return False
    
    def test_connection(self) -> bool:
        """Test connection via the integration instance."""
        if not self._integration_instance:
            if not self.connect():
                return False
        try:
            self._integration_instance._test_connection()
            return True
        except Exception as e:
            logger.error(f"SharePoint connection test failed: {e}", exc_info=True)
            return False

    def browse_files_sync(self, file_queue: Optional[Queue] = None) -> Dict[str, Any]:
        """Browse files by delegating to the integration instance synchronously."""
        if not self._integration_instance:
            raise ConnectionError("Not connected. Call connect() first.")
        return self._integration_instance.browse_drive(file_queue)
    
    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        """Download file content by delegating to the integration instance synchronously."""
        if not self._integration_instance:
            raise ConnectionError("Not connected. Call connect() first.")
        return self._integration_instance.download_file(file_path)

    async def browse_files(self, file_queue: Optional[Queue] = None) -> Dict[str, Any]:
        """Browse files by delegating to the integration instance."""
        if not self._integration_instance:
            raise ConnectionError("Not connected. Call connect() first.")
        return await self._integration_instance.browse_drive_async(file_queue)
    
    async def download_file(self, file_path: str) -> Optional[bytes]:
        """Download file content by delegating to the integration instance."""
        if not self._integration_instance:
            raise ConnectionError("Not connected. Call connect() first.")
        return await self._integration_instance.download_file_async(file_path)

class OneDriveConnector(BaseConnector):
    """OneDrive for Business connector configuration"""
    connector_type: Literal["onedrive"] = "onedrive"
    
    # Authentication parameters
    tenant_id: str = Field(..., description="Microsoft tenant ID")
    client_id: str = Field(..., description="Application client ID")
    client_secret: str = Field(..., description="Client secret")
    
    # Connection parameters
    drive_id: Optional[str] = Field(None, description="Specific drive ID, if not using default")
    folder_path: str = Field(default="Documents", description="Folder path to sync from")
    
    # Sync configuration
    sync_interval_seconds: int = Field(default=3600, description="Sync interval in seconds")
    file_extensions: List[str] = Field(default=['.pdf', '.docx', '.pptx', '.txt'], description="File extensions to sync")
    
    def connect(self) -> bool:
        """Connect to OneDrive - to be implemented"""
        logger.warning("OneDrive connector not yet implemented")
        return False
    
    def test_connection(self) -> bool:
        """Test OneDrive connection - to be implemented"""
        return False
    
    def browse_files_sync(self, file_queue: Optional[Queue] = None) -> Dict[str, Any]:
        """Browse OneDrive files synchronously - to be implemented"""
        return {'files': [], 'groups': [], 'error': 'OneDrive connector not yet implemented'}
    
    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        """Download OneDrive file synchronously - to be implemented"""
        return None
    
    async def browse_files(self, file_queue: Optional[Queue] = None) -> Dict[str, Any]:
        """Browse OneDrive files - to be implemented"""
        return {'files': [], 'groups': [], 'error': 'OneDrive connector not yet implemented'}
    
    async def download_file(self, file_path: str) -> Optional[bytes]:
        """Download OneDrive file - to be implemented"""
        return None

class GoogleDriveConnector(BaseConnector):
    """Google Drive connector configuration"""
    connector_type: Literal["googledrive"] = "googledrive"
    
    # Authentication parameters
    service_account_key: str = Field(..., description="Base64 encoded service account key JSON")
    
    # Connection parameters
    folder_id: Optional[str] = Field(None, description="Specific folder ID to sync from")
    folder_path: str = Field(default="", description="Folder path to sync from")
    
    # Sync configuration
    sync_interval_seconds: int = Field(default=3600, description="Sync interval in seconds")
    file_extensions: List[str] = Field(default=['.pdf', '.docx', '.pptx', '.txt'], description="File extensions to sync")
    
    def connect(self) -> bool:
        """Connect to Google Drive - to be implemented"""
        logger.warning("Google Drive connector not yet implemented")
        return False
    
    def test_connection(self) -> bool:
        """Test Google Drive connection - to be implemented"""
        return False
    
    def browse_files_sync(self, file_queue: Optional[Queue] = None) -> Dict[str, Any]:
        """Browse Google Drive files synchronously - to be implemented"""
        return {'files': [], 'groups': [], 'error': 'Google Drive connector not yet implemented'}
    
    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        """Download Google Drive file synchronously - to be implemented"""
        return None
    
    async def browse_files(self, file_queue: Optional[Queue] = None) -> Dict[str, Any]:
        """Browse Google Drive files - to be implemented"""
        return {'files': [], 'groups': [], 'error': 'Google Drive connector not yet implemented'}
    
    async def download_file(self, file_path: str) -> Optional[bytes]:
        """Download Google Drive file - to be implemented"""
        return None

class DropboxConnector(BaseConnector):
    """Dropbox Business connector configuration"""
    connector_type: Literal["dropbox"] = "dropbox"
    
    # Authentication parameters
    access_token: str = Field(..., description="Dropbox access token")
    
    # Connection parameters
    folder_path: str = Field(default="/", description="Folder path to sync from")
    
    # Sync configuration
    sync_interval_seconds: int = Field(default=3600, description="Sync interval in seconds")
    file_extensions: List[str] = Field(default=['.pdf', '.docx', '.pptx', '.txt'], description="File extensions to sync")
    
    def connect(self) -> bool:
        """Connect to Dropbox - to be implemented"""
        logger.warning("Dropbox connector not yet implemented")
        return False
    
    def test_connection(self) -> bool:
        """Test Dropbox connection - to be implemented"""
        return False
    
    def browse_files_sync(self, file_queue: Optional[Queue] = None) -> Dict[str, Any]:
        """Browse Dropbox files synchronously - to be implemented"""
        return {'files': [], 'groups': [], 'error': 'Dropbox connector not yet implemented'}
    
    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        """Download Dropbox file synchronously - to be implemented"""
        return None
    
    async def browse_files(self, file_queue: Optional[Queue] = None) -> Dict[str, Any]:
        """Browse Dropbox files - to be implemented"""
        return {'files': [], 'groups': [], 'error': 'Dropbox connector not yet implemented'}
    
    async def download_file(self, file_path: str) -> Optional[bytes]:
        """Download Dropbox file - to be implemented"""
        return None

class LocalConnector(BaseConnector):
    """Local file system connector configuration"""
    connector_type: Literal["local"] = "local"
    
    # Connection parameters
    local_path: str = Field(..., description="Local directory path to sync from")
    
    # Sync configuration
    sync_interval_seconds: int = Field(default=300, description="Sync interval in seconds")
    file_extensions: List[str] = Field(default=['.pdf', '.docx', '.pptx', '.txt'], description="File extensions to sync")
    recursive: bool = Field(default=True, description="Whether to sync subdirectories recursively")
    
    def connect(self) -> bool:
        """Connect to local file system"""
        try:
            if not os.path.exists(self.local_path):
                logger.error(f"Local path does not exist: {self.local_path}")
                return False
            
            if not os.path.isdir(self.local_path):
                logger.error(f"Local path is not a directory: {self.local_path}")
                return False
            
            logger.info(f"Successfully connected to local path: {self.local_path}")
            return True
            
        except Exception as e:
            logger.error(f"Failed to connect to local path: {e}")
            return False
    
    def test_connection(self) -> bool:
        """Test local file system connection"""
        return self.connect()
    
    def browse_files_sync(self, file_queue: Optional[Queue] = None) -> Dict[str, Any]:
        """Browse local files synchronously"""
        return self._browse_local_files(file_queue)
    
    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        """Download local file content synchronously"""
        return self._download_local_file(file_path)
    
    async def browse_files(self, file_queue: Optional[Queue] = None) -> Dict[str, Any]:
        """Browse local files"""
        return await asyncio.to_thread(self._browse_local_files, file_queue)
    
    def _browse_local_files(self, file_queue: Optional[Queue] = None) -> Dict[str, Any]:
        """Browse local files synchronously"""
        try:
            files = []
            
            if self.recursive:
                # Walk through all subdirectories
                for root, dirs, filenames in os.walk(self.local_path):
                    for filename in filenames:
                        file_path = os.path.join(root, filename)
                        self._process_local_file(file_path, files, file_queue)
            else:
                # Only process files in the root directory
                for filename in os.listdir(self.local_path):
                    file_path = os.path.join(self.local_path, filename)
                    if os.path.isfile(file_path):
                        self._process_local_file(file_path, files, file_queue)
            
            return {
                'files': files,
                'groups': [],  # No groups for local files
                'total_files': len(files),
                'connector_name': self.name,
                'folder_path': self.local_path
            }
            
        except Exception as e:
            logger.error(f"Error browsing local files: {e}", exc_info=True)
            return {'files': [], 'groups': [], 'error': str(e)}
    
    def _process_local_file(self, file_path: str, files: List[Dict], file_queue: Optional[Queue]):
        """Process a single local file"""
        try:
            filename = os.path.basename(file_path)
            
            # Check file extension filter
            if self.file_extensions:
                file_ext = os.path.splitext(filename)[1].lower()
                if file_ext not in self.file_extensions:
                    return
            
            # Get file stats
            stat = os.stat(file_path)
            
            file_info = {
                'name': filename,
                'path': file_path,
                'url': f"file://{file_path}",
                'size': stat.st_size,
                'modified': datetime.fromtimestamp(stat.st_mtime).isoformat(),
                'user_permissions': [],  # No user permissions for local files
                'role_permissions': []   # No role permissions for local files
            }
            
            files.append(file_info)
            
            if file_queue:
                file_queue.put(file_info)
                
        except Exception as e:
            logger.error(f"Error processing local file {file_path}: {e}")
    
    async def download_file(self, file_path: str) -> Optional[bytes]:
        """Download local file content"""
        return await asyncio.to_thread(self._download_local_file, file_path)
    
    def _download_local_file(self, file_path: str) -> Optional[bytes]:
        """Download local file synchronously"""
        try:
            with open(file_path, 'rb') as f:
                return f.read()
        except Exception as e:
            logger.error(f"Failed to read local file {file_path}: {e}")
            return None

class IntakeRequest(BaseModel):
    """Request message for file intake service"""
    connector: Union[SharePointConnector, OneDriveConnector, GoogleDriveConnector, DropboxConnector, LocalConnector] = Field(..., discriminator='connector_type')
    request_id: str = Field(..., description="Unique request ID for tracking")
    user_id: Optional[str] = Field(None, description="User ID who initiated the request")
    force_resync: bool = Field(default=False, description="Whether to force resync of all files")
    model_config = {
        "use_enum_values": True  # Allow discriminated union based on connector_type
    } 