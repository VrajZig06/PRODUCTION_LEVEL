"""
Local File System Connector
===========================

Simple connector for testing with local files.
No authentication required, no groups support.
"""

from typing import Dict, List, Optional, Any, Literal
from queue import Queue
from pydantic import Field
import logging
import os
import sys
from datetime import datetime

# Add shared_utils to path
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

from shared_utils.connector_models import BaseConnector

logger = logging.getLogger(__name__)


class LocalConnector(BaseConnector):
    """Local file system connector for testing"""
    
    connector_type: Literal["local"] = "local"
    
    # Connection parameters
    local_path: str = Field(..., description="Local directory path to scan")
    
    # Sync configuration
    file_extensions: List[str] = Field(
        default=['.pdf', '.docx', '.txt', '.json', '.md'],
        description="File extensions to process"
    )
    recursive: bool = Field(default=True, description="Scan subdirectories recursively")
    
    def connect(self) -> bool:
        """Verify local path exists and is accessible"""
        try:
            if not os.path.exists(self.local_path):
                logger.error(f"Local path does not exist: {self.local_path}")
                return False
            
            if not os.path.isdir(self.local_path):
                logger.error(f"Local path is not a directory: {self.local_path}")
                return False
            
            if not os.access(self.local_path, os.R_OK):
                logger.error(f"No read access to local path: {self.local_path}")
                return False
            
            logger.info(f"Connected to local path: {self.local_path}")
            return True
            
        except Exception as e:
            logger.error(f"Failed to connect to local path: {e}")
            return False
    
    def test_connection(self) -> bool:
        """Test local file system access"""
        return self.connect()
    
    def supports_groups(self) -> bool:
        """Local files don't have groups"""
        return False
    
    def browse_files_sync(self, file_queue: Optional[Queue] = None) -> Dict[str, Any]:
        """Browse local files"""
        if not self.connect():
            return {"files": [], "error": "Cannot access local path"}
        
        try:
            files = []
            total_size = 0
            
            if self.recursive:
                # Walk through all subdirectories
                for root, dirs, filenames in os.walk(self.local_path):
                    # Skip hidden directories
                    dirs[:] = [d for d in dirs if not d.startswith('.')]
                    
                    for filename in filenames:
                        file_path = os.path.join(root, filename)
                        file_info = self._process_file(file_path)
                        if file_info:
                            files.append(file_info)
                            total_size += file_info.get('size', 0)
                            if file_queue:
                                file_queue.put(file_info)
            else:
                # Only process files in root directory
                for filename in os.listdir(self.local_path):
                    file_path = os.path.join(self.local_path, filename)
                    if os.path.isfile(file_path):
                        file_info = self._process_file(file_path)
                        if file_info:
                            files.append(file_info)
                            total_size += file_info.get('size', 0)
                            if file_queue:
                                file_queue.put(file_info)
            
            logger.info(f"Found {len(files)} files, total size: {total_size:,} bytes")
            
            return {
                'files': files,
                'total_files': len(files),
                'total_size': total_size,
                'connector_name': self.name,
                'connector_type': self.connector_type,
                'folder_path': self.local_path
            }
            
        except Exception as e:
            logger.error(f"Error browsing local files: {e}", exc_info=True)
            return {'files': [], 'error': str(e)}
    
    def _process_file(self, file_path: str) -> Optional[Dict[str, Any]]:
        """Process a single file and return its info"""
        try:
            filename = os.path.basename(file_path)
            
            # Skip hidden files
            if filename.startswith('.'):
                return None
            
            # Check file extension filter
            if self.file_extensions:
                file_ext = os.path.splitext(filename)[1].lower()
                if file_ext not in self.file_extensions:
                    return None
            
            # Get file stats
            stat = os.stat(file_path)
            
            # Create relative path from base directory
            rel_path = os.path.relpath(file_path, self.local_path)
            
            file_info = {
                'name': filename,
                'path': file_path,
                'relative_path': rel_path,
                'id': rel_path,  # Use relative path as ID
                'size': stat.st_size,
                'modified': datetime.fromtimestamp(stat.st_mtime).isoformat(),
                'created': datetime.fromtimestamp(stat.st_ctime).isoformat(),
                'user_permissions': [],  # No user permissions for local files
                'role_permissions': [],   # No role permissions for local files
                'metadata': {
                    'extension': os.path.splitext(filename)[1],
                    'is_readonly': not os.access(file_path, os.W_OK)
                }
            }
            
            return file_info
            
        except Exception as e:
            logger.warning(f"Error processing file {file_path}: {e}")
            return None
    
    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        """Read local file content"""
        try:
            # Handle both absolute and relative paths
            if not os.path.isabs(file_path):
                file_path = os.path.join(self.local_path, file_path)
            
            with open(file_path, 'rb') as f:
                content = f.read()
                logger.debug(f"Read {len(content)} bytes from {file_path}")
                return content
                
        except Exception as e:
            logger.error(f"Failed to read file {file_path}: {e}")
            return None
    
    # Async wrappers
    async def browse_files(self, file_queue: Optional[Queue] = None) -> Dict[str, Any]:
        """Async version of browse_files_sync"""
        import asyncio
        return await asyncio.to_thread(self.browse_files_sync, file_queue)
    
    async def download_file(self, file_path: str) -> Optional[bytes]:
        """Async version of download_file_sync"""
        import asyncio
        return await asyncio.to_thread(self.download_file_sync, file_path)


# Standalone testing
if __name__ == "__main__":
    import json
    
    # Test with current directory
    connector = LocalConnector(
        name="Test Local Connector",
        local_path=".",
        file_extensions=['.py', '.md', '.txt'],
        recursive=False
    )
    
    if connector.connect():
        print("✓ Connected to local path")
        
        result = connector.browse_files_sync()
        print(f"\nFound {result['total_files']} files:")
        
        for file in result['files'][:5]:  # Show first 5 files
            print(f"  - {file['name']} ({file['size']:,} bytes)")
        
        if result['files']:
            # Test downloading first file
            first_file = result['files'][0]
            content = connector.download_file_sync(first_file['path'])
            if content:
                print(f"\n✓ Successfully read {first_file['name']} ({len(content)} bytes)")
    else:
        print("✗ Failed to connect to local path")