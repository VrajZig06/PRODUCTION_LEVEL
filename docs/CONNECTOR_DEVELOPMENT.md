# Connector Development Guide

This guide explains how to create new connectors for the File Intake Framework.

## Quick Template

Here's the minimal connector you can start with:

```python
from typing import Dict, Optional, List, Literal
from pydantic import Field
from shared_utils.connector_models import BaseConnector
from shared_utils.logging_config import configure_logger

logger = configure_logger(__name__)

class MyConnector(BaseConnector):
    """My custom connector"""
    connector_type: Literal["myservice"] = "myservice"
    
    # Add your configuration fields
    api_key: str = Field(..., description="API key for authentication")
    folder_path: str = Field(default="/", description="Root folder")
    
    def connect(self) -> bool:
        """Establish connection and authenticate"""
        try:
            # Your connection logic here
            logger.info("Connected successfully")
            return True
        except Exception as e:
            logger.error(f"Connection failed: {e}")
            return False
    
    def supports_groups(self) -> bool:
        """Does this service have groups/roles?"""
        return False  # Set to True if service has groups
    
    def browse_files_sync(self, file_queue=None) -> Dict:
        """List all files with their permissions"""
        files = []
        
        # Your file listing logic here
        # For each file, create this structure:
        file_info = {
            "name": "document.pdf",           # Required
            "path": "/folder/document.pdf",   # Required
            "download_path": "unique-id-123", # Required (for download)
            "user_permissions": ["user@example.com"],  # Email list
            "role_permissions": [],           # Group names or IDs
            "size": 12345,                   # Optional
            "url": "https://..."             # Optional
        }
        files.append(file_info)
        
        return {"files": files, "groups": []}
    
    def download_file_sync(self, file_path: str) -> Optional[bytes]:
        """Download file content"""
        try:
            # Your download logic here
            content = b"file content here"
            return content
        except Exception as e:
            logger.error(f"Download failed: {e}")
            return None
```

## Step-by-Step Implementation

### 1. Create Connector File

Create a new file in `connectors/` directory:

```bash
connectors/myservice.py
```

### 2. Define Configuration Fields

Use Pydantic fields for configuration:

```python
class MyServiceConnector(BaseConnector):
    connector_type: Literal["myservice"] = "myservice"
    
    # Required fields
    api_key: str = Field(..., description="API key")
    workspace_id: str = Field(..., description="Workspace ID")
    
    # Optional fields with defaults
    timeout: int = Field(default=30, description="Request timeout")
    max_retries: int = Field(default=3, description="Max retry attempts")
```

### 3. Implement Required Methods

#### connect() Method
```python
def connect(self) -> bool:
    """
    Authenticate and verify connection.
    Return True if successful, False otherwise.
    """
    try:
        # Initialize your client
        self.client = MyServiceClient(self.api_key)
        
        # Test the connection
        self.client.verify_auth()
        
        logger.info(f"Connected to {self.connector_type}")
        return True
    except Exception as e:
        logger.error(f"Connection failed: {e}")
        return False
```

#### browse_files_sync() Method
```python
def browse_files_sync(self, file_queue=None) -> Dict:
    """
    Browse and list all files.
    Must return dict with 'files' and 'groups' keys.
    """
    files = []
    
    # Fetch files from your service
    for item in self.client.list_files():
        file_info = {
            "name": item.name,
            "path": item.full_path,
            "download_path": item.id,  # Used by download_file_sync
            "user_permissions": self.get_user_permissions(item),
            "role_permissions": self.get_role_permissions(item),
            "size": item.size,
            "modified": item.modified_date
        }
        files.append(file_info)
        
        # Optional: Add to queue for streaming
        if file_queue:
            file_queue.put(file_info)
    
    return {
        "files": files,
        "groups": self.get_groups() if self.supports_groups() else []
    }
```

#### download_file_sync() Method
```python
def download_file_sync(self, file_path: str) -> Optional[bytes]:
    """
    Download file content as bytes.
    file_path is the 'download_path' from browse_files_sync.
    """
    try:
        content = self.client.download(file_path)
        logger.info(f"Downloaded {len(content)} bytes")
        return content
    except Exception as e:
        logger.error(f"Failed to download {file_path}: {e}")
        return None
```

#### supports_groups() Method
```python
def supports_groups(self) -> bool:
    """
    Return True if your service has groups/roles concept.
    This enables automatic role ID assignment.
    """
    return True  # or False
```

### 4. Optional: Implement Group Fetching

If your service has groups:

```python
def get_site_groups(self) -> List[str]:
    """Get all groups/roles from the service"""
    try:
        groups = self.client.list_groups()
        return [g.name for g in groups]
    except Exception as e:
        logger.error(f"Failed to fetch groups: {e}")
        return []
```

## Real Examples

### SharePoint Connector (with groups)
See `connectors/sharepoint.py` for a full implementation with:
- Certificate authentication
- Group permission extraction
- Retry logic
- Progress reporting

### Local File Connector (simple)
See `connectors/local.py` for a basic implementation with:
- Local file system browsing
- No authentication needed
- No groups support

## Testing Your Connector

### 1. Create Test Configuration

```python
# test_myservice.py
import os
from connectors.myservice import MyServiceConnector

config = {
    'name': 'Test MyService',
    'api_key': os.getenv('MYSERVICE_API_KEY'),
    'workspace_id': os.getenv('MYSERVICE_WORKSPACE_ID')
}

connector = MyServiceConnector(**config)
```

### 2. Test Connection

```python
if connector.connect():
    print("✓ Connection successful")
else:
    print("✗ Connection failed")
```

### 3. Test File Browsing

```python
result = connector.browse_files_sync()
print(f"Found {len(result['files'])} files")
print(f"Found {len(result['groups'])} groups")

# Check first file structure
if result['files']:
    first_file = result['files'][0]
    print(f"First file: {first_file['name']}")
    print(f"Permissions: {first_file.get('user_permissions', [])}")
```

### 4. Test File Download

```python
if result['files']:
    first_file = result['files'][0]
    content = connector.download_file_sync(first_file['download_path'])
    if content:
        print(f"✓ Downloaded {len(content)} bytes")
```

### 5. Test with Main Service

```bash
python file_intake_service/main.py --connector myservice --verbose
```

## Best Practices

### 1. Error Handling

Always handle errors gracefully:

```python
def download_file_sync(self, file_path: str) -> Optional[bytes]:
    try:
        return self.client.download(file_path)
    except NotFoundException:
        logger.warning(f"File not found: {file_path}")
        return None
    except PermissionError:
        logger.error(f"No permission to download: {file_path}")
        return None
    except Exception as e:
        logger.error(f"Unexpected error: {e}")
        return None
```

### 2. Progress Reporting

For large repositories, log progress:

```python
def browse_files_sync(self, file_queue=None) -> Dict:
    files = []
    total = self.client.get_file_count()
    
    for i, item in enumerate(self.client.list_files(), 1):
        if i % 100 == 0:
            logger.info(f"Processed {i}/{total} files")
        # ... process file
```

### 3. Retry Logic

Add retry for network operations:

```python
from functools import wraps
import time

def retry_on_error(max_retries=3, delay=1):
    def decorator(func):
        @wraps(func)
        def wrapper(*args, **kwargs):
            for attempt in range(max_retries):
                try:
                    return func(*args, **kwargs)
                except Exception as e:
                    if attempt == max_retries - 1:
                        raise
                    time.sleep(delay * (2 ** attempt))
            return None
        return wrapper
    return decorator

@retry_on_error(max_retries=3)
def download_file_sync(self, file_path: str) -> Optional[bytes]:
    return self.client.download(file_path)
```

### 4. Configuration Validation

Validate configuration in connect():

```python
def connect(self) -> bool:
    # Validate required fields
    if not self.api_key:
        logger.error("API key is required")
        return False
    
    if not self.workspace_id:
        logger.error("Workspace ID is required")
        return False
    
    # Continue with connection
    return self._establish_connection()
```

## Permission Handling

### Services with User/Group Permissions

```python
def browse_files_sync(self, file_queue=None) -> Dict:
    files = []
    
    for item in self.client.list_files():
        # Get user permissions (emails)
        users = item.get_shared_with_users()
        user_emails = [u.email for u in users]
        
        # Get group permissions (names)
        groups = item.get_shared_with_groups()
        group_names = [g.name for g in groups]
        
        file_info = {
            "name": item.name,
            "path": item.path,
            "download_path": item.id,
            "user_permissions": user_emails,
            "role_permissions": group_names
        }
        files.append(file_info)
    
    return {"files": files, "groups": group_names}
```

### Services without Permissions

```python
def browse_files_sync(self, file_queue=None) -> Dict:
    files = []
    
    for item in self.client.list_files():
        file_info = {
            "name": item.name,
            "path": item.path,
            "download_path": item.id,
            "user_permissions": [],  # Empty if not available
            "role_permissions": []   # Empty if not available
        }
        files.append(file_info)
    
    return {"files": files, "groups": []}
```

## Environment Variables

Add your connector's configuration to `.env`:

```bash
# MyService Configuration
MYSERVICE_API_KEY=your-api-key-here
MYSERVICE_WORKSPACE_ID=workspace-123
MYSERVICE_TIMEOUT=30
```

Then use in your code:

```python
import os

config = {
    'api_key': os.getenv('MYSERVICE_API_KEY'),
    'workspace_id': os.getenv('MYSERVICE_WORKSPACE_ID'),
    'timeout': int(os.getenv('MYSERVICE_TIMEOUT', '30'))
}
```

## Common Patterns

### Pagination

For APIs with pagination:

```python
def browse_files_sync(self, file_queue=None) -> Dict:
    files = []
    page_token = None
    
    while True:
        response = self.client.list_files(page_token=page_token)
        files.extend(self.process_files(response.files))
        
        page_token = response.next_page_token
        if not page_token:
            break
    
    return {"files": files, "groups": []}
```

### Rate Limiting

Handle API rate limits:

```python
import time

def browse_files_sync(self, file_queue=None) -> Dict:
    files = []
    
    for batch in self.client.list_files_batched():
        files.extend(self.process_batch(batch))
        time.sleep(0.1)  # Avoid rate limits
    
    return {"files": files, "groups": []}
```

### Authentication Refresh

For services with expiring tokens:

```python
def _ensure_authenticated(self):
    """Refresh authentication if needed"""
    if self.token_expired():
        self.client.refresh_token()

def download_file_sync(self, file_path: str) -> Optional[bytes]:
    self._ensure_authenticated()
    return self.client.download(file_path)
```

## Checklist

Before submitting your connector:

- [ ] Implements all 4 required methods
- [ ] Returns correct data structure from browse_files_sync()
- [ ] Handles errors gracefully (returns None/False, not exceptions)
- [ ] Includes logging for debugging
- [ ] Has proper type hints
- [ ] Configuration uses Pydantic fields
- [ ] Tested with main.py
- [ ] Added environment variables to .env.example
- [ ] Works with MockSQLDatabaseUtils

## Need Help?

1. Check `connectors/sharepoint.py` for a complete example
2. Check `connectors/local.py` for a simple example
3. Review the base class in `shared_utils/connector_models.py`
4. Test with `python test_smart.py` for minimal testing