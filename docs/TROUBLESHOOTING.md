# Troubleshooting Guide

Common issues and solutions for the File Intake Connectors Framework.

## Quick Fixes

| Problem | Solution |
|---------|----------|
| Import errors | Run `pip install -r requirements.txt` |
| Connection fails | Check credentials in `.env` file |
| No files found | Verify folder path and permissions |
| Timeout errors | Use `test_smart.py` to limit downloads |
| Certificate errors | Ensure certificate is base64 encoded |

## Common Issues

### 1. SharePoint Connection Fails

**Error**: `Failed to connect to SharePoint`

**Solutions**:

1. Check environment variables are set:
```bash
# In your .env file
SHAREPOINT_SITE_URL=https://company.sharepoint.com/sites/docs
SHAREPOINT_TENANT_ID=your-tenant-id
SHAREPOINT_CLIENT_ID=your-client-id
SHAREPOINT_CERTIFICATE_BASE64=base64-encoded-cert
```

2. Verify certificate is properly base64 encoded:
```python
import base64
with open('certificate.pfx', 'rb') as f:
    cert_base64 = base64.b64encode(f.read()).decode()
    print(cert_base64)  # Copy this to .env
```

3. Check SharePoint app permissions:
- Sites.Read.All or Sites.ReadWrite.All
- User.Read.All (for user mapping)
- Group.Read.All (for group permissions)

### 2. No Files Found

**Error**: `Found 0 files in connector`

**Solutions**:

1. Check folder path:
```python
# For SharePoint
SHAREPOINT_FOLDER_PATH=Documents  # Not /Documents or Documents/

# For Local
python main.py --connector local --path C:/actual/path/to/files
```

2. Verify permissions:
- Service account has read access
- Folder is not empty
- File extensions match filter

3. Enable debug logging:
```bash
LOG_LEVEL=DEBUG python main.py --connector sharepoint --verbose
```

### 3. Import Errors

**Error**: `ModuleNotFoundError: No module named 'msal'`

**Solutions**:

1. Install all dependencies:
```bash
pip install -r requirements.txt
```

2. If specific module missing:
```bash
pip install msal  # For SharePoint
pip install cryptography  # For certificates
pip install pydantic  # For models
```

3. Check Python version:
```bash
python --version  # Should be 3.8+
```

### 4. Memory/Timeout Issues

**Error**: `Process killed` or `Timeout after 120 seconds`

**Solutions**:

1. Use smart testing (downloads only first file):
```bash
python test_smart.py
```

2. Limit file types:
```python
connector = SharepointConnector(
    file_extensions=['.pdf', '.docx'],  # Skip large files
    max_file_size=10_000_000  # 10MB limit
)
```

3. Process in batches:
```python
# In main.py, add pagination
for i in range(0, len(files), 100):
    batch = files[i:i+100]
    process_batch(batch)
```

### 5. Document Status Always Shows "NEW"

**Error**: Every run shows all documents as new

**Solutions**:

1. Check MockSQL database is persisting:
```python
from shared_utils.MockSQLDatabaseUtils import get_mock_db_stats

stats = get_mock_db_stats()
print(f"Documents in DB: {stats}")
```

2. Don't clear database unless needed:
```bash
# This clears history!
python main.py --connector sharepoint --clear-db

# Normal run (keeps history)
python main.py --connector sharepoint
```

3. Verify unique_document_id is consistent:
- Should be same across runs for same file
- Format: `{origin}-{unique_identifier}`

### 6. Permissions Not Captured

**Error**: `user_permissions` and `role_permissions` are empty

**Solutions**:

1. For SharePoint, ensure app has permissions:
```
Sites.Read.All
User.Read.All
Group.Read.All
```

2. Check if service supports permissions:
```python
def supports_groups(self) -> bool:
    return True  # Must return True to fetch groups
```

3. Debug permission fetching:
```python
# Add logging in browse_files_sync
logger.debug(f"File permissions: users={users}, roles={roles}")
```

### 7. Large Output Files

**Error**: Output JSON is hundreds of MB

**Solutions**:

1. Document management is working - check status:
```bash
python main.py --connector sharepoint --verbose
# Look for: "Skipping X - no changes detected"
```

2. Second run should be smaller:
- First run: All files (baseline)
- Second run: Only changes

3. Use simulation mode to test:
```bash
python main.py --connector sharepoint --simulation --verbose
```

### 8. Certificate Password Issues

**Error**: `Invalid certificate password`

**Solutions**:

1. If certificate has no password:
```bash
SHAREPOINT_CERTIFICATE_PASSWORD=  # Leave empty
```

2. If password contains special characters:
```bash
SHAREPOINT_CERTIFICATE_PASSWORD="p@ssw0rd!"  # Use quotes
```

3. Test certificate locally:
```python
from cryptography.hazmat.primitives.serialization import pkcs12
import base64

cert_base64 = "your-base64-cert"
cert_password = "your-password"  # or None

cert_bytes = base64.b64decode(cert_base64)
private_key, certificate, additional = pkcs12.load_key_and_certificates(
    cert_bytes,
    cert_password.encode() if cert_password else None
)
print("Certificate loaded successfully!")
```

## Debug Techniques

### 1. Enable Verbose Logging

```python
# In your script
import logging
logging.basicConfig(level=logging.DEBUG)

# Or via command line
python main.py --connector sharepoint --verbose
```

### 2. Test Individual Components

```python
# Test connection only
from connectors.sharepoint import SharepointConnector

connector = SharepointConnector(**config)
if connector.connect():
    print("Connection OK")
else:
    print("Connection failed")

# Test file listing only
result = connector.browse_files_sync()
print(f"Found {len(result['files'])} files")

# Test single file download
if result['files']:
    first = result['files'][0]
    content = connector.download_file_sync(first['download_path'])
    print(f"Downloaded {len(content) if content else 0} bytes")
```

### 3. Check Database State

```python
from shared_utils.MockSQLDatabaseUtils import (
    get_all_documents_debug,
    get_mock_db_stats,
    get_roles_by_origin
)

# See all tracked documents
docs = get_all_documents_debug()
for doc in docs[:5]:
    print(f"{doc['unique_document_id']}: {doc['content_hash'][:10]}...")

# Get statistics
stats = get_mock_db_stats()
print(f"Total documents: {stats['total_documents']}")
print(f"Total roles: {stats['total_roles']}")

# Check roles
roles = get_roles_by_origin("sharepoint")
for role in roles:
    print(f"Role {role['id']}: {role['name']}")
```

### 4. Test Document Status Logic

```python
from shared_utils.MockSQLDatabaseUtils import (
    check_document_status,
    DocumentStatus
)

# Test status checking
status, existing = check_document_status(
    origin="sharepoint",
    unique_document_id="test-doc-001",
    content_hash="abc123",
    user_permissions=["user@example.com"],
    role_permissions=[1, 2]
)

print(f"Status: {status.value}")
if existing:
    print(f"Existing doc: {existing}")
```

## Performance Optimization

### 1. Reduce File Downloads

Use `test_smart.py` which only downloads first file:
```bash
python test_smart.py
```

### 2. Filter File Types

```python
connector = SharepointConnector(
    file_extensions=['.pdf', '.docx'],  # Skip images, videos
    folders_to_exclude=['Archive', 'Temp']
)
```

### 3. Use Simulation Mode

Test without real API calls:
```bash
python main.py --connector sharepoint --simulation
```

### 4. Parallel Processing

For large datasets, process in parallel:
```python
from concurrent.futures import ThreadPoolExecutor

def process_file(file_info):
    # Process single file
    pass

with ThreadPoolExecutor(max_workers=5) as executor:
    executor.map(process_file, files)
```

## Environment Issues

### Windows

1. Path issues:
```python
# Use forward slashes or raw strings
path = "C:/Users/Admin/Documents"  # Good
path = r"C:\Users\Admin\Documents"  # Good
path = "C:\Users\Admin\Documents"  # Bad (escape issues)
```

2. Certificate path issues:
```bash
# Use forward slashes in .env
SHAREPOINT_CERT_PATH=C:/certs/certificate.pfx
```

### Linux/Mac

1. Permission issues:
```bash
chmod 600 certificate.pfx  # Secure certificate
chmod +x test_smart.py      # Make executable
```

2. Python version:
```bash
python3 --version  # Use python3 explicitly
pip3 install -r requirements.txt
```

## Getting Help

### 1. Check Logs

```bash
# Logs are in logs/ directory
cat logs/file_intake_*.log
```

### 2. Enable Debug Mode

```python
# Add to your script
import logging
logging.basicConfig(
    level=logging.DEBUG,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
```

### 3. Test with Local Connector

Always test with local files first:
```bash
# Create test files
mkdir test_docs
echo "test" > test_docs/test.txt

# Test
python main.py --connector local --path test_docs --verbose
```

### 4. Check Examples

- `connectors/sharepoint.py` - Full implementation
- `connectors/local.py` - Simple implementation
- `test_smart.py` - Testing example

## Still Having Issues?

1. Ensure you're using Python 3.8+
2. Check all dependencies are installed
3. Verify credentials are correct
4. Test with local connector first
5. Enable debug logging
6. Check the logs/ directory
7. Review error messages carefully
8. Create a minimal reproduction case