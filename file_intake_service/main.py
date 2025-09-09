# file_intake_service/main.py
import os
import sys
import json
import hashlib
import logging
import importlib
from typing import Dict, List, Optional, Any
from datetime import datetime,timezone
from enum import Enum

# Add shared_utils to Python path
sys.path.append(os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

from shared_utils.standard_document_model import StandardizedDocument, ProcessingMode
from shared_utils.logging_config import configure_logger

# Use mock SQL by default for testing
USE_MOCK_SQL = os.getenv('USE_MOCK_SQL', 'true').lower() == 'false'

if USE_MOCK_SQL:
    from shared_utils.MockSQLDatabaseUtils import (
        save_role_to_db, 
        save_roles_batch_to_db, 
        get_roles_by_origin,
        check_document_status,
        save_document,
        DocumentStatus
    )
else:
    # In production, this would import from the real SQLDatabaseUtils
    from shared_utils.MockSQLDatabaseUtils import (
        save_role_to_db, 
        save_roles_batch_to_db, 
        get_roles_by_origin,
        check_document_status,
        save_document,
        DocumentStatus
    )

# Configure logging
logger = configure_logger(__name__)

class ConnectorType(Enum):
    """Enum of available connector types"""
    SHAREPOINT = "sharepoint"
    ONEDRIVE = "onedrive"
    GOOGLEDRIVE = "googledrive"
    DROPBOX = "dropbox"
    LOCAL = "local"
    S3 = "s3"
    AZURE_BLOB = "azure_blob",
    OUTLOOK = "outlook"

# Connector registry - maps connector types to their module paths
CONNECTOR_REGISTRY = {
    ConnectorType.SHAREPOINT: "connectors.sharepoint",
    ConnectorType.ONEDRIVE: "connectors.onedrive",
    ConnectorType.GOOGLEDRIVE: "connectors.googledrive",
    ConnectorType.DROPBOX: "connectors.dropbox",
    ConnectorType.LOCAL: "connectors.local",
    ConnectorType.OUTLOOK : "connectors.outlook"
    # Add new connectors here
}

def load_connector_class(connector_type: ConnectorType):
    """Dynamically load connector class based on type"""
    module_path = CONNECTOR_REGISTRY.get(connector_type)
    if not module_path:
        raise ValueError(f"No connector registered for type: {connector_type.value}")
    
    try:
        module = importlib.import_module(module_path)
        # Get the connector class - assumes it follows naming convention
        class_name = f"{connector_type.value.title().replace('_', '')}Connector"
        connector_class = getattr(module, class_name, None)
        
        if not connector_class:
            # Try to get default connector class
            connector_class = getattr(module, 'Connector', None)
        
        if not connector_class:
            raise AttributeError(f"Could not find connector class in {module_path}")
        
        return connector_class
    except ImportError as e:
        logger.error(f"Failed to import connector module {module_path}: {e}")
        raise
    except AttributeError as e:
        logger.error(f"Failed to find connector class in {module_path}: {e}")
        raise

def calculate_hash(content: bytes) -> str:
    """Calculates the SHA-256 hash of the file content."""
    return hashlib.sha256(content).hexdigest()

def process_connector_standalone(connector, output_path: str) -> Dict[str, Any]:
    """
    Process files from a connector in standalone mode and save results to file.
    
    Args:
        connector: The connector instance to process files from
        output_path: Path where the JSON output will be saved
    
    Returns:
        Dictionary with processing results
    """
    start_time = datetime.now(timezone.utc)
    
    try:
        logger.info(f"Processing connector: {connector.name} (Type: {connector.connector_type})")
        
        # Connect to the data source
        if not connector.connect():
            logger.error(f"Failed to connect to connector: {connector.name}")
            return {"error": "Failed to connect to connector"}
        
        # Get and save groups/roles if supported
        discovered_roles = []
        role_mapping = {}  # name -> ID mapping
        
        # Check if connector supports group fetching
        supports_groups = hasattr(connector, 'supports_groups') and connector.supports_groups()
        
        if supports_groups:
            # Try to get groups from connector
            if hasattr(connector, 'get_site_groups'):
                groups = connector.get_site_groups()
            elif hasattr(connector, 'get_groups'):
                groups = connector.get_groups()
            else:
                groups = []
            
            logger.info(f"Found {len(groups)} groups from {connector.connector_type}")
            
            # Save to mock/real database and get IDs
            if groups:
                save_roles_batch_to_db(
                    role_names=groups,
                    origin=connector.connector_type,
                    description=f"{connector.connector_type} group imported automatically",
                    created_by="test_runner"
                )
                
                # Get the saved roles with their IDs
                saved_roles = get_roles_by_origin(connector.connector_type)
                
                # Build mapping and discovered_roles list
                for role in saved_roles:
                    role_mapping[role['name']] = role['id']
                    discovered_roles.append({
                        'id': role['id'],
                        'name': role['name'],
                        'origin': role['origin'],
                        'description': role.get('description'),
                        'created_time': str(role.get('created_time')) if role.get('created_time') else None
                    })
        
        # Browse files using the connector
        browse_result = connector.browse_files_sync()
        files = browse_result.get("files", [])
        
        if not files:
            logger.info(f"No files found in connector: {connector.name}")
            duration = (datetime.now(timezone.utc) - start_time).total_seconds()
            return {
                "execution_metadata": {
                    "connector_type": connector.connector_type,
                    "execution_time": datetime.now(timezone.utc).isoformat(),
                    "total_files": 0,
                    "total_groups": len(discovered_roles),
                    "processing_duration_seconds": duration
                },
                "discovered_roles": discovered_roles,
                "standardized_documents": []
            }
        
        logger.info(f"Found {len(files)} files in connector: {connector.name}")
        
        processed_count = 0
        standardized_documents = []
        
        for file_info in files:
            try:
                file_name = file_info.get("filename")
                file_path = file_info.get("path") or file_info.get("download_path") or file_info.get("file_source_path")
                
                if not file_name or not file_path:
                    logger.warning(f"Skipping file with missing name or path: {file_info}")
                    continue
                
                # Download file content
                file_content_bytes = connector.download_file_sync(file_path)
                if not file_content_bytes:
                    logger.warning(f"Failed to download file: {file_name}")
                    continue
                
                # Calculate hash
                file_hash = calculate_hash(file_content_bytes)
                
                # Generate unique document ID components
                origin = connector.connector_type
                
                # Use unique ID from source if available, otherwise generate one
                if file_info.get("sharepoint_unique_id"):
                    storage_id = file_info.get("sharepoint_unique_id")
                elif file_info.get("id"):
                    storage_id = file_info.get("id")
                else:
                    # Generate storage_id based on file path and hash
                    storage_id = f"{file_path}-{file_hash[:8]}"
                
                # Create unique document ID
                unique_document_id = f"{origin}-{storage_id}"
                
                # Get permissions
                user_permissions = file_info.get("user_permissions", [])
                role_permissions_names = file_info.get("role_permissions", [])
                
                # Map role permissions to IDs
                mapped_role_ids = []
                for role_name in role_permissions_names:
                    if isinstance(role_name, int):
                        # Already an ID
                        mapped_role_ids.append(role_name)
                    elif role_name in role_mapping:
                        # Map to existing ID
                        mapped_role_ids.append(role_mapping[role_name])
                    elif supports_groups:
                        # Role not in our mapping but connector supports groups, save it and get ID
                        role_id = save_role_to_db(
                            name=role_name,
                            origin=connector.connector_type,
                            description=f"Discovered from file permissions"
                        )
                        role_mapping[role_name] = role_id
                        mapped_role_ids.append(role_id)
                    else:
                        # Connector doesn't support groups, use origin_name format
                        mapped_role_ids.append(f"{connector.connector_type}_{role_name}")
                
                # Check document status in database
                doc_status, existing_doc = check_document_status(
                    origin=origin,
                    unique_document_id=unique_document_id,
                    content_hash=file_hash,
                    user_permissions=user_permissions,
                    role_permissions=mapped_role_ids
                )
                
                # LOG: Print permissions and status for debugging
                logger.info(f"Processing file: {file_name}")
                logger.info(f"  Document Status: {doc_status.value}")
                logger.debug(f"  User Permissions: {user_permissions}")
                logger.debug(f"  Role Permissions (mapped): {mapped_role_ids}")
                
                # Skip completely if no changes
                if doc_status == DocumentStatus.NO_CHANGES:
                    logger.info(f"  Skipping {file_name} - no changes detected (not including in output)")
                    continue  # Skip this file entirely - don't add to output
                
                # Determine processing mode for files that need processing
                if doc_status == DocumentStatus.PERMISSIONS_CHANGED:
                    logger.info(f"  {file_name} - only permissions changed, will update VDB/SQL only")
                    processing_mode = ProcessingMode.PERMISSION_UPDATE_ONLY
                else:
                    logger.info(f"  {file_name} - full processing required ({doc_status.value})")
                    processing_mode = ProcessingMode.FULL_PROCESSING

                # Added for metadata
                if file_info.get("metadata"):
                    metadata = file_info.get("metadata")
                
                # Create StandardizedDocument
                doc = StandardizedDocument(
                    filename=file_name,
                    file_source_path=file_path,
                    content_hash=file_hash,
                    unique_document_id=unique_document_id,
                    origin=origin,
                    storage_id=storage_id,
                    metadata = metadata,
                    user_permissions=user_permissions,
                    role_permissions=mapped_role_ids,
                    processing_mode=processing_mode,
                    processing_started_at=datetime.now(timezone.utc)
                )
                
                # Only include file content if it's new or changed
                # For permission-only changes, we don't need to send the content again
                if doc_status != DocumentStatus.PERMISSIONS_CHANGED:
                    doc.set_raw_content(file_content_bytes)
                else:
                    logger.info(f"  Not including content for {file_name} - only permissions changed")
                
                # Update processing stage
                doc.update_stage('intake_complete', 'file_intake_service')
                
                # Save document to database (simulating what would happen in production)
                save_document(
                    origin=origin,
                    unique_document_id=unique_document_id,
                    content_hash=file_hash,
                    user_permissions=user_permissions,
                    role_permissions=mapped_role_ids
                )
                
                # Add to results (only documents that need processing)
                doc_dict = doc.model_dump(exclude_none=True)
                doc_dict['document_status'] = doc_status.value  # Add status for clarity
                standardized_documents.append(doc_dict)
                processed_count += 1
                
            except Exception as e:
                logger.error(f"Error processing file {file_info.get('name', 'unknown')}: {e}", exc_info=True)
                continue
        
        # Calculate duration
        duration = (datetime.now(timezone.utc) - start_time).total_seconds()

        # Generate output
        output = {
            "execution_metadata": {
                "connector_type": connector.connector_type,
                "connector_name": connector.name,
                "execution_time": datetime.now(timezone.utc).isoformat(),
                "total_files": len(standardized_documents),
                "total_groups": len(discovered_roles),
                "processing_duration_seconds": duration,
                "files_processed": processed_count,
                "supports_groups": supports_groups
            },
            "discovered_roles": discovered_roles,
            "standardized_documents": standardized_documents
        }
        
        # Save to file
        os.makedirs(os.path.dirname(output_path) if os.path.dirname(output_path) else '.', exist_ok=True)
        with open(output_path, 'w', encoding='utf-8') as f:
            json.dump(output, f, indent=2, default=str, ensure_ascii=False)
        
        logger.info(f"Results saved to {output_path}")
        logger.info(f"Processed {processed_count} files in {duration:.2f} seconds")
        
        return output
        
    except Exception as e:
        logger.error(f"Error processing connector {connector.name}: {e}", exc_info=True)
        return {"error": f"Error processing connector: {str(e)}"}

# Main entry point - can be run directly
if __name__ == "__main__":
    import argparse
    from dotenv import load_dotenv
    
    # Load environment variables
    load_dotenv()
    
    parser = argparse.ArgumentParser(
        description='File Intake Service - Process documents from various connectors',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Process SharePoint with config file
  python main.py --connector sharepoint --config sharepoint_config.json
  
  # Process SharePoint using environment variables
  python main.py --connector sharepoint
  
  # Process local directory
  python main.py --connector local --path /path/to/documents
  
  # Process with simulation mode (random document statuses)
  python main.py --connector sharepoint --simulation
        """
    )
    
    parser.add_argument(
        '--connector', 
        choices=['sharepoint', 'local', 'onedrive', 'googledrive','outlook'],
        default='sharepoint',
        help='Type of connector to use'
    )
    parser.add_argument('--config', type=str, help='JSON config file for connector')
    parser.add_argument('--path', type=str, help='Path for local connector')
    parser.add_argument('--output', type=str, help='Output file path (default: outputs/[connector]_[timestamp].json)')
    parser.add_argument('--simulation', action='store_true', help='Use simulation mode for document status')
    parser.add_argument('--clear-db', action='store_true', help='Clear mock database before running')
    parser.add_argument('--verbose', action='store_true', help='Show detailed processing information')
    
    args = parser.parse_args()
    
    # Configure mock database
    if args.clear_db:
        from shared_utils.MockSQLDatabaseUtils import clear_mock_db
        clear_mock_db()
        print("[INFO] Mock database cleared")
    
    if args.simulation:
        from shared_utils.MockSQLDatabaseUtils import set_simulation_mode
        set_simulation_mode(True)
        print("[INFO] Simulation mode enabled (random document statuses)")
    
    # Create output directory and filename
    output_dir = os.path.join(os.path.dirname(__file__), '..', 'outputs')
    os.makedirs(output_dir, exist_ok=True)
    
    if args.output:
        output_path = args.output
    else:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = os.path.join(output_dir, f"{args.connector}_{timestamp}.json")
    
    # Create connector
    connector = None
    
    if args.config:
        # Load from config file
        with open(args.config, 'r') as f:
            config = json.load(f)
        
        if args.connector == 'sharepoint':
            from connectors.sharepoint import SharepointConnector
            connector = SharepointConnector(**config)
        elif args.connector == 'local':
            from connectors.local import LocalConnector
            connector = LocalConnector(**config)
        elif args.connector == "outlook":
            from connectors.outlook import OutlookConnector

            # tenant_id = os.getenv("OUTLOOK_TENANT_ID")
            # client_id = os.getenv("OUTLOOK_CLIENT_ID")
            # cert_base64 = os.getenv("OUTLOOK_CERTIFICATE_BASE64")
            # cert_password = os.getenv("OUTLOOK_CERTIFICATE_PASSWORD")


            # if not all([tenant_id, client_id, cert_base64, cert_password]):
            #     print("[ERROR] Outlook configuration missing. Set env vars or use --config")
            #     print(f"Found: tenant_id={tenant_id is not None}, client_id={client_id is not None}, "
            #           f"cert_base64={cert_base64 is not None}, cert_password={cert_password is not None}")
            #     sys.exit(1)

            connector = OutlookConnector(
                name="Outlook Connector",
                tenant_id="tenant_id",
                client_id="client_id",
                certificate_base64="cert_base64",
                certificate_password="cert_password"
            )
        elif args.connector == 'onedrive':
            from connectors.onedrive import OnedriveConnector
            connector = OnedriveConnector(**config)
        # Add other connectors as needed
    else:
        # Use environment variables or defaults
        if args.connector == 'sharepoint':
            from connectors.sharepoint import SharepointConnector
            
            # Get SharePoint config from environment - directly as the connector expects
            site_url = os.getenv('SHAREPOINT_SITE_URL')
            folder_path = os.getenv('SHAREPOINT_FOLDER_PATH', 'Documents')
            tenant_id = os.getenv('SHAREPOINT_TENANT_ID')
            client_id = os.getenv('SHAREPOINT_CLIENT_ID')
            cert_base64 = os.getenv('SHAREPOINT_CERTIFICATE_BASE64')
            cert_password = os.getenv('SHAREPOINT_CERTIFICATE_PASSWORD')
            
            if not all([site_url, tenant_id, client_id, cert_base64]):
                print("[ERROR] SharePoint configuration missing. Set environment variables or use --config")
                print(f"Found: site_url={site_url is not None}, tenant_id={tenant_id is not None}, "
                      f"client_id={client_id is not None}, cert_base64={cert_base64 is not None}")
                print("Required: SHAREPOINT_SITE_URL, SHAREPOINT_TENANT_ID, SHAREPOINT_CLIENT_ID, "
                      "SHAREPOINT_CERTIFICATE_BASE64, SHAREPOINT_CERTIFICATE_PASSWORD")
                sys.exit(1)
            
            connector = SharepointConnector(
                name="SharePoint Connector",
                site_url=site_url,
                folder_path=folder_path,
                tenant_id=tenant_id,
                client_id=client_id,
                certificate_base64=cert_base64,
                certificate_password=cert_password
            )
            
        elif args.connector == 'local':
            from connectors.local import LocalConnector
            
            if not args.path:
                print("[ERROR] Local connector requires --path argument")
                sys.exit(1)
            
            connector = LocalConnector(
                name="Local Connector",
                local_path=args.path,
                file_extensions=['.pdf', '.docx', '.xlsx', '.txt', '.pptx']
            )

        elif args.connector == "outlook":
            from connectors.outlook import OutlookConnector

            # tenant_id = os.getenv("OUTLOOK_TENANT_ID")
            # client_id = os.getenv("OUTLOOK_CLIENT_ID")
            # cert_base64 = os.getenv("OUTLOOK_CERTIFICATE_BASE64")
            # cert_password = os.getenv("OUTLOOK_CERTIFICATE_PASSWORD")


            # if not all([tenant_id, client_id, cert_base64, cert_password]):
            #     print("[ERROR] Outlook configuration missing. Set env vars or use --config")
            #     print(f"Found: tenant_id={tenant_id is not None}, client_id={client_id is not None}, "
            #           f"cert_base64={cert_base64 is not None}, cert_password={cert_password is not None}")
            #     sys.exit(1)

            connector = OutlookConnector(
                name="Outlook Connector",
                tenant_id="tenant_id",
                client_id="client_id",
                certificate_base64="cert_base64",
                certificate_password="cert_password"
            )
        elif args.connector == 'onedrive':
            from connectors.onedrive import OnedriveConnector
            
            # # Get OneDrive config from environment
            # tenant_id = os.getenv('ONEDRIVE_TENANT_ID')
            # client_id = os.getenv('ONEDRIVE_CLIENT_ID')
            # cert_base64 = os.getenv('ONEDRIVE_CERTIFICATE_BASE64')
            # cert_password = os.getenv('ONEDRIVE_CERTIFICATE_PASSWORD')

            # if not all([tenant_id, client_id, cert_base64, cert_password]):
            #     print("[ERROR] OneDrive configuration missing. Set environment variables or use --config")
            #     print(f"Found: tenant_id={tenant_id is not None}, "
            #           f"client_id={client_id is not None}, cert_base64={cert_base64 is not None}, "
            #           f"cert_password={cert_password is not None}")
            #     print("Required: ONEDRIVE_TENANT_ID, ONEDRIVE_CLIENT_ID, "
            #           "ONEDRIVE_CERTIFICATE_BASE64, ONEDRIVE_CERTIFICATE_PASSWORD")
            #     sys.exit(1)
            
            connector = OnedriveConnector(
                name="OneDrive Connector",
                tenant_id="tenant_id",
                client_id="client_id",
                certificate_base64="cert_base64",
                certificate_password="cert_password"
            )
    
    if not connector:
        print(f"[ERROR] Could not create connector for type: {args.connector}")
        sys.exit(1)
    
    # Process files
    print(f"\n{'='*70}")
    print(f"FILE INTAKE SERVICE - Processing {args.connector.upper()}")
    print(f"{'='*70}")
    print(f"Output: {output_path}")
    print(f"{'='*70}\n")
    
    result = process_connector_standalone(connector, output_path)
    
    # Display results
    if 'error' in result:
        print(f"\n[ERROR] {result['error']}")
        sys.exit(1)
    
    metadata = result.get('execution_metadata', {})
    documents = result.get('standardized_documents', [])
    roles = result.get('discovered_roles', [])
    
    print(f"\n{'='*70}")
    print("PROCESSING COMPLETE")
    print(f"{'='*70}")
    print(f"Files Processed: {metadata.get('files_processed', 0)}")
    print(f"Groups Found: {metadata.get('total_groups', 0)}")
    print(f"Duration: {metadata.get('processing_duration_seconds', 0):.2f} seconds")
    
    if args.verbose and documents:
        # Show document status breakdown
        status_counts = {}
        for doc in documents:
            status = doc.get('document_status', 'unknown')
            status_counts[status] = status_counts.get(status, 0) + 1
        
        print(f"\nDocument Statuses:")
        for status, count in status_counts.items():
            print(f"  {status}: {count}")
        
        # Show processing modes
        mode_counts = {}
        for doc in documents:
            mode = doc.get('processing_mode', 'unknown')
            mode_counts[mode] = mode_counts.get(mode, 0) + 1
        
        print(f"\nProcessing Modes:")
        for mode, count in mode_counts.items():
            print(f"  {mode}: {count}")
        
        # Show optimization metrics
        permission_only = sum(1 for d in documents if d.get('processing_mode') == 'permission_update_only')
        no_content = sum(1 for d in documents if 'file_content_raw' not in d)
        
        print(f"\nOptimization:")
        print(f"  Permission-only updates: {permission_only}")
        print(f"  Documents without content: {no_content}")
    
    print(f"\nOutput saved to: {output_path}")
    if os.path.exists(output_path):
        print(f"File size: {os.path.getsize(output_path) / 1024:.1f} KB")