"""
Mock SQL Database utilities for testing connector role management and document tracking.
This simulates the real SQLDatabaseUtils but stores everything in memory.
Replace this with actual SQLDatabaseUtils in production.
"""

import logging
import random
from typing import Dict, List, Any, Optional, Tuple
from datetime import datetime
from enum import Enum

logger = logging.getLogger(__name__)

class DocumentStatus(Enum):
    """Status of document when compared to existing database"""
    NEW_DOCUMENT = "new_document"  # Document doesn't exist in database
    CONTENT_CHANGED = "content_changed"  # Document exists but hash is different
    PERMISSIONS_CHANGED = "permissions_changed"  # Same content, different permissions
    NO_CHANGES = "no_changes"  # Document exists with same hash and permissions

class MockSQLDatabase:
    """Mock database that simulates SQL operations for testing"""
    
    def __init__(self):
        self._connected = False
        self._role_counter = 0  # Incremental ID counter starting from 0
        self._roles = {}  # Storage: {id: role_data}
        self._role_name_to_id = {}  # Quick lookup: {(origin, name): id}
        self._documents = {}  # Storage: {unique_document_id: document_data}
        self._simulation_mode = True  # When True, returns random statuses for testing
        
    def connect(self) -> bool:
        """Simulate database connection"""
        self._connected = True
        logger.info("Mock SQL Database connected (in-memory)")
        return True
    
    def disconnect(self):
        """Simulate database disconnection"""
        self._connected = False
        logger.info("Mock SQL Database disconnected")
    
    def save_role_to_db(
        self,
        name: str,
        origin: str,
        description: str = None,
        created_by: str = "system",
        status: str = "active"
    ) -> int:
        """
        Save a role to the mock database and return its ID.
        Mimics the real SQLDatabaseUtils.save_role_to_db function.
        """
        # Check if role already exists (by origin + name combination)
        # ("outlook", "Admin")
        role_key = (origin, name)
        
        if role_key in self._role_name_to_id:
            # Role exists, return existing ID
            existing_id = self._role_name_to_id[role_key]
            logger.info(f"Role '{name}' from '{origin}' already exists with ID {existing_id}")
            return existing_id
        
        # Create new role with incremental ID
        self._role_counter += 1
        new_id = self._role_counter
        
        role_data = {
            'id': new_id,
            'name': name,
            'origin': origin,
            'description': description or f"Role from {origin}",
            'created_by': created_by,
            'created_time': datetime.now(),
            'status': status
        }
        
        # Store the role
        self._roles[new_id] = role_data
        self._role_name_to_id[role_key] = new_id
        
        logger.info(f"Created new role '{name}' from '{origin}' with ID {new_id}")
        return new_id
    
    def save_roles_batch_to_db(
        self,
        role_names: List[str],
        origin: str,
        description: str = None,
        created_by: str = "system",
        status: str = "active"
    ) -> bool:
        """
        Save multiple roles in batch.
        Mimics the real SQLDatabaseUtils.save_roles_batch_to_db function.
        """
        try:
            logger.info(f"Batch saving {len(role_names)} roles from '{origin}'")
            for role_name in role_names:
                self.save_role_to_db(
                    name=role_name,
                    origin=origin,
                    description=description,
                    created_by=created_by,
                    status=status
                )
            return True
        except Exception as e:
            logger.error(f"Error in batch save: {e}")
            return False
    
    def get_roles_by_origin(self, origin: str) -> List[Dict[str, Any]]:
        """
        Get all roles for a specific origin.
        Mimics the real SQLDatabaseUtils.get_roles_by_origin function.
        """
        roles = []
        for role_data in self._roles.values():
            if role_data['origin'] == origin:
                roles.append(role_data.copy())
        
        # Sort by created_time DESC like the real function
        roles.sort(key=lambda x: x['created_time'], reverse=True)
        logger.info(f"Found {len(roles)} roles for origin '{origin}'")
        return roles
    
    def get_role_by_name_and_origin(self, name: str, origin: str) -> Optional[Dict[str, Any]]:
        """Get a specific role by name and origin"""
        role_key = (origin, name)
        if role_key in self._role_name_to_id:
            role_id = self._role_name_to_id[role_key]
            return self._roles[role_id].copy()
        return None
    
    def get_all_roles(self) -> Dict[int, Dict[str, Any]]:
        """Get all roles in the database (for debugging)"""
        return self._roles.copy()
    
    def clear_all(self):
        """Clear all data (useful for testing)"""
        self._roles.clear()
        self._role_name_to_id.clear()
        self._role_counter = 0
        logger.info("Mock database cleared")
    
    def get_statistics(self) -> Dict[str, Any]:
        """Get database statistics (for debugging)"""
        origins = {}
        for role in self._roles.values():
            origin = role['origin']
            origins[origin] = origins.get(origin, 0) + 1
        
        return {
            'total_roles': len(self._roles),
            'next_id': self._role_counter + 1,
            'roles_by_origin': origins,
            'total_documents': len(self._documents)
        }
    
    def check_document_status(
        self,
        origin: str,
        unique_document_id: str,
        content_hash: str,
        user_permissions: List[str],
        role_permissions: List[int]
    ) -> Tuple[DocumentStatus, Optional[Dict[str, Any]]]:
        """
        Check if a document exists and determine what has changed.
        
        Args:
            origin: Document origin (sharepoint, onedrive, etc.)
            unique_document_id: Unique identifier for the document
            content_hash: SHA-256 hash of document content
            user_permissions: List of user email addresses with access
            role_permissions: List of role IDs with access
            
        Returns:
            Tuple of (DocumentStatus, existing_document_data or None)
        """
        # In simulation mode, return random status for testing
        if self._simulation_mode:
            # Random distribution: 40% new, 25% content changed, 25% permissions changed, 10% no changes
            rand = random.random()
            if rand < 0.4:
                return DocumentStatus.NEW_DOCUMENT, None
            elif rand < 0.65:
                # Simulate existing document with different hash
                fake_existing = {
                    'unique_document_id': unique_document_id,
                    'origin': origin,
                    'content_hash': 'old_hash_' + content_hash[:10],
                    'user_permissions': user_permissions[:-1] if user_permissions else [],
                    'role_permissions': role_permissions[:-1] if role_permissions else []
                }
                return DocumentStatus.CONTENT_CHANGED, fake_existing
            elif rand < 0.9:
                # Simulate existing document with different permissions
                fake_existing = {
                    'unique_document_id': unique_document_id,
                    'origin': origin,
                    'content_hash': content_hash,
                    'user_permissions': user_permissions[:-1] if user_permissions else [],
                    'role_permissions': role_permissions[:-1] if role_permissions else []
                }
                return DocumentStatus.PERMISSIONS_CHANGED, fake_existing
            else:
                # Simulate no changes
                fake_existing = {
                    'unique_document_id': unique_document_id,
                    'origin': origin,
                    'content_hash': content_hash,
                    'user_permissions': user_permissions,
                    'role_permissions': role_permissions
                }
                return DocumentStatus.NO_CHANGES, fake_existing
        
        # Real mode - check against stored documents
        if unique_document_id not in self._documents:
            return DocumentStatus.NEW_DOCUMENT, None
        
        existing = self._documents[unique_document_id]
        
        # Check if content has changed
        if existing['content_hash'] != content_hash:
            return DocumentStatus.CONTENT_CHANGED, existing
        
        # Check if permissions have changed
        existing_users = set(existing.get('user_permissions', []))
        current_users = set(user_permissions or [])
        existing_roles = set(existing.get('role_permissions', []))
        current_roles = set(role_permissions or [])
        
        if existing_users != current_users or existing_roles != current_roles:
            return DocumentStatus.PERMISSIONS_CHANGED, existing
        
        # No changes
        return DocumentStatus.NO_CHANGES, existing
    
    def save_document(
        self,
        origin: str,
        unique_document_id: str,
        content_hash: str,
        user_permissions: List[str],
        role_permissions: List[int]
    ) -> bool:
        """
        Save or update a document in the mock database.
        
        Args:
            origin: Document origin
            unique_document_id: Unique identifier
            content_hash: Content hash
            user_permissions: User permissions
            role_permissions: Role permissions
            
        Returns:
            True if saved successfully
        """
        self._documents[unique_document_id] = {
            'unique_document_id': unique_document_id,
            'origin': origin,
            'content_hash': content_hash,
            'user_permissions': user_permissions or [],
            'role_permissions': role_permissions or [],
            'last_updated': datetime.utcnow()
        }
        logger.info(f"Saved document {unique_document_id} to mock database")
        return True
    
    def set_simulation_mode(self, enabled: bool):
        """Toggle simulation mode for testing"""
        self._simulation_mode = enabled
        logger.info(f"Simulation mode {'enabled' if enabled else 'disabled'}")

# Global instance to mimic module-level functions
_mock_db = MockSQLDatabase()

# Module-level functions that mimic the real SQLDatabaseUtils
def get_connection():
    """Mock connection context manager"""
    class MockConnection:
        def __enter__(self):
            return self
        def __exit__(self, *args):
            pass
    return MockConnection()

def save_role_to_db(name: str, origin: str, description: str = None, 
                   created_by: str = "system", status: str = "active") -> int:
    """Module-level function matching SQLDatabaseUtils interface"""
    if not _mock_db._connected:
        _mock_db.connect()
    return _mock_db.save_role_to_db(name, origin, description, created_by, status)

def save_roles_batch_to_db(role_names: List[str], origin: str, description: str = None,
                          created_by: str = "system", status: str = "active") -> bool:
    """Module-level function matching SQLDatabaseUtils interface"""
    if not _mock_db._connected:
        _mock_db.connect()
    return _mock_db.save_roles_batch_to_db(role_names, origin, description, created_by, status)

def get_roles_by_origin(origin: str) -> List[Dict[str, Any]]:
    """Module-level function matching SQLDatabaseUtils interface"""
    if not _mock_db._connected:
        _mock_db.connect()
    return _mock_db.get_roles_by_origin(origin)

# Document management functions
def check_document_status(
    origin: str,
    unique_document_id: str,
    content_hash: str,
    user_permissions: List[str],
    role_permissions: List[int]
) -> Tuple[DocumentStatus, Optional[Dict[str, Any]]]:
    """Module-level function to check document status"""
    if not _mock_db._connected:
        _mock_db.connect()
    return _mock_db.check_document_status(
        origin, unique_document_id, content_hash, 
        user_permissions, role_permissions
    )

def save_document(
    origin: str,
    unique_document_id: str,
    content_hash: str,
    user_permissions: List[str],
    role_permissions: List[int]
) -> bool:
    """Module-level function to save document"""
    if not _mock_db._connected:
        _mock_db.connect()
    return _mock_db.save_document(
        origin, unique_document_id, content_hash,
        user_permissions, role_permissions
    )

def set_simulation_mode(enabled: bool):
    """Toggle simulation mode for testing"""
    _mock_db.set_simulation_mode(enabled)

# Testing utilities
def get_mock_db_stats():
    """Get statistics from the mock database"""
    return _mock_db.get_statistics()

def clear_mock_db():
    """Clear the mock database (roles and documents)"""
    _mock_db.clear_all()
    _mock_db._documents.clear()  # Also clear documents

def get_all_roles_debug():
    """Get all roles for debugging"""
    return _mock_db.get_all_roles()

def get_all_documents_debug():
    """Get all documents for debugging"""
    return list(_mock_db._documents.values())