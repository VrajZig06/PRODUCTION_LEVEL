from pydantic import BaseModel, Field
from typing import Dict, Any, Optional, List
import base64
import json
from datetime import datetime
from enum import Enum

class ProcessingMode(Enum):
    """Processing mode for the document in the pipeline"""
    FULL_PROCESSING = "full_processing"  # Normal processing through entire pipeline
    PERMISSION_UPDATE_ONLY = "permission_update_only"  # Only update permissions in VDB and SQL
    # Note: Documents with NO_CHANGES status are completely skipped and not included in output

class StandardizedDocument(BaseModel):
    """
    Standardized document model for inter-service communication.
    This ensures consistent data structure across all microservices.
    """
    # Core identification
    file_source_path: str = Field(description="Original path/URL of the file")
    filename: str = Field(description="Original filename with extension")
    content_hash: str = Field(description="SHA-256 hash of the file content")
    
    # Unique document identification across storage systems
    unique_document_id: str = Field(description="Unique document ID composed of origin-storage_id")
    origin: str = Field(description="Storage system origin (sharepoint, onedrive, googledrive, dropbox, local)")
    storage_id: str = Field(description="Unique identifier within the storage system")
    
    # File content (base64 encoded for JSON serialization)
    file_content_raw: Optional[str] = Field(default=None, description="Base64 encoded raw file content")
    
    # Extracted content from conversion service
    extracted_text_content: Optional[List[Dict[str, Any]]] = Field(default=None, description="List of extracted text data from each page/slide")
    extracted_images: Optional[List[Dict[str, Any]]] = Field(default=None, description="Temporary image data during conversion - removed after file conversion")
    
    # Document processing results
    processed_chunks: Optional[List[Dict[str, Any]]] = Field(default=None, description="Processed text chunks with embeddings")
    
    # Metadata extraction results
    extracted_metadata: Optional[Dict[str, Any]] = Field(default=None, description="Extracted business metadata")
    language_date_info: Optional[Dict[str, Any]] = Field(default=None, description="Language and date information")
    tree_summary: Optional[str] = Field(default=None, description="Document tree summary")
    
    # Vector storage results
    agent_id: Optional[str] = Field(default=None, description="Generated agent ID for this document")
    vector_namespace: Optional[str] = Field(default=None, description="Pinecone vector namespace")
    search_document_id: Optional[str] = Field(default=None, description="Search document ID")
    
    # Processing metadata
    metadata: Dict[str, Any] = Field(default_factory=dict, description="Additional processing metadata")
    
    # Permissions
    user_permissions: Optional[List[str]] = Field(default=None, description="User email addresses with access")
    role_permissions: Optional[List[int]] = Field(default=None, description="Role IDs with access")
    
    # Processing state and tracking
    processing_stage: str = Field(default="intake", description="Current processing stage")
    processing_mode: ProcessingMode = Field(
        default=ProcessingMode.FULL_PROCESSING, 
        description="Processing mode - full pipeline or permission update only"
    )
    processing_started_at: Optional[datetime] = Field(default=None, description="When processing started")
    processing_errors: List[str] = Field(default_factory=list, description="List of processing errors")
    stage_history: List[Dict[str, Any]] = Field(default_factory=list, description="History of processing stages")
    
    # Service-specific data
    processing_data: Optional[Dict[str, Any]] = Field(default=None, description="Document processing service data")
    metadata_extraction_data: Optional[Dict[str, Any]] = Field(default=None, description="Metadata extraction service data")
    storage_data: Optional[Dict[str, Any]] = Field(default=None, description="Vector storage service data")
    
    def set_raw_content(self, content_bytes: bytes):
        """Set raw file content from bytes (will be base64 encoded)"""
        if content_bytes is None:
            self.file_content_raw = None
        else:
            self.file_content_raw = base64.b64encode(content_bytes).decode('utf-8')
    
    def get_raw_content(self) -> Optional[bytes]:
        """Get raw file content as bytes (decoded from base64)"""
        if self.file_content_raw:
            return base64.b64decode(self.file_content_raw)
        return None
    
    def add_metadata(self, key: str, value: Any):
        """Add a metadata field"""
        self.metadata[key] = value
    
    def get_metadata(self, key: str, default: Any = None) -> Any:
        """Get a metadata field"""
        return self.metadata.get(key, default)
    
    def update_stage(self, stage: str, service_name: str = None):
        """Update the processing stage with history tracking"""
        previous_stage = self.processing_stage
        self.processing_stage = stage
        
        # Add to stage history
        stage_entry = {
            "stage": stage,
            "timestamp": datetime.utcnow().isoformat(),
            "previous_stage": previous_stage
        }
        if service_name:
            stage_entry["service"] = service_name
            
        self.stage_history.append(stage_entry)
    
    def add_error(self, error_message: str, service_name: str = None):
        """Add a processing error"""
        error_entry = f"[{datetime.utcnow().isoformat()}]"
        if service_name:
            error_entry += f" [{service_name}]"
        error_entry += f" {error_message}"
        self.processing_errors.append(error_entry)
    
    def set_processing_data(self, **kwargs):
        """Set document processing service specific data"""
        if self.processing_data is None:
            self.processing_data = {}
        self.processing_data.update(kwargs)
    
    def set_metadata_extraction_data(self, **kwargs):
        """Set metadata extraction service specific data"""
        if self.metadata_extraction_data is None:
            self.metadata_extraction_data = {}
        self.metadata_extraction_data.update(kwargs)
    
    def set_storage_data(self, **kwargs):
        """Set vector storage service specific data"""
        if self.storage_data is None:
            self.storage_data = {}
        self.storage_data.update(kwargs)
    
    def get_processing_duration(self) -> Optional[float]:
        """Get total processing duration in seconds"""
        if not self.processing_started_at:
            return None
        return (datetime.utcnow() - self.processing_started_at).total_seconds()
    
    def is_processing_complete(self) -> bool:
        """Check if document processing is complete"""
        return self.processing_stage in ['storage_complete', 'processing_complete']
    
    def has_errors(self) -> bool:
        """Check if document has processing errors"""
        return len(self.processing_errors) > 0 or 'failed' in self.processing_stage
    
    def get_stage_duration(self, stage: str) -> Optional[float]:
        """Get duration spent in a specific stage"""
        stage_entries = [entry for entry in self.stage_history if entry['stage'] == stage]
        if not stage_entries:
            return None
        
        # Calculate duration between entering and leaving the stage
        enter_time = None
        exit_time = None
        
        for i, entry in enumerate(self.stage_history):
            if entry['stage'] == stage and enter_time is None:
                enter_time = datetime.fromisoformat(entry['timestamp'])
            elif enter_time and entry['stage'] != stage:
                exit_time = datetime.fromisoformat(entry['timestamp'])
                break
        
        if enter_time and exit_time:
            return (exit_time - enter_time).total_seconds()
        elif enter_time:
            # Still in this stage
            return (datetime.utcnow() - enter_time).total_seconds()
        
        return None
    
    class Config:
        # Allow arbitrary types for complex metadata
        arbitrary_types_allowed = True
        # Use enum values for serialization
        use_enum_values = True
        # Allow datetime serialization
        json_encoders = {
            datetime: lambda v: v.isoformat()
        } 