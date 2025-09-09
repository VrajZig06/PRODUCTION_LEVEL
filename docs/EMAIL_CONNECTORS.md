# Email Connector Implementation Guide

> **📋 STATUS: DESIGN DOCUMENT**  
> This is a comprehensive design guide for implementing email connectors. No email connectors are currently implemented.
> Follow this guide when implementing Outlook, Gmail, IMAP, or other email connectors.

## Overview

Email connectors are specialized file intake connectors designed to handle email conversations and their attachments. Unlike traditional file storage connectors, email systems present unique challenges:

- Emails exist in threaded conversations
- Attachments belong to specific messages within threads
- Multiple email providers use different ID formats
- Preserving conversation context is crucial for semantic understanding

This guide establishes patterns for implementing email connectors that maintain relationships between messages and attachments while preventing ID collisions across providers.

## Core Concepts

### Document Structure

Email connectors produce two types of StandardizedDocuments:

1. **Conversation Document** - Contains the entire email thread
2. **Attachment Documents** - Separate documents for each attachment

```
Conversation (1 document)
├── Message 1
│   ├── Attachment A (separate document)
│   └── Attachment B (separate document)
├── Message 2
│   └── Attachment C (separate document)
└── Message 3
```

### ID Collision Prevention

To prevent ID collisions across different email providers, **always prefix IDs with the connector type**:

| Provider | Raw ID Format      | Prefixed Format                 |
| -------- | ------------------ | ------------------------------- |
| Outlook  | `AAMkAGI2TG93AAA=` | `outlook-conv-AAMkAGI2TG93AAA=` |
| Gmail    | `17d5e2a3b8c9f012` | `gmail-thread-17d5e2a3b8c9f012` |
| IMAP     | `1234`             | `imap-company.com-thread-1234`  |

## Metadata Schema

### Conversation Document Metadata

The conversation document uses the existing `metadata` field to store structured information:

```python
{
    "unique_document_id": "outlook-conv-AAMkAGI2TG93AAA",
    "filename": "conversation_ProjectUpdate.eml",
    "origin": "outlook",
    "file_content_raw": "<full conversation HTML/text>",
    "metadata": {
        "conversation_id": "outlook-conv-AAMkAGI2TG93AAA",
        "document_type": "email_conversation",
        "messages": [
            {
                "message_id": "outlook-msg-001",
                "subject": "Project Update",
                "from": "alice@company.com",
                "to": ["team@company.com"],
                "cc": [],
                "date": "2024-01-15T10:00:00Z",
                "attachments": [
                    {
                        "filename": "report.pdf",
                        "document_id": "outlook-msg-001-att-1",
                        "size": 245632
                    },
                    {
                        "filename": "data.xlsx",
                        "document_id": "outlook-msg-001-att-2",
                        "size": 123456
                    }
                ]
            },
            {
                "message_id": "outlook-msg-002",
                "subject": "Re: Project Update",
                "from": "bob@company.com",
                "to": ["alice@company.com", "team@company.com"],
                "date": "2024-01-15T11:00:00Z",
                "attachments": [
                    {
                        "filename": "revised_report.pdf",
                        "document_id": "outlook-msg-002-att-1",
                        "size": 256789
                    }
                ]
            }
        ]
    }
}
```

### Attachment Document Metadata

Each attachment is stored as a separate StandardizedDocument:

```
python
{
    "unique_document_id": "outlook-msg-001-att-1",
    "filename": "report.pdf",
    "origin": "outlook",
    "file_content_raw": "<base64 encoded PDF content>",
    "metadata": {
        "conversation_id": "outlook-conv-AAMkAGI2TG93AAA",
        "parent_message_id": "outlook-msg-001",
        "document_type": "attachment",
        "attachment_index": 1
    }
}
```

## Implementation Guidelines

### 1. Base Email Connector Pattern

```python
from typing import Dict, List, Optional
from shared_utils.connector_models import BaseConnector
from shared_utils.standard_document_model import StandardizedDocument

class EmailConnector(BaseConnector):
    """Base class for email connectors"""

    def generate_conversation_id(self, raw_id: str) -> str:
        """Generate unique conversation ID with provider prefix"""
        return f"{self.connector_type}-conv-{raw_id}"

    def generate_message_id(self, raw_id: str) -> str:
        """Generate unique message ID with provider prefix"""
        return f"{self.connector_type}-msg-{raw_id}"

    def generate_attachment_id(self, msg_id: str, index: int) -> str:
        """Generate unique attachment ID"""
        return f"{msg_id}-att-{index}"

    def process_conversation(self, conversation_data) -> List[StandardizedDocument]:
        """
        Process an email conversation into StandardizedDocuments

        Returns:
            List containing conversation document and all attachment documents
        """
        documents = []

        # Create conversation document
        conv_id = self.generate_conversation_id(conversation_data['id'])
        messages_metadata = []

        # Process each message in the conversation
        for message in conversation_data['messages']:
            msg_id = self.generate_message_id(message['id'])
            attachments_metadata = []

            # Process attachments for this message
            for idx, attachment in enumerate(message.get('attachments', []), 1):
                att_id = self.generate_attachment_id(msg_id, idx)

                # Create attachment document
                att_doc = StandardizedDocument(
                    unique_document_id=att_id,
                    filename=attachment['name'],
                    origin=self.connector_type,
                    file_source_path=f"{conv_id}/{msg_id}/{attachment['name']}",
                    content_hash="",  # Will be set after download
                    storage_id=att_id,
                    metadata={
                        "conversation_id": conv_id,
                        "parent_message_id": msg_id,
                        "document_type": "attachment",
                        "attachment_index": idx
                    }
                )

                # Download and set content
                content = self.download_attachment(message['id'], attachment['id'])
                if content:
                    att_doc.set_raw_content(content)

                documents.append(att_doc)

                # Add to message metadata
                attachments_metadata.append({
                    "filename": attachment['name'],
                    "document_id": att_id,
                    "size": len(content) if content else 0
                })

            # Add message to conversation metadata
            messages_metadata.append({
                "message_id": msg_id,
                "subject": message.get('subject', ''),
                "from": message.get('from', ''),
                "to": message.get('to', []),
                "cc": message.get('cc', []),
                "date": message.get('date', ''),
                "attachments": attachments_metadata
            })

        # Create conversation document
        conv_doc = StandardizedDocument(
            unique_document_id=conv_id,
            filename=f"conversation_{conversation_data.get('subject', 'untitled')}.eml",
            origin=self.connector_type,
            file_source_path=conv_id,
            content_hash="",
            storage_id=conversation_data['id'],
            metadata={
                "conversation_id": conv_id,
                "document_type": "email_conversation",
                "messages": messages_metadata
            }
        )

        # Set conversation content (HTML or plain text)
        conv_content = self.build_conversation_content(conversation_data)
        conv_doc.set_raw_content(conv_content.encode('utf-8'))

        documents.insert(0, conv_doc)  # Conversation doc first
        return documents
```

### 2. Provider-Specific Implementation

#### Outlook/Exchange Connector

```python
class OutlookConnector(EmailConnector):
    connector_type: Literal["outlook"] = "outlook"

    def connect(self) -> bool:
        # Use Microsoft Graph API or EWS
        self.client = GraphClient(self.tenant_id, self.client_id, self.client_secret)
        return self.client.authenticate()

    def browse_files_sync(self, file_queue=None) -> Dict:
        conversations = []
        documents = []

        # Fetch conversations
        for conversation in self.client.get_conversations():
            # Process conversation and get all documents
            conv_docs = self.process_conversation(conversation)
            documents.extend(conv_docs)

            # Add to queue if provided
            if file_queue:
                for doc in conv_docs:
                    file_queue.put(doc)

        return {"files": documents, "groups": []}
```

#### Gmail Connector

```python
class GmailConnector(EmailConnector):
    connector_type: Literal["gmail"] = "gmail"

    def generate_conversation_id(self, thread_id: str) -> str:
        return f"gmail-thread-{thread_id}"

    def connect(self) -> bool:
        # Use Gmail API
        self.service = build('gmail', 'v1', credentials=self.creds)
        return True

    def browse_files_sync(self, file_queue=None) -> Dict:
        # Fetch threads
        threads = self.service.users().threads().list(userId='me').execute()
        documents = []

        for thread in threads.get('threads', []):
            thread_data = self.service.users().threads().get(
                userId='me',
                id=thread['id']
            ).execute()

            # Process thread
            conv_docs = self.process_conversation(thread_data)
            documents.extend(conv_docs)

        return {"files": documents, "groups": []}
```

#### IMAP Connector

```python
class IMAPConnector(EmailConnector):
    connector_type: Literal["imap"] = "imap"
    email_domain: str = Field(..., description="Email domain for ID uniqueness")

    def generate_conversation_id(self, raw_id: str) -> str:
        """Include domain to prevent collisions across different IMAP servers"""
        return f"imap-{self.email_domain}-conv-{raw_id}"

    def connect(self) -> bool:
        import imaplib
        self.imap = imaplib.IMAP4_SSL(self.server)
        self.imap.login(self.username, self.password)
        return True

    def browse_files_sync(self, file_queue=None) -> Dict:
        # Use THREAD extension if available, otherwise use References header
        self.imap.select('INBOX')

        # Group messages by conversation
        conversations = self.group_by_conversation()
        documents = []

        for conv_id, messages in conversations.items():
            conv_data = self.build_conversation_data(messages)
            conv_docs = self.process_conversation(conv_data)
            documents.extend(conv_docs)

        return {"files": documents, "groups": []}
```

## Testing Email Connectors

### Test Script Example

```python
#!/usr/bin/env python3
"""Test email connector"""

import os
from connectors.outlook import OutlookConnector

def test_email_connector():
    config = {
        'tenant_id': os.getenv('OUTLOOK_TENANT_ID'),
        'client_id': os.getenv('OUTLOOK_CLIENT_ID'),
        'client_secret': os.getenv('OUTLOOK_CLIENT_SECRET'),
        'mailbox': 'user@company.com'
    }

    connector = OutlookConnector(**config)
    if not connector.connect():
        print("Failed to connect")
        return

    result = connector.browse_files_sync()

    # Check conversation structure
    for doc in result['files']:
        if doc.metadata.get('document_type') == 'email_conversation':
            print(f"Conversation: {doc.unique_document_id}")
            for msg in doc.metadata['messages']:
                print(f"  Message: {msg['message_id']}")
                for att in msg['attachments']:
                    print(f"    Attachment: {att['document_id']} - {att['filename']}")

    print(f"Total documents: {len(result['files'])}")
    print(f"Conversations: {sum(1 for d in result['files'] if d.metadata.get('document_type') == 'email_conversation')}")
    print(f"Attachments: {sum(1 for d in result['files'] if d.metadata.get('document_type') == 'attachment')}")

if __name__ == "__main__":
    test_email_connector()
```

## Environment Variables

### Outlook/Exchange

```bash
OUTLOOK_TENANT_ID=your-tenant-id
OUTLOOK_CLIENT_ID=your-client-id
OUTLOOK_CLIENT_SECRET=your-secret
OUTLOOK_MAILBOX=user@company.com
```

### Gmail

```bash
GMAIL_CREDENTIALS_BASE64=base64-encoded-credentials-json
GMAIL_TOKEN_FILE=token.json
```

### IMAP

```bash
IMAP_SERVER=mail.company.com
IMAP_PORT=993
IMAP_USERNAME=user@company.com
IMAP_PASSWORD=your-password
IMAP_DOMAIN=company.com  # For ID uniqueness
```

## Best Practices

1. **Always prefix IDs** with connector type to prevent collisions
2. **Include domain for IMAP** to handle multiple IMAP accounts
3. **Store full conversation** as one document for context
4. **Create separate documents** for attachments to handle large files
5. **Preserve message order** in the messages array
6. **Use metadata field** instead of modifying StandardizedDocument model
7. **Handle missing attachments** gracefully (some may fail to download)
8. **Implement pagination** for large mailboxes
9. **Add rate limiting** to respect API quotas
10. **Log progress** for long-running operations

## Common Issues and Solutions

### Issue: Large Attachments Timeout

**Solution**: Implement streaming downloads and progress reporting

```python
def download_attachment_stream(self, msg_id, att_id, chunk_size=1024*1024):
    # Download in chunks
    response = self.client.get_attachment_stream(msg_id, att_id)
    chunks = []
    for chunk in response.iter_content(chunk_size):
        chunks.append(chunk)
        logger.info(f"Downloaded {len(chunks) * chunk_size} bytes...")
    return b''.join(chunks)
```

### Issue: Conversation Threading Not Available

**Solution**: Use Message-ID and References headers to reconstruct threads

```python
def group_by_references(self, messages):
    threads = {}
    for msg in messages:
        references = msg.get('References', '').split()
        thread_id = references[0] if references else msg['Message-ID']
        threads.setdefault(thread_id, []).append(msg)
    return threads
```

### Issue: API Rate Limits

**Solution**: Implement exponential backoff

```python
@retry_on_error(max_retries=3, initial_delay=1)
def fetch_conversation(self, conv_id):
    return self.client.get_conversation(conv_id)
```

## StandardizedDocument Usage

Email connectors output `StandardizedDocument` objects, same as all other connectors:

- **Conversation documents** - One StandardizedDocument per email thread

  - `file_content_raw`: Full conversation HTML/text (base64 encoded)
  - `metadata`: Contains structured message array with all email metadata
  - `user_permissions`: Email addresses of all participants
  - `role_permissions`: Can be empty or contain email groups if available

- **Attachment documents** - Separate StandardizedDocument for each attachment
  - `file_content_raw`: Attachment content (base64 encoded)
  - `metadata`: Links back to parent conversation and message
  - Inherits permissions from parent message

The framework handles these StandardizedDocuments identically to files from SharePoint or other sources, ensuring consistent processing downstream.

## Summary

Email connectors follow the standard connector pattern with these key additions:

1. **Structured metadata** to preserve conversation context
2. **ID prefixing** to prevent collisions across providers
3. **Dual document types** (conversation + attachments)
4. **Provider-specific handling** for different email systems
5. **StandardizedDocument output** for framework compatibility

By following this guide, email connectors will integrate seamlessly with the file intake framework while preserving the semantic relationships essential for email processing.

<!-- VRAJ Output -->

{
"id": "AAMkAGI2TAAA=",
"createdDateTime": "2025-09-02T10:00:00Z",
"lastModifiedDateTime": "2025-09-02T10:05:00Z",
"changeKey": "CQAAABYAAA=",
"categories": [],
"receivedDateTime": "2025-09-02T09:55:00Z",
"sentDateTime": "2025-09-02T09:50:00Z",
"hasAttachments": true,
"internetMessageId": "<abc123@example.com>",
"subject": "Project Update",
"bodyPreview": "Hi team, please see the attached report...",
"importance": "Normal",
"parentFolderId": "AQMkAGI2TAAA=",
"conversationId": "AAQkAGI2TAAA=",
"isRead": false,
"receivedBy": {
"emailAddress": {
"name": "John Doe",
"address": "john@example.com"
}
},
"receivedDateTime": "2025-09-02T09:55:00Z",
"sender": {
"emailAddress": {
"name": "John Doe",
"address": "john@example.com"
}
},
"from": {
"emailAddress": {
"name": "John Doe",
"address": "john@example.com"
}
},
"toRecipients": [
{
"emailAddress": {
"name": "Jane Smith",
"address": "jane@example.com"
}
}
],
"ccRecipients": [],
"bccRecipients": [],
"replyTo": [],
"conversationIndex": "AQHAAA==",
"isDeliveryReceiptRequested": false,
"isReadReceiptRequested": false,
"webLink": "https://outlook.office365.com/mail/deeplink/...",
"inferenceClassification": "Focused",
"body": {
"contentType": "HTML",
"content": "<p>Hi team,<br>Please find the report attached...</p>"
},
"attachments": [
{
"@odata.type": "#microsoft.graph.fileAttachment",
"id": "AAMkAD...",
"name": "report.pdf",
"contentType": "application/pdf",
"size": 102400,
"contentBytes": "JVBERi0xLjQKJ..."
}
]
}

GET https://graph.microsoft.com/v1.0/me/messages?$filter=conversationId eq '{conversation-id}'
{
"value": [
{
"id": "AAMkAGI2TAAA=",
"conversationId": "AAQkAGI2TAAA=",
"subject": "Project Update",
"from": {
"emailAddress": {
"name": "John Doe",
"address": "john@example.com"
}
},
"bodyPreview": "Hi team, please see the update...",
"receivedDateTime": "2025-09-03T09:55:00Z"
},
{
"id": "AAMkAGI2TABBB=",
"conversationId": "AAQkAGI2TAAA=",
"subject": "Re: Project Update",
"from": {
"emailAddress": {
"name": "Jane Smith",
"address": "jane@example.com"
}
},
"bodyPreview": "Thanks for the update!",
"receivedDateTime": "2025-09-03T10:05:00Z"
}
]
}

Attachment by message id
GET https://graph.microsoft.com/v1.0/me/messages/{message-id}/attachments

{
"value": [
{
"@odata.type": "#microsoft.graph.fileAttachment",
"id": "AAMkAGI2TAAA=...",
"name": "report.pdf",
"contentType": "application/pdf",
"size": 24576,
"isInline": false,
"contentBytes": "JVBERi0xLjQKJ..."
},
{
"@odata.type": "#microsoft.graph.fileAttachment",
"id": "AAMkAGI2TABBB=...",
"name": "notes.docx",
"contentType": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
"size": 10240,
"isInline": false,
"contentBytes": "UEsDBBQABgAIAAAAIQ..."
}
]
}

GET https://graph.microsoft.com/v1.0/me/messages/{message-id}

{
"@odata.context": "https://graph.microsoft.com/v1.0/$metadata#users('me')/messages/$entity",
"id": "AAMkAGI2TAAAAB1ktAAA=",
"createdDateTime": "2025-09-02T11:40:00Z",
"lastModifiedDateTime": "2025-09-02T11:42:00Z",
"changeKey": "CQAAABYAAABl5NgrT...",
"categories": ["Project", "Urgent"],
"receivedDateTime": "2025-09-02T11:45:00Z",
"sentDateTime": "2025-09-02T11:44:30Z",
"hasAttachments": true,
"internetMessageId": "<ABC123@contoso.com>",
"subject": "Project Update - Sprint 5",
"bodyPreview": "Hi team, here is the project update for Sprint 5...",
"importance": "normal",
"inferenceClassification": "focused",
"isDeliveryReceiptRequested": false,
"isReadReceiptRequested": false,
"isRead": false,
"isDraft": false,
"parentFolderId": "AAMkAGI2TABBYzAAAAAAAB...",
"conversationId": "AAQkAGRpZAAzZmVmY...",
"conversationIndex": "AQH1z5hxC2m0wH...",
"flag": {
"flagStatus": "notFlagged"
},
"from": {
"emailAddress": {
"name": "John Doe",
"address": "john.doe@contoso.com"
}
},
"sender": {
"emailAddress": {
"name": "John Doe",
"address": "john.doe@contoso.com"
}
},
"toRecipients": [
{
"emailAddress": {
"name": "Jane Smith",
"address": "jane.smith@contoso.com"
}
}
],
"ccRecipients": [
{
"emailAddress": {
"name": "Bob Brown",
"address": "bob.brown@contoso.com"
}
}
],
"bccRecipients": [],
"replyTo": [
{
"emailAddress": {
"name": "Support",
"address": "support@contoso.com"
}
}
],
"internetMessageHeaders": [
{
"name": "Received",
"value": "from mail.contoso.com ..."
},
{
"name": "MIME-Version",
"value": "1.0"
}
],
"body": {
"contentType": "html",
"content": "<html><body><p>Hi team,</p><p>Here is the project update for Sprint 5.</p></body></html>"
},
"uniqueBody": {
"contentType": "html",
"content": "<p>Here is the project update for Sprint 5.</p>"
},
"webLink": "https://outlook.office365.com/owa/?ItemID=AAMkAGI2TAAAAB1ktAAA...",
"attachments": [
{
"@odata.type": "#microsoft.graph.fileAttachment",
"id": "AAMkAGI2TAAAAB1ktAAABEgAQA...",
"name": "update.pdf",
"contentType": "application/pdf",
"size": 25432,
"isInline": false
}
],
"extensions": [],
"singleValueExtendedProperties": [],
"multiValueExtendedProperties": []
}
