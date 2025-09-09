# Microsoft Graph API Endpoints for Outlook Connector

This document lists the key Microsoft Graph API endpoints (v1.0) for building a Python connector to fetch and standardize Outlook data (emails, calendars, contacts, etc.). Each endpoint includes its HTTP method, description, required permissions, and a detailed response structure in JSON format to help with data standardization.

## Endpoint Table

| Category             | Endpoint Example (Base: https://graph.microsoft.com/v1.0)                                   | HTTP Method | Description                                                                  | Required Permissions (Examples)     |
| -------------------- | ------------------------------------------------------------------------------------------- | ----------- | ---------------------------------------------------------------------------- | ----------------------------------- |
| Users/Profile        | /me or /users/{user_id}                                                                     | GET         | Fetch user profile (name, email, etc.). Use /me for signed-in user.          | User.Read                           |
| Mail Folders         | /me/mailFolders or /users/{user_id}/mailFolders                                             | GET         | List mail folders (Inbox, Sent, etc.).                                       | Mail.Read                           |
| Messages             | /me/messages or /users/{user_id}/messages<br>/me/mailFolders/{folder_id}/messages           | GET         | List messages, with optional filters (e.g., ?$top=100&$filter=...).          | Mail.Read                           |
| Message Details      | /me/messages/{message_id} or /users/{user_id}/messages/{message_id}                         | GET         | Get full details of a specific message.                                      | Mail.Read                           |
| Attachments          | /me/messages/{message_id}/attachments or /users/{user_id}/messages/{message_id}/attachments | GET         | List or fetch attachments for a message.                                     | Mail.Read                           |
| Send Mail            | /me/sendMail or /users/{user_id}/sendMail                                                   | POST        | Send an email with subject, body, recipients.                                | Mail.Send                           |
| Calendars            | /me/calendars or /users/{user_id}/calendars                                                 | GET, POST   | List or create calendars.                                                    | Calendars.Read                      |
| Events               | /me/events or /users/{user_id}/events<br>/me/calendars/{calendar_id}/events                 | GET, POST   | List or create events, with filters (e.g., date range).                      | Calendars.Read, Calendars.ReadWrite |
| Contacts             | /me/contacts or /users/{user_id}/contacts                                                   | GET, POST   | List or create contacts.                                                     | Contacts.Read                       |
| Delta Queries (Sync) | /me/messages/delta or /me/events/delta                                                      | GET         | Get incremental changes (added/updated/deleted items) for efficient syncing. | Mail.Read / Calendars.Read          |
| Mailbox Settings     | /me/mailboxSettings                                                                         | GET, PATCH  | Get/update auto-replies, time zone, etc. (optional for advanced connectors). | MailboxSettings.Read                |

## Response Structures

Below are the JSON response structures for each endpoint, useful for standardizing data in your Python connector. All responses are JSON, with `@odata.context` for metadata and `@odata.nextLink` for pagination where applicable. Each response is shown in a JSON code block for clarity.

### 1. Users/Profile

- **Endpoint**: `/me` or `/users/{user_id}`
- **Response**:
  ```json
  {
    "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#users/$entity",
    "id": "12345678-1234-1234-1234-1234567890ab",
    "displayName": "John Doe",
    "mail": "john.doe@company.com",
    "userPrincipalName": "john.doe@company.com",
    "jobTitle": "Software Engineer",
    "officeLocation": "Building 1"
  }
  ```
- **Standardization**: Extract `id`, `displayName`, `mail` into a dict; handle optional fields like `jobTitle`.

### 2. Mail Folders

- **Endpoint**: `/me/mailFolders` or `/users/{user_id}/mailFolders`
- **Response**:
  ```json
  {
    "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#users('1234')/mailFolders",
    "value": [
      {
        "id": "folder1234567890",
        "displayName": "Inbox",
        "childFolderCount": 2,
        "unreadItemCount": 5,
        "totalItemCount": 100
      },
      {
        "id": "folder0987654321",
        "displayName": "Sent Items",
        "childFolderCount": 0,
        "unreadItemCount": 0,
        "totalItemCount": 50
      }
    ],
    "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/mailFolders?$skipToken=..."
  }
  ```
- **Standardization**: Map `value` array to dicts with `id`, `displayName`, `unreadItemCount`, etc.

### 3. Messages

- **Endpoint**: `/me/messages` or `/users/{user_id}/messages`, `/me/mailFolders/{folder_id}/messages`
- **Response**:
  ```json
  {
    "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#users('1234')/messages",
    "value": [
      {
        "id": "msg1234567890",
        "subject": "Team Meeting",
        "sender": {
          "emailAddress": {
            "name": "Jane Smith",
            "address": "jane.smith@company.com"
          }
        },
        "toRecipients": [
          {
            "emailAddress": {
              "name": "John Doe",
              "address": "john.doe@company.com"
            }
          }
        ],
        "ccRecipients": [],
        "body": {
          "contentType": "HTML",
          "content": "<p>Hi, let's meet...</p>"
        },
        "receivedDateTime": "2025-09-02T18:19:00Z",
        "sentDateTime": "2025-09-02T18:00:00Z",
        "isRead": false,
        "hasAttachments": true,
        "parentFolderId": "folder1234567890"
      }
    ],
    "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/messages?$skipToken=..."
  }
  ```
- **Standardization**: Use fields like `id`, `subject`, `sender`, `body` as in your `standardize_message_response`.

### 4. Message Details

- **Endpoint**: `/me/messages/{message_id}` or `/users/{user_id}/messages/{message_id}`
- **Response**:
  ```json
  {
    "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#users('1234')/messages/$entity",
    "id": "msg1234567890",
    "subject": "Team Meeting",
    "sender": {
      "emailAddress": {
        "name": "Jane Smith",
        "address": "jane.smith@company.com"
      }
    },
    "toRecipients": [
      {
        "emailAddress": {
          "name": "John Doe",
          "address": "john.doe@company.com"
        }
      }
    ],
    "body": {
      "contentType": "HTML",
      "content": "<p>Hi, let's meet...</p>"
    },
    "bodyPreview": "Hi, let's meet...",
    "receivedDateTime": "2025-09-02T18:19:00Z",
    "sentDateTime": "2025-09-02T18:00:00Z",
    "isRead": false,
    "hasAttachments": true,
    "parentFolderId": "folder1234567890",
    "categories": []
  }
  ```
- **Standardization**: Same as Messages, with additional fields like `bodyPreview`.

### 5. Attachments

- **Endpoint**: `/me/messages/{message_id}/attachments` or `/users/{user_id}/messages/{message_id}/attachments`
- **Response**:
  ```json
  {
    "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#users('1234')/messages('msg123')/attachments",
    "value": [
      {
        "id": "att1234567890",
        "@odata.type": "#microsoft.graph.fileAttachment",
        "name": "document.pdf",
        "contentType": "application/pdf",
        "size": 102400,
        "contentBytes": "JVBERi0xLjQK..."
      }
    ]
  }
  ```
- **Standardization**: Extract `id`, `name`, `contentType`, `contentBytes` (decode for downloads).

### 6. Send Mail

- **Endpoint**: `/me/sendMail` or `/users/{user_id}/sendMail`
- **Response**:
  ```json
  {}
  ```
- **Standardization**: Return success (HTTP 202) or failure status; no data to standardize.

### 7. Calendars

- **Endpoint**: `/me/calendars` or `/users/{user_id}/calendars`
- **Response**:
  ```json
  {
    "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#users('1234')/calendars",
    "value": [
      {
        "id": "cal1234567890",
        "name": "Calendar",
        "owner": {
          "name": "John Doe",
          "address": "john.doe@company.com"
        }
      }
    ]
  }
  ```
- **Standardization**: Map `id`, `name`, `owner` to dicts.

### 8. Events

- **Endpoint**: `/me/events` or `/users/{user_id}/events`, `/me/calendars/{calendar_id}/events`
- **Response**:
  ```json
  {
    "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#users('1234')/events",
    "value": [
      {
        "id": "evt1234567890",
        "subject": "Team Meeting",
        "organizer": {
          "emailAddress": {
            "name": "John Doe",
            "address": "john.doe@company.com"
          }
        },
        "attendees": [
          {
            "emailAddress": {
              "name": "Jane Smith",
              "address": "jane.smith@company.com"
            },
            "status": {
              "response": "accepted"
            }
          }
        ],
        "start": {
          "dateTime": "2025-09-02T10:00:00",
          "timeZone": "UTC"
        },
        "end": {
          "dateTime": "2025-09-02T11:00:00",
          "timeZone": "UTC"
        },
        "body": {
          "contentType": "HTML",
          "content": "<p>Agenda...</p>"
        },
        "isAllDay": false
      }
    ],
    "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/events?$skipToken=..."
  }
  ```
- **Standardization**: Use `id`, `subject`, `start`, `attendees` as in your `standardize_event_response`.

### 9. Contacts

- **Endpoint**: `/me/contacts` or `/users/{user_id}/contacts`
- **Response**:
  ```json
  {
    "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#users('1234')/contacts",
    "value": [
      {
        "id": "con1234567890",
        "displayName": "Jane Doe",
        "givenName": "Jane",
        "surname": "Doe",
        "emailAddresses": [
          {
            "name": "Jane Doe",
            "address": "jane.doe@company.com"
          }
        ],
        "businessPhones": ["+1 123 456 7890"],
        "homePhones": [],
        "mobilePhone": "+1 098 765 4321",
        "jobTitle": "Manager",
        "companyName": "Acme Corp"
      }
    ],
    "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/contacts?$skipToken=..."
  }
  ```
- **Standardization**: As in your `standardize_contact_response`.

### 10. Delta Queries (Sync)

- **Endpoint**: `/me/messages/delta` or `/me/events/delta`
- **Response**:
  ```json
  {
    "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#users('1234')/messages/delta",
    "value": [
      {
        "id": "msg1234567890",
        "subject": "Updated Meeting",
        "sender": {
          "emailAddress": {
            "name": "Jane Smith",
            "address": "jane.smith@company.com"
          }
        }
      }
    ],
    "@odata.deltaLink": "https://graph.microsoft.com/v1.0/me/messages/delta?$deltaToken=..."
  }
  ```
- **Standardization**: Process `value` like Messages/Events; store `@odata.deltaLink`.

### 11. Mailbox Settings

- **Endpoint**: `/me/mailboxSettings`
- **Response**:
  ```json
  {
    "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#users('1234')/mailboxSettings",
    "automaticRepliesSetting": {
      "status": "disabled",
      "externalReplyMessage": null,
      "internalReplyMessage": null
    },
    "timeZone": "UTC"
  }
  ```
- **Standardization**: Extract `automaticRepliesSetting`, `timeZone` for admin tasks.

## Notes

- **Pagination**: Handle `@odata.nextLink` for large datasets.
- **Error Handling**: Check for 401/403 errors (permissions) or 429 (rate limits).
- **Time Zones**: Convert `dateTime` fields using Python’s `datetime` and `pytz`.
- **Permissions**: Ensure your app has the correct scopes in Azure AD.

This information is based on Microsoft Graph API v1.0 documentation (https://learn.microsoft.com/en-us/graph/).
