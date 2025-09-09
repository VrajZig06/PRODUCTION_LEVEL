    # Method : Get All Mails from Tenant Level.
    # def browse_all_mails_for_tenant(self) -> List[Dict]:
    #     """
    #     Browse all Mails for Specific User by userid.
    #     GET https://graph.microsoft.com/v1.0/users/{user-id}/messages

    #     Output : {
    #         "value": [
    #             {
    #             "@odata.etag": "W/\"CQAAABYAAABuQkQy...\"",
    #             "id": "AAMkAGI2TG93AAAAAAAB...",
    #             "createdDateTime": "2025-09-03T12:20:45Z",
    #             "lastModifiedDateTime": "2025-09-03T12:21:10Z",
    #             "changeKey": "CQAAABYAAABuQkQy...",
    #             "categories": [],
    #             "receivedDateTime": "2025-09-03T12:20:45Z",
    #             "sentDateTime": "2025-09-03T12:19:00Z",
    #             "hasAttachments": true,
    #             "internetMessageId": "<abc123@contoso.com>",
    #             "subject": "Quarterly Report",
    #             "bodyPreview": "Hello team, attached is the quarterly report...",
    #             "importance": "normal",
    #             "parentFolderId": "AAMkAGI2TG93AAAInbox",
    #             "conversationId": "AAQkAGI2TG93AAA=",
    #             "isRead": false,
    #             "webLink": "https://outlook.office365.com/mail/deeplink/...",
    #             "from": {
    #                 "emailAddress": {
    #                 "name": "John Doe",
    #                 "address": "john.doe@contoso.com"
    #                 }
    #             },
    #             "toRecipients": [
    #                 {
    #                 "emailAddress": {
    #                     "name": "Jane Smith",
    #                     "address": "jane.smith@contoso.com"
    #                 }
    #                 }
    #             ],
    #             "ccRecipients": [],
    #             "bccRecipients": [],
    #             "replyTo": [],
    #             "body": {
    #                 "contentType": "html",
    #                 "content": "<html><body><p>Hello team, attached is the quarterly report...</p></body></html>"
    #             }
    #             },
    #             {
    #             "id": "AAMkAGI2TG93AAAAAAAB12345...",
    #             "subject": "Meeting Reminder",
    #             "bodyPreview": "Don't forget the project sync at 3PM...",
    #             "from": {
    #                 "emailAddress": {
    #                 "name": "HR Team",
    #                 "address": "hr@contoso.com"
    #                 }
    #             },
    #             "toRecipients": [
    #                 {
    #                 "emailAddress": {
    #                     "name": "John Doe",
    #                     "address": "john.doe@contoso.com"
    #                 }
    #                 }
    #             ],
    #             "receivedDateTime": "2025-09-02T08:10:00Z",
    #             "sentDateTime": "2025-09-02T08:09:00Z",
    #             "hasAttachments": false,
    #             "isRead": true
    #             }
    #         ]
    #         }

    #     """
    #     all_mails_from_tenant = []

    #     # Get All Users to fetch all mails for all users
    #     all_users = self.get_site_users()

    #     # Get All Mails for each Users
    #     for user in all_users:
    #         userid = user.get("id")
    #         mails = self.browse_all_mails_for_individual_user(userid)
    #         all_mails_from_tenant.extend(mails)

    #     return all_mails_from_tenant
