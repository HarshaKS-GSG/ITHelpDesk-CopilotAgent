# Chat history storage setup

The user chooses **This browser** or **Azure Storage** and separately opts in to
**Save chat history**. Browser history is kept in account-specific `localStorage`
on that device. Azure history is written directly to the Blob container
configured in [settings.js](./settings.js), using the signed-in user's Microsoft
Entra access token; no storage account key or SAS token is placed in browser
code.

## Required Azure configuration

1. In the SPA app registration used by this app, add the Azure Storage delegated
   permission `user_impersonation` for `https://storage.azure.com/` and grant
   consent as required by your tenant.
2. Assign signed-in users or an appropriate security group the **Storage Blob
   Data Contributor** role on the `copilot-dev-001` container.
3. Configure Blob service CORS on the `saragvoice` storage account:
   - Allowed origins: the exact development and production origins of this app.
   - Allowed methods: `GET`, `PUT`.
   - Allowed headers: `Authorization`, `Content-Type`, `x-ms-blob-content-type`,
     `x-ms-blob-type`, `x-ms-date`, `x-ms-version`.
   - Exposed headers: none required.
4. Ensure the storage account is reachable from the app's users and the
   container already exists.

When Azure Storage is selected, the first save may ask the user to consent to
the Azure Storage permission. Chat saving stays off until they opt in. Existing
browser history is merged into Azure Storage when the user opts in or switches
to Azure while saving is enabled; the browser copy is kept.

Changing the selection changes where the active conversation is saved and
which location the History dialog reads. Previously saved chats remain in their
original location; switching from Azure to this browser does not copy the Azure
history back to the device.

## Azure Blob layout and access limitation

When Azure Storage is selected, the app stores one JSON blob per signed-in
account:

`IT-HelpDesk-ChatHistory/<lowercase-account-name>/history.json`

Blob Storage represents folders as name prefixes; uploading this blob creates
the visible directory hierarchy in the Azure portal. The account name is
URL-encoded in the request path.

Direct browser access provides organizational separation by folder, not
per-user authorization. Anyone granted `Storage Blob Data Contributor` on this
container can technically read or change blobs in other users' folders. Use a
protected backend or per-user scoped Azure authorization if that is not
acceptable.
