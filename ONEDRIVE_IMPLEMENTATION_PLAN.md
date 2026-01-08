# Microsoft OneDrive Integration Implementation Plan

## Research Summary (December 2025)

### Official Sources & Recommended Approach

Based on research from official Microsoft documentation and community resources:

1. **Microsoft Graph API** - The official and recommended way to integrate with OneDrive
   - Source: [Microsoft Graph OneDrive Overview](https://learn.microsoft.com/en-us/graph/onedrive-concept-overview)
   - All OneDrive operations go through Microsoft Graph API endpoints
   - Supports both personal (consumer) and business OneDrive accounts

2. **Official SDK**: `@microsoft/microsoft-graph-client`
   - Source: [npm package](https://www.npmjs.com/package/@microsoft/microsoft-graph-client)
   - GitHub: [microsoftgraph/msgraph-sdk-javascript](https://github.com/microsoftgraph/msgraph-sdk-javascript)
   - Well-maintained, TypeScript support, official Microsoft package

3. **MCP Options Reviewed**:
   - Microsoft's `files-mcp-server` - Dev only, not production ready
   - `@softeria/ms-365-mcp-server` - 53K downloads, mature but external dependency
   - Decision: **Build native integration** (consistent with Google Drive approach)

### Authentication Method

**OAuth 2.0 with Authorization Code Flow** (Delegated Permissions)
- Source: [Microsoft Identity Platform](https://learn.microsoft.com/en-us/entra/identity-platform/v2-oauth2-auth-code-flow)
- Same pattern as Google Drive OAuth implementation
- Supports personal Microsoft accounts + Work/School accounts

### Required Permissions (Scopes)

| Scope | Type | Description |
|-------|------|-------------|
| `Files.ReadWrite.All` | Delegated | Full access to user's files |
| `Files.Read.All` | Delegated | Read all files user can access |
| `User.Read` | Delegated | Read user profile |
| `offline_access` | Delegated | Refresh tokens |

---

## Architecture Decision

### Why Native Integration (not MCP):

1. **Consistency**: Matches existing Google Drive module pattern
2. **Control**: Full control over features and error handling
3. **No External Dependencies**: Don't depend on third-party MCP servers
4. **Simpler Auth**: OAuth flow already implemented for Google Drive
5. **Performance**: Direct API calls, no MCP protocol overhead

### File Structure

```
src/
├── onedrive.js      # New - OneDrive integration module
├── gdrive.js        # Existing - Google Drive integration
├── agent.js         # Modified - Add OneDrive tools
├── server.js        # Modified - Add OneDrive OAuth routes
└── ...

public/
└── index.html       # Modified - Add OneDrive button
```

---

## Implementation Details

### 1. Dependencies to Install

```bash
npm install @microsoft/microsoft-graph-client @azure/msal-node
```

### 2. OneDrive Module (`src/onedrive.js`)

#### Core Functions:

| Function | Description | API Endpoint |
|----------|-------------|--------------|
| `getAuthUrl()` | Generate OAuth URL | MSAL authorization |
| `handleAuthCallback(code)` | Exchange code for tokens | MSAL token exchange |
| `isAuthenticated()` | Check if connected | Token validation |
| `disconnect()` | Remove stored tokens | Delete token file |
| `searchFiles(query, options)` | Search by filename | `GET /me/drive/search(q='{query}')` |
| `searchContent(query)` | Full-text search | `POST /search/query` |
| `readFile(itemId)` | Get file content | `GET /me/drive/items/{id}/content` |
| `readMultipleFiles(itemIds)` | Batch read files | Multiple GET requests |
| `listFolder(folderId)` | List folder contents | `GET /me/drive/items/{id}/children` |
| `getRecentFiles()` | Recent files | `GET /me/drive/recent` |
| `createFile(name, content, folder)` | Create new file | `PUT /me/drive/items/{parent}:/{name}:/content` |
| `updateFile(itemId, content)` | Update file | `PUT /me/drive/items/{id}/content` |
| `deleteFile(itemId)` | Delete file | `DELETE /me/drive/items/{id}` |
| `createFolder(name, parent)` | Create folder | `POST /me/drive/items/{parent}/children` |
| `shareFile(itemId, type)` | Create sharing link | `POST /me/drive/items/{id}/createLink` |
| `getFileMetadata(itemId)` | Get file info | `GET /me/drive/items/{id}` |
| `copyFile(itemId, destination)` | Copy file | `POST /me/drive/items/{id}/copy` |
| `moveFile(itemId, destination)` | Move file | `PATCH /me/drive/items/{id}` |

#### Advanced Features:

| Function | Description |
|----------|-------------|
| `bulkSearch(queries)` | Search multiple terms in parallel |
| `analyzeDocument(itemId)` | Extract text/metadata for analysis |
| `getFilePreview(itemId)` | Get thumbnail/preview |
| `getDelta(token)` | Track changes since last sync |

### 3. Agent Tools to Add

```javascript
// OneDrive Tools for agent.js
const onedriveTools = [
  // Search & Discovery
  'onedrive_search_files',      // Search by filename
  'onedrive_search_content',    // Full-text search in file contents
  'onedrive_bulk_search',       // Search multiple queries at once

  // Read Operations
  'onedrive_read_file',         // Read single file content
  'onedrive_read_multiple',     // Read multiple files
  'onedrive_list_folder',       // List folder contents
  'onedrive_recent_files',      // Get recent files
  'onedrive_get_metadata',      // Get file metadata

  // Write Operations
  'onedrive_create_file',       // Create new file
  'onedrive_update_file',       // Update existing file
  'onedrive_delete_file',       // Delete file (to recycle bin)
  'onedrive_create_folder',     // Create folder

  // File Management
  'onedrive_copy_file',         // Copy file to new location
  'onedrive_move_file',         // Move file to new location
  'onedrive_share_file',        // Create sharing link

  // Analysis
  'onedrive_analyze_document'   // Extract and analyze document content
];
```

### 4. OAuth Configuration

#### Environment Variables:

```env
# Microsoft/Azure Configuration
MICROSOFT_CLIENT_ID=your_azure_app_client_id
MICROSOFT_CLIENT_SECRET=your_azure_app_client_secret
MICROSOFT_TENANT_ID=common  # or specific tenant ID
```

#### Azure App Registration:

1. Go to Azure Portal → Microsoft Entra ID → App registrations
2. Create new registration:
   - Name: `Scraper Agent`
   - Supported account types: Personal + Work/School
   - Redirect URI: `http://localhost:3000/auth/onedrive/callback`
3. Configure API permissions:
   - Microsoft Graph → Delegated → `Files.ReadWrite.All`
   - Microsoft Graph → Delegated → `User.Read`
   - Microsoft Graph → Delegated → `offline_access`
4. Create client secret in Certificates & secrets

### 5. Server Routes

```javascript
// OAuth routes for server.js
app.get('/auth/onedrive/status')      // Check connection status
app.get('/auth/onedrive')             // Start OAuth flow
app.get('/auth/onedrive/callback')    // Handle OAuth callback
app.post('/auth/onedrive/disconnect') // Disconnect OneDrive
```

### 6. UI Updates

Add OneDrive button next to Google Drive button in header:
- Show "OneDrive" when not connected
- Show "מחובר" (Connected) when authenticated
- Same styling pattern as Google Drive button

---

## API Reference Summary

### Base URL
```
https://graph.microsoft.com/v1.0
```

### Key Endpoints

| Operation | Method | Endpoint |
|-----------|--------|----------|
| Get drive | GET | `/me/drive` |
| Get root | GET | `/me/drive/root` |
| List children | GET | `/me/drive/root/children` |
| Get item | GET | `/me/drive/items/{id}` |
| Get by path | GET | `/me/drive/root:/{path}` |
| Search | GET | `/me/drive/search(q='{query}')` |
| Full-text search | POST | `/search/query` |
| Upload small file | PUT | `/me/drive/items/{parent}:/{name}:/content` |
| Upload large file | POST | `/me/drive/items/{parent}:/{name}:/createUploadSession` |
| Download | GET | `/me/drive/items/{id}/content` |
| Delete | DELETE | `/me/drive/items/{id}` |
| Copy | POST | `/me/drive/items/{id}/copy` |
| Create folder | POST | `/me/drive/items/{parent}/children` |
| Share | POST | `/me/drive/items/{id}/createLink` |
| Recent | GET | `/me/drive/recent` |
| Delta | GET | `/me/drive/root/delta` |

---

## Implementation Steps

### Phase 1: Core Module
- [x] Create implementation plan
- [x] Install dependencies (`@microsoft/microsoft-graph-client`, `@azure/msal-node`)
- [x] Create `src/onedrive.js` with MSAL authentication
- [x] Implement token storage and refresh

### Phase 2: Basic Operations
- [x] Implement search functions (filename + content)
- [x] Implement read operations (single + multiple files)
- [x] Implement list operations (folders, recent)

### Phase 3: Write Operations
- [x] Implement create file/folder
- [x] Implement update file
- [x] Implement delete file
- [x] Implement copy/move operations

### Phase 4: Advanced Features
- [x] Implement bulk search
- [x] Implement file sharing
- [x] Implement document analysis
- [x] Implement delta tracking (change detection)

### Phase 5: Integration
- [x] Add OAuth routes to server.js
- [x] Add all tools to agent.js
- [x] Add UI button to index.html
- [x] Update .env.example
- [x] Update .gitignore with OneDrive token file
- [x] All files pass syntax check

## Implementation Complete - December 2025

---

## Sources

- [Microsoft Graph OneDrive Overview](https://learn.microsoft.com/en-us/graph/onedrive-concept-overview)
- [Microsoft Graph JavaScript SDK](https://www.npmjs.com/package/@microsoft/microsoft-graph-client)
- [OneDrive Search API](https://learn.microsoft.com/en-us/graph/api/driveitem-search)
- [Microsoft Search API for Files](https://learn.microsoft.com/en-us/graph/search-concept-files)
- [OneDrive API Permissions](https://learn.microsoft.com/en-us/onedrive/developer/rest-api/concepts/permissions_reference)
- [Azure Entra ID App Registration](https://learn.microsoft.com/en-us/entra/identity-platform/quickstart-register-app)
- [Microsoft files-mcp-server](https://github.com/microsoft/files-mcp-server) (reference only)
