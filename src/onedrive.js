/**
 * Microsoft OneDrive Integration Module
 * מודול לחיבור וקריאה מ-Microsoft OneDrive
 * Uses Microsoft Graph API with MSAL authentication
 */
import { ConfidentialClientApplication } from '@azure/msal-node';
import { Client } from '@microsoft/microsoft-graph-client';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const TOKEN_PATH = path.join(__dirname, '..', 'onedrive-token.json');

// Microsoft Graph API scopes
const SCOPES = [
  'Files.ReadWrite.All',
  'User.Read',
  'offline_access'
];

// MSAL configuration
let msalConfig = null;
let msalClient = null;
let graphClient = null;
let cachedToken = null;

/**
 * Initialize MSAL configuration from environment variables
 */
function getMsalConfig() {
  if (msalConfig) return msalConfig;

  const clientId = process.env.MICROSOFT_CLIENT_ID;
  const clientSecret = process.env.MICROSOFT_CLIENT_SECRET;
  const tenantId = process.env.MICROSOFT_TENANT_ID || 'common';

  if (!clientId || !clientSecret) {
    return null;
  }

  msalConfig = {
    auth: {
      clientId,
      clientSecret,
      authority: `https://login.microsoftonline.com/${tenantId}`
    }
  };

  return msalConfig;
}

/**
 * Get MSAL client instance
 */
function getMsalClient() {
  if (msalClient) return msalClient;

  const config = getMsalConfig();
  if (!config) return null;

  msalClient = new ConfidentialClientApplication(config);
  return msalClient;
}

/**
 * Check if credentials are configured
 */
export function hasCredentials() {
  return !!(process.env.MICROSOFT_CLIENT_ID && process.env.MICROSOFT_CLIENT_SECRET);
}

/**
 * Check if user is authenticated
 */
export function isAuthenticated() {
  return fs.existsSync(TOKEN_PATH);
}

/**
 * Generate OAuth authorization URL
 */
export function getAuthUrl() {
  if (!hasCredentials()) {
    throw new Error('חסרים פרטי התחברות ל-Microsoft. הגדר MICROSOFT_CLIENT_ID ו-MICROSOFT_CLIENT_SECRET.');
  }

  const clientId = process.env.MICROSOFT_CLIENT_ID;
  const redirectUri = process.env.MICROSOFT_REDIRECT_URI || 'http://localhost:3000/auth/onedrive/callback';
  const tenantId = process.env.MICROSOFT_TENANT_ID || 'common';

  const params = new URLSearchParams({
    client_id: clientId,
    response_type: 'code',
    redirect_uri: redirectUri,
    scope: SCOPES.join(' '),
    response_mode: 'query',
    prompt: 'consent'
  });

  return `https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/authorize?${params.toString()}`;
}

/**
 * Exchange authorization code for tokens
 */
export async function handleAuthCallback(code) {
  const client = getMsalClient();
  if (!client) {
    throw new Error('MSAL client not configured');
  }

  const redirectUri = process.env.MICROSOFT_REDIRECT_URI || 'http://localhost:3000/auth/onedrive/callback';

  const tokenRequest = {
    code,
    scopes: SCOPES,
    redirectUri
  };

  const response = await client.acquireTokenByCode(tokenRequest);

  // Store tokens
  const tokenData = {
    accessToken: response.accessToken,
    refreshToken: response.refreshToken || null,
    expiresOn: response.expiresOn ? response.expiresOn.getTime() : null,
    account: response.account
  };

  fs.writeFileSync(TOKEN_PATH, JSON.stringify(tokenData, null, 2));
  cachedToken = tokenData;
  graphClient = null;

  return tokenData;
}

/**
 * Get valid access token (refresh if needed)
 */
async function getAccessToken() {
  if (!isAuthenticated()) {
    throw new Error('נדרשת אותנטיקציה ל-OneDrive. בקר ב-/auth/onedrive כדי להתחבר.');
  }

  // Load cached token
  if (!cachedToken) {
    cachedToken = JSON.parse(fs.readFileSync(TOKEN_PATH, 'utf-8'));
  }

  // Check if token is expired (with 5 min buffer)
  const isExpired = cachedToken.expiresOn && (cachedToken.expiresOn - 300000) < Date.now();

  if (!isExpired && cachedToken.accessToken) {
    return cachedToken.accessToken;
  }

  // Refresh token
  const client = getMsalClient();
  if (!client || !cachedToken.account) {
    // Can't refresh, need to re-authenticate
    disconnect();
    throw new Error('טוקן פג תוקף. נדרשת אותנטיקציה מחדש.');
  }

  try {
    const response = await client.acquireTokenSilent({
      account: cachedToken.account,
      scopes: SCOPES
    });

    cachedToken.accessToken = response.accessToken;
    cachedToken.expiresOn = response.expiresOn ? response.expiresOn.getTime() : null;
    fs.writeFileSync(TOKEN_PATH, JSON.stringify(cachedToken, null, 2));

    return cachedToken.accessToken;
  } catch (err) {
    console.error('[OneDrive] Error refreshing token:', err.message);
    disconnect();
    throw new Error('טוקן פג תוקף. נדרשת אותנטיקציה מחדש.');
  }
}

/**
 * Initialize Microsoft Graph client
 */
async function getGraphClient() {
  if (graphClient) return graphClient;

  const accessToken = await getAccessToken();

  graphClient = Client.init({
    authProvider: (done) => {
      done(null, accessToken);
    }
  });

  return graphClient;
}

/**
 * Disconnect from OneDrive
 */
export function disconnect() {
  if (fs.existsSync(TOKEN_PATH)) {
    fs.unlinkSync(TOKEN_PATH);
  }
  cachedToken = null;
  graphClient = null;
}

// ==================== Search Operations ====================

/**
 * Search files by name
 * @param {string} query - Search term
 * @param {Object} options - Search options
 */
export async function searchFiles(query, options = {}) {
  const client = await getGraphClient();
  const maxResults = options.maxResults || 50;

  const response = await client
    .api(`/me/drive/search(q='${encodeURIComponent(query)}')`)
    .top(maxResults)
    .select('id,name,file,folder,size,lastModifiedDateTime,webUrl,parentReference')
    .get();

  return (response.value || []).map(formatFileItem);
}

/**
 * Full-text search in file contents using Microsoft Search API
 * @param {string} query - Search term
 */
export async function searchContent(query, maxResults = 50) {
  const client = await getGraphClient();

  const searchRequest = {
    requests: [{
      entityTypes: ['driveItem'],
      query: {
        queryString: query
      },
      from: 0,
      size: maxResults
    }]
  };

  try {
    const response = await client
      .api('/search/query')
      .post(searchRequest);

    const hits = response.value?.[0]?.hitsContainers?.[0]?.hits || [];
    return hits.map(hit => ({
      id: hit.resource.id,
      name: hit.resource.name,
      webUrl: hit.resource.webUrl,
      summary: hit.summary,
      lastModifiedDateTime: hit.resource.lastModifiedDateTime
    }));
  } catch (err) {
    console.error('[OneDrive] Content search error:', err.message);
    // Fallback to regular search if Microsoft Search API fails
    return searchFiles(query, { maxResults });
  }
}

/**
 * Bulk search - search multiple queries in parallel
 * @param {string[]} queries - Array of search terms
 */
export async function bulkSearch(queries, options = {}) {
  const results = await Promise.all(
    queries.map(async (query) => {
      try {
        const files = await searchFiles(query, options);
        return { query, success: true, files };
      } catch (err) {
        return { query, success: false, error: err.message, files: [] };
      }
    })
  );
  return results;
}

// ==================== Read Operations ====================

/**
 * Read file content
 * @param {string} itemId - DriveItem ID
 */
export async function readFile(itemId) {
  const client = await getGraphClient();

  // Get file metadata first
  const metadata = await client
    .api(`/me/drive/items/${itemId}`)
    .select('id,name,file,size,lastModifiedDateTime,webUrl')
    .get();

  const mimeType = metadata.file?.mimeType || 'application/octet-stream';
  const fileName = metadata.name;
  const fileSize = metadata.size;

  // Handle different file types
  if (isTextFile(mimeType, fileName)) {
    const content = await client
      .api(`/me/drive/items/${itemId}/content`)
      .get();

    return {
      name: fileName,
      type: 'text',
      mimeType,
      content: typeof content === 'string' ? content : content.toString()
    };
  }

  // Office documents - try to get content
  if (isOfficeDocument(mimeType)) {
    try {
      // For Office documents, download and extract text
      const content = await client
        .api(`/me/drive/items/${itemId}/content`)
        .get();

      return {
        name: fileName,
        type: getOfficeType(mimeType),
        mimeType,
        content: `[Office Document: ${fileName}] - Content downloaded (${formatSize(fileSize)})`
      };
    } catch {
      return {
        name: fileName,
        type: getOfficeType(mimeType),
        mimeType,
        size: fileSize,
        content: null,
        message: `קובץ Office - לא ניתן לחלץ טקסט אוטומטית`
      };
    }
  }

  // PDF files
  if (mimeType === 'application/pdf') {
    return {
      name: fileName,
      type: 'pdf',
      mimeType,
      size: fileSize,
      content: null,
      message: 'קובץ PDF - לא ניתן לחלץ טקסט אוטומטית'
    };
  }

  // Binary files
  return {
    name: fileName,
    type: 'binary',
    mimeType,
    size: fileSize,
    content: null,
    message: `קובץ בינארי (${mimeType}) - לא ניתן לקרוא תוכן ישירות`
  };
}

/**
 * Read multiple files
 * @param {string[]} itemIds - Array of DriveItem IDs
 */
export async function readMultipleFiles(itemIds) {
  const results = [];

  for (const itemId of itemIds) {
    try {
      const content = await readFile(itemId);
      results.push({ success: true, itemId, ...content });
    } catch (err) {
      results.push({ success: false, itemId, error: err.message });
    }
  }

  return results;
}

/**
 * List folder contents
 * @param {string} folderId - Folder ID (or 'root')
 */
export async function listFolder(folderId = 'root', maxResults = 100) {
  const client = await getGraphClient();

  const path = folderId === 'root'
    ? '/me/drive/root/children'
    : `/me/drive/items/${folderId}/children`;

  const response = await client
    .api(path)
    .top(maxResults)
    .select('id,name,file,folder,size,lastModifiedDateTime,webUrl')
    .orderby('name')
    .get();

  return (response.value || []).map(formatFileItem);
}

/**
 * Get recent files
 */
export async function getRecentFiles(maxResults = 20) {
  const client = await getGraphClient();

  const response = await client
    .api('/me/drive/recent')
    .top(maxResults)
    .get();

  return (response.value || []).map(formatFileItem);
}

/**
 * Get file metadata
 * @param {string} itemId - DriveItem ID
 */
export async function getFileMetadata(itemId) {
  const client = await getGraphClient();

  const response = await client
    .api(`/me/drive/items/${itemId}`)
    .select('id,name,file,folder,size,createdDateTime,lastModifiedDateTime,webUrl,parentReference,createdBy,lastModifiedBy')
    .get();

  return formatFileItem(response);
}

// ==================== Write Operations ====================

/**
 * Create a new file
 * @param {string} name - File name
 * @param {string|Buffer} content - File content
 * @param {string} parentId - Parent folder ID (default: root)
 */
export async function createFile(name, content, parentId = 'root') {
  const client = await getGraphClient();

  const path = parentId === 'root'
    ? `/me/drive/root:/${encodeURIComponent(name)}:/content`
    : `/me/drive/items/${parentId}:/${encodeURIComponent(name)}:/content`;

  const response = await client
    .api(path)
    .put(content);

  return formatFileItem(response);
}

/**
 * Update existing file content
 * @param {string} itemId - DriveItem ID
 * @param {string|Buffer} content - New content
 */
export async function updateFile(itemId, content) {
  const client = await getGraphClient();

  const response = await client
    .api(`/me/drive/items/${itemId}/content`)
    .put(content);

  return formatFileItem(response);
}

/**
 * Delete a file (moves to recycle bin)
 * @param {string} itemId - DriveItem ID
 */
export async function deleteFile(itemId) {
  const client = await getGraphClient();

  await client
    .api(`/me/drive/items/${itemId}`)
    .delete();

  return { success: true, message: 'הקובץ הועבר לסל המיחזור' };
}

/**
 * Create a new folder
 * @param {string} name - Folder name
 * @param {string} parentId - Parent folder ID (default: root)
 */
export async function createFolder(name, parentId = 'root') {
  const client = await getGraphClient();

  const path = parentId === 'root'
    ? '/me/drive/root/children'
    : `/me/drive/items/${parentId}/children`;

  const response = await client
    .api(path)
    .post({
      name,
      folder: {},
      '@microsoft.graph.conflictBehavior': 'rename'
    });

  return formatFileItem(response);
}

// ==================== File Management ====================

/**
 * Copy a file to new location
 * @param {string} itemId - Source item ID
 * @param {string} destFolderId - Destination folder ID
 * @param {string} newName - New name (optional)
 */
export async function copyFile(itemId, destFolderId, newName = null) {
  const client = await getGraphClient();

  const copyBody = {
    parentReference: { id: destFolderId }
  };

  if (newName) {
    copyBody.name = newName;
  }

  const response = await client
    .api(`/me/drive/items/${itemId}/copy`)
    .post(copyBody);

  return { success: true, message: 'הקובץ הועתק בהצלחה', location: response };
}

/**
 * Move a file to new location
 * @param {string} itemId - Item ID to move
 * @param {string} destFolderId - Destination folder ID
 * @param {string} newName - New name (optional)
 */
export async function moveFile(itemId, destFolderId, newName = null) {
  const client = await getGraphClient();

  const updateBody = {
    parentReference: { id: destFolderId }
  };

  if (newName) {
    updateBody.name = newName;
  }

  const response = await client
    .api(`/me/drive/items/${itemId}`)
    .patch(updateBody);

  return formatFileItem(response);
}

/**
 * Create a sharing link for a file
 * @param {string} itemId - DriveItem ID
 * @param {string} type - Link type: 'view' or 'edit'
 * @param {string} scope - Scope: 'anonymous' or 'organization'
 */
export async function shareFile(itemId, type = 'view', scope = 'anonymous') {
  const client = await getGraphClient();

  const response = await client
    .api(`/me/drive/items/${itemId}/createLink`)
    .post({
      type,
      scope
    });

  return {
    success: true,
    link: response.link.webUrl,
    type: response.link.type,
    scope: response.link.scope
  };
}

/**
 * Rename a file or folder
 * @param {string} itemId - DriveItem ID
 * @param {string} newName - New name
 */
export async function renameFile(itemId, newName) {
  const client = await getGraphClient();

  const response = await client
    .api(`/me/drive/items/${itemId}`)
    .patch({ name: newName });

  return formatFileItem(response);
}

// ==================== Advanced Features ====================

/**
 * Get changes since last sync (delta)
 * @param {string} deltaToken - Token from previous delta call
 */
export async function getDelta(deltaToken = null) {
  const client = await getGraphClient();

  let api = client.api('/me/drive/root/delta');

  if (deltaToken) {
    api = client.api(deltaToken);
  }

  const response = await api.get();

  return {
    changes: (response.value || []).map(formatFileItem),
    deltaLink: response['@odata.deltaLink'] || null,
    nextLink: response['@odata.nextLink'] || null
  };
}

/**
 * Analyze document - get metadata and content for analysis
 * @param {string} itemId - DriveItem ID
 */
export async function analyzeDocument(itemId) {
  const client = await getGraphClient();

  // Get detailed metadata
  const metadata = await client
    .api(`/me/drive/items/${itemId}`)
    .select('id,name,file,folder,size,createdDateTime,lastModifiedDateTime,webUrl,parentReference,createdBy,lastModifiedBy,description')
    .get();

  const result = {
    ...formatFileItem(metadata),
    analysis: {
      fileType: metadata.file?.mimeType || 'folder',
      hasContent: false,
      contentPreview: null
    }
  };

  // Try to get content preview for text files
  if (metadata.file && isTextFile(metadata.file.mimeType, metadata.name)) {
    try {
      const content = await readFile(itemId);
      result.analysis.hasContent = true;
      result.analysis.contentPreview = content.content?.substring(0, 1000) || null;
      result.analysis.fullContent = content.content;
    } catch (err) {
      result.analysis.contentError = err.message;
    }
  }

  return result;
}

/**
 * Get file thumbnail/preview URL
 * @param {string} itemId - DriveItem ID
 * @param {string} size - Size: 'small', 'medium', 'large'
 */
export async function getFilePreview(itemId, size = 'medium') {
  const client = await getGraphClient();

  const response = await client
    .api(`/me/drive/items/${itemId}/thumbnails`)
    .get();

  const thumbnails = response.value?.[0];
  if (!thumbnails) {
    return { success: false, message: 'אין תצוגה מקדימה זמינה' };
  }

  const thumbnail = thumbnails[size] || thumbnails.medium || thumbnails.small;
  return {
    success: true,
    url: thumbnail?.url,
    width: thumbnail?.width,
    height: thumbnail?.height
  };
}

/**
 * Get user info
 */
export async function getUserInfo() {
  const client = await getGraphClient();

  const response = await client
    .api('/me')
    .select('displayName,mail,userPrincipalName')
    .get();

  return response;
}

/**
 * Get drive info (quota, etc.)
 */
export async function getDriveInfo() {
  const client = await getGraphClient();

  const response = await client
    .api('/me/drive')
    .select('id,driveType,quota')
    .get();

  return {
    id: response.id,
    type: response.driveType,
    quota: {
      total: response.quota?.total,
      used: response.quota?.used,
      remaining: response.quota?.remaining,
      usedPercentage: response.quota?.total
        ? Math.round((response.quota.used / response.quota.total) * 100)
        : null
    }
  };
}

// ==================== Helper Functions ====================

/**
 * Format DriveItem response to consistent structure
 */
function formatFileItem(item) {
  return {
    id: item.id,
    name: item.name,
    isFolder: !!item.folder,
    mimeType: item.file?.mimeType || (item.folder ? 'folder' : null),
    size: item.size,
    sizeFormatted: formatSize(item.size),
    lastModified: item.lastModifiedDateTime,
    created: item.createdDateTime,
    webUrl: item.webUrl,
    parentId: item.parentReference?.id,
    parentPath: item.parentReference?.path
  };
}

/**
 * Format file size to human readable
 */
function formatSize(bytes) {
  if (!bytes) return null;
  const units = ['B', 'KB', 'MB', 'GB'];
  let size = bytes;
  let unitIndex = 0;
  while (size >= 1024 && unitIndex < units.length - 1) {
    size /= 1024;
    unitIndex++;
  }
  return `${size.toFixed(1)} ${units[unitIndex]}`;
}

/**
 * Check if file is text-based
 */
function isTextFile(mimeType, fileName) {
  if (!mimeType) return false;

  const textMimes = [
    'text/',
    'application/json',
    'application/xml',
    'application/javascript',
    'application/x-javascript',
    'application/typescript'
  ];

  const textExtensions = ['.txt', '.md', '.json', '.xml', '.csv', '.js', '.ts', '.html', '.css', '.yaml', '.yml'];

  if (textMimes.some(prefix => mimeType.startsWith(prefix))) {
    return true;
  }

  if (fileName && textExtensions.some(ext => fileName.toLowerCase().endsWith(ext))) {
    return true;
  }

  return false;
}

/**
 * Check if file is an Office document
 */
function isOfficeDocument(mimeType) {
  const officeMimes = [
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document', // .docx
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', // .xlsx
    'application/vnd.openxmlformats-officedocument.presentationml.presentation', // .pptx
    'application/msword', // .doc
    'application/vnd.ms-excel', // .xls
    'application/vnd.ms-powerpoint' // .ppt
  ];
  return officeMimes.includes(mimeType);
}

/**
 * Get Office document type name
 */
function getOfficeType(mimeType) {
  const types = {
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document': 'Word',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': 'Excel',
    'application/vnd.openxmlformats-officedocument.presentationml.presentation': 'PowerPoint',
    'application/msword': 'Word',
    'application/vnd.ms-excel': 'Excel',
    'application/vnd.ms-powerpoint': 'PowerPoint'
  };
  return types[mimeType] || 'Office';
}

/**
 * Convert MIME type to readable name
 */
export function getMimeTypeName(mimeType) {
  const types = {
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document': 'Word',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': 'Excel',
    'application/vnd.openxmlformats-officedocument.presentationml.presentation': 'PowerPoint',
    'application/pdf': 'PDF',
    'text/plain': 'טקסט',
    'application/json': 'JSON',
    'image/jpeg': 'תמונה JPEG',
    'image/png': 'תמונה PNG',
    'folder': 'תיקייה'
  };
  return types[mimeType] || mimeType;
}
