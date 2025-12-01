/**
 * Google Drive Integration Module
 * מודול לחיבור וקריאה מ-Google Drive
 */
import { google } from 'googleapis';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const CREDENTIALS_PATH = path.join(__dirname, '..', 'google-credentials.json');
const TOKEN_PATH = path.join(__dirname, '..', 'google-token.json');

// Scopes נדרשים
const SCOPES = [
  'https://www.googleapis.com/auth/drive.readonly',
  'https://www.googleapis.com/auth/drive.file'
];

let driveClient = null;
let docsClient = null;

/**
 * בדיקה אם קובץ credentials קיים
 */
export function hasCredentials() {
  return fs.existsSync(CREDENTIALS_PATH);
}

/**
 * אתחול לקוח OAuth2
 */
async function getOAuth2Client() {
  if (!hasCredentials()) {
    return null;
  }

  const credentials = JSON.parse(fs.readFileSync(CREDENTIALS_PATH, 'utf-8'));
  const { client_id, client_secret, redirect_uris } = credentials.installed || credentials.web;

  const oAuth2Client = new google.auth.OAuth2(
    client_id,
    client_secret,
    redirect_uris ? redirect_uris[0] : 'http://localhost:3000/auth/google/callback'
  );

  // בדיקה אם יש טוקן שמור
  if (fs.existsSync(TOKEN_PATH)) {
    const token = JSON.parse(fs.readFileSync(TOKEN_PATH, 'utf-8'));
    oAuth2Client.setCredentials(token);

    // בדיקה אם הטוקן פג תוקף ורענון אוטומטי
    if (token.expiry_date && token.expiry_date < Date.now()) {
      try {
        const { credentials: newCredentials } = await oAuth2Client.refreshAccessToken();
        fs.writeFileSync(TOKEN_PATH, JSON.stringify(newCredentials, null, 2));
        oAuth2Client.setCredentials(newCredentials);
      } catch (err) {
        console.error('[GDrive] Error refreshing token:', err.message);
        // מחיקת טוקן לא תקין
        fs.unlinkSync(TOKEN_PATH);
        return null;
      }
    }

    return oAuth2Client;
  }

  return null;
}

/**
 * יצירת URL לאותנטיקציה
 */
export function getAuthUrl() {
  if (!hasCredentials()) {
    throw new Error('חסר קובץ google-credentials.json. הורד אותו מ-Google Cloud Console.');
  }

  const credentials = JSON.parse(fs.readFileSync(CREDENTIALS_PATH, 'utf-8'));
  const { client_id, client_secret, redirect_uris } = credentials.installed || credentials.web;

  const oAuth2Client = new google.auth.OAuth2(
    client_id,
    client_secret,
    redirect_uris ? redirect_uris[0] : 'http://localhost:3000/auth/google/callback'
  );

  return oAuth2Client.generateAuthUrl({
    access_type: 'offline',
    scope: SCOPES,
    prompt: 'consent'
  });
}

/**
 * שמירת טוקן לאחר אישור
 */
export async function saveAuthToken(code) {
  if (!hasCredentials()) {
    throw new Error('חסר קובץ google-credentials.json');
  }

  const credentials = JSON.parse(fs.readFileSync(CREDENTIALS_PATH, 'utf-8'));
  const { client_id, client_secret, redirect_uris } = credentials.installed || credentials.web;

  const oAuth2Client = new google.auth.OAuth2(
    client_id,
    client_secret,
    redirect_uris ? redirect_uris[0] : 'http://localhost:3000/auth/google/callback'
  );

  const { tokens } = await oAuth2Client.getToken(code);
  fs.writeFileSync(TOKEN_PATH, JSON.stringify(tokens, null, 2));

  // Reset clients to use new token
  driveClient = null;
  docsClient = null;

  return tokens;
}

/**
 * אתחול לקוח Drive
 */
export async function initDriveClient() {
  if (driveClient) return driveClient;

  const auth = await getOAuth2Client();
  if (!auth) {
    throw new Error('נדרשת אותנטיקציה ל-Google Drive. בקר ב-/auth/google כדי להתחבר.');
  }

  driveClient = google.drive({ version: 'v3', auth });
  docsClient = google.docs({ version: 'v1', auth });
  return driveClient;
}

/**
 * בדיקה אם יש אותנטיקציה
 */
export function isAuthenticated() {
  return fs.existsSync(TOKEN_PATH);
}

/**
 * ניתוק מ-Google Drive
 */
export function disconnect() {
  if (fs.existsSync(TOKEN_PATH)) {
    fs.unlinkSync(TOKEN_PATH);
  }
  driveClient = null;
  docsClient = null;
}

/**
 * חיפוש קבצים לפי שם
 * @param {string} query - מילת חיפוש
 * @param {string} mimeType - סוג קובץ (אופציונלי)
 * @param {number} maxResults - מקסימום תוצאות
 */
export async function searchFiles(query, mimeType = null, maxResults = 50) {
  const drive = await initDriveClient();

  // בניית שאילתת חיפוש
  let q = `name contains '${query.replace(/'/g, "\\'")}' and trashed = false`;
  if (mimeType) {
    q += ` and mimeType = '${mimeType}'`;
  }

  const response = await drive.files.list({
    q,
    pageSize: maxResults,
    fields: 'files(id, name, mimeType, modifiedTime, size, webViewLink, parents)',
    orderBy: 'modifiedTime desc'
  });

  return response.data.files || [];
}

/**
 * חיפוש בתוכן הקבצים (Full-text search)
 * @param {string} query - מילת חיפוש בתוכן
 */
export async function searchFileContent(query, maxResults = 50) {
  const drive = await initDriveClient();

  const response = await drive.files.list({
    q: `fullText contains '${query.replace(/'/g, "\\'")}' and trashed = false`,
    pageSize: maxResults,
    fields: 'files(id, name, mimeType, modifiedTime, webViewLink)',
    orderBy: 'modifiedTime desc'
  });

  return response.data.files || [];
}

/**
 * קבלת רשימת קבצים מתיקייה
 * @param {string} folderId - מזהה תיקייה (או 'root')
 */
export async function listFilesInFolder(folderId = 'root', maxResults = 100) {
  const drive = await initDriveClient();

  const response = await drive.files.list({
    q: `'${folderId}' in parents and trashed = false`,
    pageSize: maxResults,
    fields: 'files(id, name, mimeType, modifiedTime, size, webViewLink)',
    orderBy: 'name'
  });

  return response.data.files || [];
}

/**
 * קריאת תוכן קובץ
 * @param {string} fileId - מזהה הקובץ
 */
export async function readFileContent(fileId) {
  const drive = await initDriveClient();

  // קבלת מידע על הקובץ
  const fileInfo = await drive.files.get({
    fileId,
    fields: 'name, mimeType, size'
  });

  const mimeType = fileInfo.data.mimeType;
  const fileName = fileInfo.data.name;
  const fileSize = fileInfo.data.size;

  // Google Docs - ייצוא כטקסט
  if (mimeType === 'application/vnd.google-apps.document') {
    const response = await drive.files.export({
      fileId,
      mimeType: 'text/plain'
    });
    return {
      name: fileName,
      type: 'google-doc',
      mimeType,
      content: response.data
    };
  }

  // Google Sheets - ייצוא כ-CSV
  if (mimeType === 'application/vnd.google-apps.spreadsheet') {
    const response = await drive.files.export({
      fileId,
      mimeType: 'text/csv'
    });
    return {
      name: fileName,
      type: 'google-sheet',
      mimeType,
      content: response.data
    };
  }

  // Google Slides - ייצוא כטקסט
  if (mimeType === 'application/vnd.google-apps.presentation') {
    const response = await drive.files.export({
      fileId,
      mimeType: 'text/plain'
    });
    return {
      name: fileName,
      type: 'google-slides',
      mimeType,
      content: response.data
    };
  }

  // קבצי טקסט רגילים
  if (mimeType.startsWith('text/') || mimeType === 'application/json' ||
      mimeType === 'application/xml' || mimeType.includes('javascript')) {
    const response = await drive.files.get({
      fileId,
      alt: 'media'
    });
    return {
      name: fileName,
      type: 'text',
      mimeType,
      content: typeof response.data === 'string' ? response.data : JSON.stringify(response.data)
    };
  }

  // PDF - ניתן לקרוא כטקסט אם Google מאפשר
  if (mimeType === 'application/pdf') {
    try {
      const response = await drive.files.export({
        fileId,
        mimeType: 'text/plain'
      });
      return {
        name: fileName,
        type: 'pdf',
        mimeType,
        content: response.data
      };
    } catch {
      // אם לא ניתן לייצא כטקסט
      return {
        name: fileName,
        type: 'pdf',
        mimeType,
        content: null,
        message: 'קובץ PDF - לא ניתן לחלץ טקסט אוטומטית'
      };
    }
  }

  // קבצים בינאריים אחרים - מחזירים מידע בלבד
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
 * קריאת קבצים מרובים
 * @param {string[]} fileIds - מערך מזהי קבצים
 */
export async function readMultipleFiles(fileIds) {
  const results = [];

  for (const fileId of fileIds) {
    try {
      const content = await readFileContent(fileId);
      results.push({ success: true, fileId, ...content });
    } catch (err) {
      results.push({ success: false, fileId, error: err.message });
    }
  }

  return results;
}

/**
 * קבלת קבצים אחרונים
 */
export async function getRecentFiles(maxResults = 20) {
  const drive = await initDriveClient();

  const response = await drive.files.list({
    pageSize: maxResults,
    fields: 'files(id, name, mimeType, modifiedTime, webViewLink)',
    orderBy: 'modifiedTime desc',
    q: 'trashed = false'
  });

  return response.data.files || [];
}

/**
 * חיפוש תיקיות
 */
export async function searchFolders(query) {
  const drive = await initDriveClient();

  const response = await drive.files.list({
    q: `name contains '${query.replace(/'/g, "\\'")}' and mimeType = 'application/vnd.google-apps.folder' and trashed = false`,
    fields: 'files(id, name, modifiedTime)',
    orderBy: 'name'
  });

  return response.data.files || [];
}

/**
 * קבלת מידע על קובץ ספציפי
 */
export async function getFileInfo(fileId) {
  const drive = await initDriveClient();

  const response = await drive.files.get({
    fileId,
    fields: 'id, name, mimeType, size, modifiedTime, createdTime, webViewLink, parents, description'
  });

  return response.data;
}

/**
 * המרת MIME type לשם קריא
 */
export function getMimeTypeName(mimeType) {
  const types = {
    'application/vnd.google-apps.document': 'Google Doc',
    'application/vnd.google-apps.spreadsheet': 'Google Sheet',
    'application/vnd.google-apps.presentation': 'Google Slides',
    'application/vnd.google-apps.folder': 'תיקייה',
    'application/pdf': 'PDF',
    'text/plain': 'טקסט',
    'application/json': 'JSON',
    'image/jpeg': 'תמונה JPEG',
    'image/png': 'תמונה PNG'
  };
  return types[mimeType] || mimeType;
}
