import 'dotenv/config';
import express from 'express';
import path from 'path';
import { fileURLToPath } from 'url';
import { runAgent, getOutputFiles, getOutputDir, closeBrowser } from './agent.js';
import {
  getAuthUrl,
  handleAuthCallback,
  isAuthenticated,
  disconnect
} from './gdrive.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const app = express();
const PORT = process.env.PORT || 3000;

// Store conversation history per session (simple in-memory storage)
const sessions = new Map();

// Middleware
app.use(express.json());
app.use(express.static(path.join(__dirname, '..', 'public')));

// Serve screenshots
app.use('/screenshots', express.static(path.join(getOutputDir(), 'screenshots')));

// Chat endpoint
app.post('/chat', async (req, res) => {
  try {
    const { query, sessionId = 'default' } = req.body;

    if (!query || typeof query !== 'string') {
      return res.status(400).json({ error: 'נדרשת שאילתה' });
    }

    console.log(`\n[${new Date().toISOString()}] שאילתה: ${query}`);

    // Get or create session
    let conversationHistory = sessions.get(sessionId) || [];

    const result = await runAgent(query, conversationHistory);

    // Update session with new history
    if (result.conversationHistory) {
      sessions.set(sessionId, result.conversationHistory);
    }

    console.log(`[${new Date().toISOString()}] הושלם עם ${result.toolCalls.length} קריאות כלים`);

    res.json({
      response: result.response,
      toolCalls: result.toolCalls,
      question: result.question
    });
  } catch (error) {
    console.error('שגיאה:', error);
    res.status(500).json({ error: error.message });
  }
});

// List files endpoint
app.get('/files', async (req, res) => {
  try {
    const files = await getOutputFiles();
    res.json(files);
  } catch (error) {
    res.status(500).json({ error: error.message });
  }
});

// Download file endpoint - handle nested paths like screenshots/
app.get('/download/*', async (req, res) => {
  try {
    const filename = decodeURIComponent(req.params[0]);
    // Allow Hebrew characters in filenames
    const sanitized = filename.replace(/[^\u0590-\u05FFa-zA-Z0-9._\s\/-]/g, '_');
    const filePath = path.join(getOutputDir(), sanitized);

    // Set proper headers for Hebrew filename download
    const downloadName = path.basename(sanitized);
    res.setHeader('Content-Disposition', `attachment; filename*=UTF-8''${encodeURIComponent(downloadName)}`);

    res.download(filePath, downloadName, (err) => {
      if (err && !res.headersSent) {
        res.status(404).json({ error: 'הקובץ לא נמצא' });
      }
    });
  } catch (error) {
    res.status(500).json({ error: error.message });
  }
});

// Clear session endpoint
app.post('/clear-session', (req, res) => {
  const { sessionId = 'default' } = req.body;
  sessions.delete(sessionId);
  res.json({ success: true, message: 'ההיסטוריה נמחקה' });
});

// === Google Drive OAuth Routes ===

// Check Google Drive connection status
app.get('/auth/gdrive/status', (req, res) => {
  res.json({
    connected: isAuthenticated(),
    configured: !!(process.env.GOOGLE_CLIENT_ID && process.env.GOOGLE_CLIENT_SECRET)
  });
});

// Start OAuth flow - redirect to Google
app.get('/auth/gdrive', (req, res) => {
  try {
    const authUrl = getAuthUrl();
    res.redirect(authUrl);
  } catch (error) {
    console.error('OAuth error:', error);
    res.redirect('/?error=' + encodeURIComponent('שגיאה בהתחברות ל-Google Drive: ' + error.message));
  }
});

// OAuth callback - handle Google's response
app.get('/auth/gdrive/callback', async (req, res) => {
  try {
    const { code, error } = req.query;

    if (error) {
      console.error('OAuth denied:', error);
      return res.redirect('/?error=' + encodeURIComponent('הגישה ל-Google Drive נדחתה'));
    }

    if (!code) {
      return res.redirect('/?error=' + encodeURIComponent('לא התקבל קוד אימות'));
    }

    await handleAuthCallback(code);
    console.log('Google Drive connected successfully');
    res.redirect('/?gdrive=connected');
  } catch (error) {
    console.error('OAuth callback error:', error);
    res.redirect('/?error=' + encodeURIComponent('שגיאה בהתחברות: ' + error.message));
  }
});

// Disconnect from Google Drive
app.post('/auth/gdrive/disconnect', (req, res) => {
  try {
    disconnect();
    res.json({ success: true, message: 'התנתקת מ-Google Drive' });
  } catch (error) {
    res.status(500).json({ error: error.message });
  }
});

// Cleanup on shutdown
process.on('SIGINT', async () => {
  console.log('\nסוגר את הדפדפן...');
  await closeBrowser();
  process.exit(0);
});

process.on('SIGTERM', async () => {
  await closeBrowser();
  process.exit(0);
});

// Start server
app.listen(PORT, () => {
  console.log(`
╔═══════════════════════════════════════════════════╗
║                                                   ║
║         סוכן איסוף מידע - Web Scraper             ║
║                                                   ║
╠═══════════════════════════════════════════════════╣
║                                                   ║
║   השרת פועל בכתובת:                               ║
║   http://localhost:${PORT}                             ║
║                                                   ║
║   פקודות:                                         ║
║   • Ctrl+C לסגירה                                 ║
║                                                   ║
╚═══════════════════════════════════════════════════╝
  `);
});
