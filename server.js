import express from 'express';
import cors from 'cors';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import multer from 'multer';
import ffmpeg from 'fluent-ffmpeg';
import { GoogleSpreadsheet } from 'google-spreadsheet';
import { JWT } from 'google-auth-library';
import dotenv from 'dotenv';

dotenv.config();

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
const PORT = process.env.PORT || 3001;
const UPLOADS_DIR = path.join(__dirname, 'uploads');
const SHEET_ID = process.env.GOOGLE_SHEET_ID || '1wnwwMEpN5y4b8CHzCVjg78cNWXWIGe8d9dRVDcejXpY';
const SHEET_TAB = (process.env.GOOGLE_SHEET_TAB || 'Production Audio').trim().toLowerCase();

if (!fs.existsSync(UPLOADS_DIR)) {
  fs.mkdirSync(UPLOADS_DIR, { recursive: true });
}

app.use(cors());
app.use(express.json());

const storage = multer.diskStorage({
  destination: (_req, _file, cb) => cb(null, UPLOADS_DIR),
  filename: (_req, file, cb) => cb(null, `${Date.now()}-${file.originalname}`)
});
const upload = multer({ storage });

const cleanStr = (val) => String(val ?? '').trim().replace(/\s+/g, ' ').toLowerCase();

const isPortalClosed = (row) => {
  const access = cleanStr(row.get('Portal Access'));
  return access === 'closed' || access === 'close' || access === 'disabled' || access === 'false';
};

/** Authenticate and load the configured Production tab from the V2 Google Sheet. */
const getSheet = async () => {
  if (!process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL || !process.env.GOOGLE_PRIVATE_KEY) {
    console.warn('Google Sheets credentials missing in .env. Running in mock mode.');
    return null;
  }

  const auth = new JWT({
    email: process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL,
    key: process.env.GOOGLE_PRIVATE_KEY.replace(/\\n/g, '\n'),
    scopes: ['https://www.googleapis.com/auth/spreadsheets'],
  });

  const doc = new GoogleSpreadsheet(SHEET_ID, auth);
  await doc.loadInfo();

  for (let i = 0; i < doc.sheetCount; i++) {
    const s = doc.sheetsByIndex[i];
    if (s.title.trim().toLowerCase() === SHEET_TAB) {
      return s;
    }
  }

  throw new Error(`Tab '${process.env.GOOGLE_SHEET_TAB || 'Production Audio'}' not found in spreadsheet ${SHEET_ID}`);
};

const findUserRows = (rows, email, language = null, name = null) => {
  const targetEmail = cleanStr(email);
  const targetLang = language ? cleanStr(language) : null;
  const targetName = name ? cleanStr(name) : null;

  const matches = rows.filter((r) => {
    const rEmail = cleanStr(r.get('Email ID'));
    if (!rEmail || rEmail !== targetEmail) return false;
    if (targetLang) {
      const rLang = cleanStr(r.get('Language') || 'Not Assigned');
      if (rLang !== targetLang) return false;
    }
    return true;
  });

  if (!targetName) return matches;

  // Match contributor strictly by Name when multiple contributors share one vendor email
  const exactMatches = matches.filter((r) => cleanStr(r.get('Name')) === targetName);
  if (exactMatches.length > 0) return exactMatches;

  if (matches.length === 1) {
    const rName = cleanStr(matches[0].get('Name'));
    if (rName && (rName.includes(targetName) || targetName.includes(rName))) {
      return matches;
    }
  }

  return [];
};

const safeUnlink = (filePath) => {
  if (filePath && fs.existsSync(filePath)) {
    try { fs.unlinkSync(filePath); } catch (_) { /* ignore cleanup errors */ }
  }
};

// Health check for Render and uptime monitors
app.get('/', (_req, res) => {
  res.json({ ok: true, service: 'Project Dhwani V2 Portal Backend' });
});

app.get('/api/health', (_req, res) => {
  res.json({
    ok: true,
    sheetId: SHEET_ID,
    sheetTab: process.env.GOOGLE_SHEET_TAB || 'Production Audio',
    hasCredentials: Boolean(process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL && process.env.GOOGLE_PRIVATE_KEY),
    hasGasUrl: Boolean(process.env.GOOGLE_APPS_SCRIPT_URL),
    queueLength: uploadQueue.length,
    isProcessingQueue,
  });
});

// 1. Login Endpoint (also used by 15s polling to refresh chunk statuses & portal lock)
app.post('/api/login', async (req, res) => {
  const { name, email } = req.body;
  if (!name || !email) {
    return res.status(400).json({ error: 'Name and email are required.' });
  }

  try {
    const sheet = await getSheet();
    if (!sheet) {
      return res.json({
        success: true,
        user: { name, email },
        profiles: [{
          language: 'Marathi (Mock)',
          portalAccess: 'Open',
          chunks: []
        }]
      });
    }

    const rows = await sheet.getRows();
    const userRows = findUserRows(rows, email, null, name);

    if (userRows.length === 0) {
      const emailOnlyMatches = findUserRows(rows, email);
      return res.status(401).json({
        error: emailOnlyMatches.length > 0
          ? 'Name did not match our approved record for this email. Please enter your exact registered Full Name.'
          : 'Your email is not in the approved V2 production list. Please contact Team YantraQ AI.'
      });
    }

    const activeRows = userRows.filter((r) => !isPortalClosed(r));
    if (activeRows.length === 0) {
      return res.status(403).json({
        portalClosed: true,
        error: 'Your production portal access has been closed by the administrator. Please contact Team YantraQ AI on WhatsApp if needed.'
      });
    }

    // V2 enforces one language per contributor; keep array shape for compatibility
    const row = activeRows[0];
    let maxChunk = 0;
    sheet.headerValues.forEach((h) => {
      const match = String(h).match(/^Audio (\d+)$/);
      if (match) {
        maxChunk = Math.max(maxChunk, parseInt(match[1], 10));
      }
    });

    const chunks = [];
    for (let i = 1; i <= maxChunk; i++) {
      const audioVal = row.get(`Audio ${i}`);
      const statusVal = row.get(`Audio ${i} Status`);
      const feedbackVal = row.get(`Audio ${i} Feedback`);

      if (audioVal || statusVal) {
        chunks.push({
          index: i,
          link: typeof audioVal === 'string'
            ? audioVal.replace('=HYPERLINK("', '').replace('", "Listen")', '')
            : audioVal,
          status: statusVal || null,
          feedback: feedbackVal || null,
        });
      }
    }

    return res.json({
      success: true,
      user: {
        name: row.get('Name') || name,
        email: email.trim(),
      },
      profiles: [{
        language: row.get('Language') || 'Not Assigned',
        portalAccess: row.get('Portal Access') || 'Open',
        chunks,
      }]
    });
  } catch (error) {
    console.error('Login error:', error);
    return res.status(500).json({ error: 'Server error during login.' });
  }
});

// Single-worker queue to prevent OOM crashes on Render from concurrent ffmpeg/base64 runs
const uploadQueue = [];
let isProcessingQueue = false;

const uploadWavToDrive = async (outputPath) => {
  const gasUrl = process.env.GOOGLE_APPS_SCRIPT_URL;
  if (!gasUrl) {
    throw new Error('GOOGLE_APPS_SCRIPT_URL is not configured in environment variables.');
  }

  const fileBuffer = fs.readFileSync(outputPath);
  const base64Audio = fileBuffer.toString('base64');

  const controller = new AbortController();
  const timeoutId = setTimeout(() => controller.abort(), 240000); // 4-minute timeout

  try {
    const gasResponse = await fetch(gasUrl, {
      method: 'POST',
      body: JSON.stringify({
        filename: path.basename(outputPath),
        base64Audio,
      }),
      signal: controller.signal,
    });
    const gasData = await gasResponse.json();
    if (!gasData.success) {
      throw new Error(gasData.error || 'Failed to upload audio to Google Drive via Apps Script');
    }
    return gasData.url || 'URL_NOT_RETURNED';
  } catch (err) {
    if (err.name === 'AbortError') {
      throw new Error('Google Apps Script upload timed out after 4 minutes');
    }
    throw err;
  } finally {
    clearTimeout(timeoutId);
  }
};

const writeChunkToSheet = async (task, driveUrl) => {
  let retries = 3;
  while (retries > 0) {
    try {
      const sheet = await getSheet();
      if (!sheet) return;

      await sheet.loadHeaderRow();
      const headerValues = [...sheet.headerValues];
      const requiredHeaders = [
        `Audio ${task.chunkIndex}`,
        `Audio ${task.chunkIndex} Status`,
        `Audio ${task.chunkIndex} Feedback`,
      ];

      let headersChanged = false;
      for (const header of requiredHeaders) {
        if (!headerValues.includes(header)) {
          headerValues.push(header);
          headersChanged = true;
        }
      }

      if (headersChanged) {
        // Ensure grid has enough columns before writing new Audio 26+ headers
        if (headerValues.length > sheet.columnCount) {
          await sheet.resize({ rowCount: sheet.rowCount, columnCount: headerValues.length + 6 });
        }
        await sheet.setHeaderRow(headerValues);
      }

      const rows = await sheet.getRows();
      const userRows = findUserRows(rows, task.email, task.language, task.name);

      if (userRows.length === 0) {
        console.error(`User row not found in sheet for ${task.name || 'unknown'} <${task.email}> (${task.language})`);
        return;
      }

      for (const userRow of userRows) {
        if (isPortalClosed(userRow)) {
          console.warn(`Skipped sheet write because portal was closed for ${task.name || task.email}`);
          continue;
        }
        userRow.set(`Audio ${task.chunkIndex}`, driveUrl);
        userRow.set(`Audio ${task.chunkIndex} Status`, 'In Review');
        userRow.set(`Audio ${task.chunkIndex} Feedback`, '');
        await userRow.save();
      }
      console.log(`Saved Audio ${task.chunkIndex} to sheet for ${task.name || task.email} (${task.language}).`);
      return;
    } catch (sheetErr) {
      retries--;
      console.error(`Sheet update failed (retries left: ${retries}):`, sheetErr);
      if (retries === 0) throw sheetErr;
      await new Promise((r) => setTimeout(r, 3000));
    }
  }
};

const processUploadQueue = async () => {
  if (isProcessingQueue || uploadQueue.length === 0) return;
  isProcessingQueue = true;

  const task = uploadQueue.shift();
  try {
    await new Promise((resolve) => {
      let isResolved = false;
      const timeout = setTimeout(() => {
        if (!isResolved) {
          isResolved = true;
          console.error(`FFmpeg timed out after 3 minutes for ${task.filePath}`);
          safeUnlink(task.filePath);
          safeUnlink(task.outputPath);
          resolve();
        }
      }, 180000);

      ffmpeg(task.filePath)
        .toFormat('wav')
        .audioChannels(1)
        .audioFrequency(44100)
        .audioCodec('pcm_s16le')
        .on('end', async () => {
          if (isResolved) return;
          isResolved = true;
          clearTimeout(timeout);
          safeUnlink(task.filePath);

          try {
            const driveUrl = await uploadWavToDrive(task.outputPath);
            safeUnlink(task.outputPath);
            await writeChunkToSheet(task, driveUrl);
          } catch (err) {
            console.error('Background upload/sheet error:', err);
            safeUnlink(task.outputPath);
          }
          resolve();
        })
        .on('error', (err) => {
          if (isResolved) return;
          isResolved = true;
          clearTimeout(timeout);
          console.error('FFmpeg conversion error:', err);
          safeUnlink(task.filePath);
          safeUnlink(task.outputPath);
          resolve();
        })
        .save(task.outputPath);
    });
  } catch (err) {
    console.error('Queue task error:', err);
  }

  isProcessingQueue = false;
  processUploadQueue();
};

// 2. Upload Audio Chunk (Supports continuous 1..24+ chunks & rework re-uploads)
app.post('/api/upload-audio', upload.single('audio'), async (req, res) => {
  const { name, email, chunkIndex, language } = req.body;
  const file = req.file;

  if (!email || !chunkIndex || !language || !file) {
    safeUnlink(file?.path);
    return res.status(400).json({ error: 'Email, chunkIndex, language, and audio file are required.' });
  }

  const parsedChunk = parseInt(chunkIndex, 10);
  if (Number.isNaN(parsedChunk) || parsedChunk < 1) {
    safeUnlink(file.path);
    return res.status(400).json({ error: 'Invalid chunkIndex.' });
  }

  try {
    const sheet = await getSheet();
    if (sheet) {
      const rows = await sheet.getRows();
      const userRows = findUserRows(rows, email, language, name);
      if (userRows.length === 0) {
        safeUnlink(file.path);
        return res.status(401).json({ error: 'Contributor record not found in Production Audio sheet.' });
      }
      if (userRows.every(isPortalClosed)) {
        safeUnlink(file.path);
        return res.status(403).json({
          portalClosed: true,
          error: 'Your production portal access has been closed by the administrator.'
        });
      }
    }
  } catch (err) {
    console.error('Pre-upload sheet check failed:', err);
    // Proceed only if transient; keep queue resilient
  }

  const safeName = cleanStr(name || email).replace(/[^a-zA-Z0-9]/g, '_');
  const safeLang = language.replace(/[^a-zA-Z0-9]/g, '_');
  const outputFilename = `${Date.now()}-${safeName}-${safeLang}-chunk${parsedChunk}.wav`;
  const outputPath = path.join(UPLOADS_DIR, outputFilename);

  // Respond immediately to prevent Render HTTP timeout while FFmpeg/Drive runs in queue
  res.json({
    success: true,
    message: 'Audio uploaded successfully. Processing in background...',
    status: 'Processing',
  });

  uploadQueue.push({
    name: name ? name.trim() : '',
    email: email.trim(),
    chunkIndex: parsedChunk,
    language: language.trim(),
    filePath: file.path,
    outputPath,
  });

  processUploadQueue();
});

app.listen(PORT, '0.0.0.0', () => {
  console.log(`Dhwani V2 Backend running on port ${PORT}`);
  console.log(`Target Sheet: ${SHEET_ID} (Tab: ${process.env.GOOGLE_SHEET_TAB || 'Production Audio'})`);
});
