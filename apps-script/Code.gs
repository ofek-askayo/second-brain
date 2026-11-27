/**
 * Second Brain – capture backend (Google Apps Script web app).
 *
 * The phone app POSTs a recording here. This script:
 *   1. saves the audio (WAV) to the Inbox folder in Drive,
 *   2. asks Gemini for a transcript + short title,
 *   3. saves the transcript as a Google Doc next to the audio.
 * If Gemini fails, the doc is created as "⏳ ממתין לתמלול" and retryPending()
 * (hourly trigger, created by setup()) tries again.
 *
 * Nothing personal lives in this file. Everything is in Script Properties
 * (Project Settings → Script properties):
 *   SECRET            – any long random string; the phone app sends it with each upload
 *   GEMINI_API_KEY    – from Google AI Studio
 *   INBOX_FOLDER_ID   – the Drive folder that receives recordings
 *   GEMINI_MODEL      – optional, default below
 */

const DEFAULT_MODEL = 'gemini-3.8-flash';
const PENDING_PREFIX = '⏳ ';
const TZ = 'Asia/Jerusalem';

function prop_(name, fallback) {
  const v = PropertiesService.getScriptProperties().getProperty(name);
  if (!v && fallback === undefined) throw new Error('Missing script property: ' + name);
  return v || fallback;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** Health check: open the web app URL in a browser to see {"ok":true}. */
function doGet() {
  return json_({ ok: true, service: 'second-brain-capture' });
}

/**
 * Body (sent as text/plain to avoid a CORS preflight):
 * { secret, id, recordedAt (ISO), durationMs, mimeType, audio (base64) }
 */
function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.secret !== prop_('SECRET')) return json_({ ok: false, error: 'unauthorized' });
    if (!body.audio) return json_({ ok: false, error: 'no audio' });

    // Idempotent: if this recording id was already saved (a retry from the phone), don't duplicate it.
    const folder = DriveApp.getFolderById(prop_('INBOX_FOLDER_ID'));
    const recId = String(body.id || '').replace(/[^\w-]/g, '');
    if (recId && folder.searchFiles(`fullText contains 'recId-${recId}'`).hasNext()) return json_({ ok: true, duplicate: true });

    const when = body.recordedAt ? new Date(body.recordedAt) : new Date();
    const stamp = Utilities.formatDate(when, TZ, 'yyyy-MM-dd HH:mm');
    const mime = body.mimeType || 'audio/wav';
    const ext = mime.includes('wav') ? 'wav' : mime.includes('ogg') ? 'ogg' : mime.includes('mp4') ? 'm4a' : 'webm';

    const audioBlob = Utilities.newBlob(Utilities.base64Decode(body.audio), mime, `${stamp}.${ext}`);
    const audioFile = folder.createFile(audioBlob);
    if (recId) audioFile.setDescription(`recId-${recId}`);

    const result = transcribe_(audioBlob);
    const doc = createNoteDoc_(folder, stamp, result, audioFile, body.durationMs);
    return json_({ ok: true, title: result.title || '', transcribed: !result.error, docId: doc.getId() });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

/** Returns { title, transcript } or { error }. */
function transcribe_(audioBlob) {
  const model = prop_('GEMINI_MODEL', DEFAULT_MODEL);
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent`;
  const prompt =
    'תמלל את ההקלטה מילה במילה בעברית. מונחים טכניים שנאמרו באנגלית כתוב באנגלית. ' +
    'אל תסכם ואל תוסיף דבר. חלק לפסקאות לפי מעברי נושא. ' +
    'בנוסף תן כותרת קצרה (2–6 מילים בעברית) שמתארת את התוכן. אם אי אפשר להבין את התוכן, החזר כותרת ריקה. ' +
    'החזר JSON בלבד: {"title": "...", "transcript": "..."}';
  const payload = {
    contents: [{ parts: [
      { text: prompt },
      { inline_data: { mime_type: audioBlob.getContentType(), data: Utilities.base64Encode(audioBlob.getBytes()) } },
    ] }],
    generationConfig: { responseMimeType: 'application/json', temperature: 0 },
  };
  try {
    // Busy (429/5xx) is usually brief: try a few times before leaving it for the hourly retry.
    let res;
    for (const wait of [0, 3000, 8000, 15000]) {
      if (wait) Utilities.sleep(wait);
      res = UrlFetchApp.fetch(url, {
        method: 'post',
        contentType: 'application/json',
        headers: { 'x-goog-api-key': prop_('GEMINI_API_KEY') },
        payload: JSON.stringify(payload),
        muteHttpExceptions: true,
      });
      const code = res.getResponseCode();
      if (code !== 429 && code < 500) break;
    }
    if (res.getResponseCode() !== 200) return { error: `Gemini ${res.getResponseCode()}: ${res.getContentText().slice(0, 300)}` };
    const text = JSON.parse(res.getContentText()).candidates[0].content.parts.map(p => p.text || '').join('');
    const out = JSON.parse(text);
    return { title: (out.title || '').trim(), transcript: (out.transcript || '').trim() };
  } catch (err) {
    return { error: String(err && err.message || err) };
  }
}

function createNoteDoc_(folder, stamp, result, audioFile, durationMs) {
  const name = result.error ? `${PENDING_PREFIX}${stamp}` : result.title ? `${stamp} – ${result.title}` : stamp;
  const doc = DocumentApp.create(name);
  writeBody_(doc, stamp, result, audioFile, durationMs);
  DriveApp.getFileById(doc.getId()).moveTo(folder);
  return doc;
}

function writeBody_(doc, stamp, result, audioFile, durationMs) {
  const body = doc.getBody();
  body.clear();
  const mins = durationMs ? ` · ${Math.floor(durationMs / 60000)}:${String(Math.floor(durationMs / 1000) % 60).padStart(2, '0')}` : '';
  body.appendParagraph(result.title || 'הקלטה').setHeading(DocumentApp.ParagraphHeading.HEADING1);
  body.appendParagraph(`${stamp}${mins} | הקלטה קולית`);
  const link = body.appendParagraph('🎧 קובץ השמע');
  link.setLinkUrl(audioFile.getUrl());
  body.appendParagraph(`audioId: ${audioFile.getId()}`).setForegroundColor('#999999');
  if (result.error) {
    body.appendParagraph('⏳ ממתין לתמלול. הניסיון הבא אוטומטי.');
    body.appendParagraph(result.error).setForegroundColor('#999999');
  } else {
    body.appendParagraph('תמליל').setHeading(DocumentApp.ParagraphHeading.HEADING2);
    result.transcript.split(/\n\s*\n/).forEach(p => body.appendParagraph(p));
  }
  doc.saveAndClose();
}

/** Hourly: retry transcription for docs still marked ⏳. */
function retryPending() {
  const folder = DriveApp.getFolderById(prop_('INBOX_FOLDER_ID'));
  const files = folder.searchFiles(`title contains '${PENDING_PREFIX.trim()}' and mimeType = 'application/vnd.google-apps.document'`);
  while (files.hasNext()) {
    const f = files.next();
    const doc = DocumentApp.openById(f.getId());
    const m = doc.getBody().getText().match(/audioId: (\S+)/);
    if (!m) continue;
    const audioFile = DriveApp.getFileById(m[1]);
    const result = transcribe_(audioFile.getBlob());
    if (result.error) continue;
    const stamp = f.getName().replace(PENDING_PREFIX, '');
    writeBody_(doc, stamp, result, audioFile, null);
    f.setName(result.title ? `${stamp} – ${result.title}` : stamp);
  }
}

/** Run once from the editor: checks the properties and creates the hourly retry trigger. */
function setup() {
  ['SECRET', 'GEMINI_API_KEY', 'INBOX_FOLDER_ID'].forEach(n => prop_(n));
  DriveApp.getFolderById(prop_('INBOX_FOLDER_ID')).getName();
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'retryPending').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('retryPending').timeBased().everyHours(1).create();
  Logger.log('OK – properties found, inbox reachable, hourly retry trigger created.');
}

/** Run once from the editor after setup(): checks that the Gemini key and model work. */
function testGemini() {
  const res = UrlFetchApp.fetch(
    `https://generativelanguage.googleapis.com/v1beta/models/${prop_('GEMINI_MODEL', DEFAULT_MODEL)}:generateContent`,
    { method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': prop_('GEMINI_API_KEY') },
      payload: JSON.stringify({ contents: [{ parts: [{ text: 'ענה במילה אחת: שלום' }] }] }), muteHttpExceptions: true });
  Logger.log(res.getResponseCode() + ' ' + res.getContentText().slice(0, 300));
}
