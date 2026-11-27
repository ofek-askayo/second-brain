/**
 * Second Brain – capture backend (Google Apps Script web app).
 *
 * The phone app POSTs a recording here. This script:
 *   1. saves the audio (WAV) to the Inbox folder in Drive,
 *   2. asks Gemini for a transcript + short title,
 *   3. saves the transcript as a Google Doc next to the audio.
 * The upload only saves the audio and a "⏳" doc and answers at once; a one-off trigger
 * ~10 s later fills in the transcript. If Gemini is busy, the hourly retryPending()
 * (created by setup()) tries again.
 *
 * Nothing personal lives in this file. Everything is in Script Properties
 * (Project Settings → Script properties):
 *   SECRET            – any long random string; the phone app sends it with each upload
 *   GEMINI_API_KEY    – from Google AI Studio
 *   INBOX_FOLDER_ID   – the Drive folder that receives recordings
 *   GEMINI_MODEL      – optional, default below; other Flash models are tried if it is busy
 *   IDEAS_FILE_ID     – the ideas.json file (05_System) that the brain view reads
 */

const DEFAULT_MODEL = 'gemini-3.8-flash';
const PENDING_PREFIX = '⏳ ';
const TZ = 'Asia/Jerusalem';

/**
 * The ideas store. Claude can only create Drive files, not edit them, so every save is a new
 * "ideas.json" (the previous one is renamed into a history folder). Read the newest one;
 * IDEAS_FILE_ID is the fallback.
 */
function readIdeas_() {
  let newest = null;
  const it = DriveApp.getFilesByName('ideas.json');
  while (it.hasNext()) {
    const f = it.next();
    if (!f.isTrashed() && (!newest || f.getDateCreated() > newest.getDateCreated())) newest = f;
  }
  const file = newest || DriveApp.getFileById(prop_('IDEAS_FILE_ID'));
  return JSON.parse(file.getBlob().getDataAsString('UTF-8'));
}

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
    // Read-only: the brain view asks for the ideas store.
    if (body.action === 'ideas') {
      return json_({ ok: true, ideas: readIdeas_() });
    }
    if (!body.audio) return json_({ ok: false, error: 'no audio' });

    // One upload at a time, and each recording id is saved once even if the phone retries.
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      const props = PropertiesService.getScriptProperties();
      const recId = String(body.id || '').replace(/[^\w-]/g, '');
      if (recId && props.getProperty('rec_' + recId)) return json_({ ok: true, duplicate: true });

      const folder = DriveApp.getFolderById(prop_('INBOX_FOLDER_ID'));
      const when = body.recordedAt ? new Date(body.recordedAt) : new Date();
      const stamp = Utilities.formatDate(when, TZ, 'yyyy-MM-dd HH:mm');
      const mime = body.mimeType || 'audio/wav';
      const ext = mime.includes('wav') ? 'wav' : mime.includes('ogg') ? 'ogg' : mime.includes('mp4') ? 'm4a' : 'webm';

      const audioFile = folder.createFile(Utilities.newBlob(Utilities.base64Decode(body.audio), mime, `${stamp}.${ext}`));
      // Save now, transcribe a few seconds later in the background, so the phone gets
      // its answer fast and can close.
      const doc = createNoteDoc_(folder, stamp, { error: 'queued' }, audioFile, body.durationMs);
      if (recId) props.setProperty('rec_' + recId, doc.getId());
      scheduleSoon_();
      return json_({ ok: true, docId: doc.getId() });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

/** A one-off trigger in ~10 s that transcribes everything still marked ⏳. */
function scheduleSoon_() {
  if (ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'processSoon')) return;
  ScriptApp.newTrigger('processSoon').timeBased().after(10 * 1000).create();
}
function processSoon() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'processSoon').forEach(t => ScriptApp.deleteTrigger(t));
  retryPending();
}

/**
 * Models to try, in order: the configured one, then the other Flash models this key can use
 * (newest first). The list comes from the API and is cached for 6 hours.
 */
function modelsToTry_() {
  const first = prop_('GEMINI_MODEL', DEFAULT_MODEL);
  const cache = CacheService.getScriptCache();
  let others = cache.get('flashModels');
  if (!others) {
    try {
      const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200',
        { headers: { 'x-goog-api-key': prop_('GEMINI_API_KEY') }, muteHttpExceptions: true });
      const list = (JSON.parse(res.getContentText()).models || [])
        .filter(m => (m.supportedGenerationMethods || []).includes('generateContent'))
        .map(m => m.name.replace('models/', ''))
        .filter(n => /flash/.test(n) && !/(image|tts|live|audio-gen|exp|preview)/.test(n))
        .sort().reverse();
      others = JSON.stringify(list);
      cache.put('flashModels', others, 6 * 3600);
    } catch (e) { others = '[]'; }
  }
  return [first].concat(JSON.parse(others).filter(n => n !== first)).slice(0, 4);
}

/** Returns { title, transcript, model } or { error }. */
function transcribe_(audioBlob) {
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
    // Busy (429/5xx): retry once, then move on to the next Flash model.
    let res, model, lastError = '';
    outer:
    for (model of modelsToTry_()) {
      for (const wait of [0, 4000]) {
        if (wait) Utilities.sleep(wait);
        res = UrlFetchApp.fetch(`https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent`, {
          method: 'post',
          contentType: 'application/json',
          headers: { 'x-goog-api-key': prop_('GEMINI_API_KEY') },
          payload: JSON.stringify(payload),
          muteHttpExceptions: true,
        });
        const code = res.getResponseCode();
        if (code === 200) break outer;
        lastError = `Gemini ${model} ${code}: ${res.getContentText().slice(0, 200)}`;
        if (code !== 429 && code < 500) break;   // not a busy error: this model won't work, try the next
      }
    }
    if (res.getResponseCode() !== 200) return { error: lastError };
    const text = JSON.parse(res.getContentText()).candidates[0].content.parts.map(p => p.text || '').join('');
    const out = JSON.parse(text);
    return { title: (out.title || '').trim(), transcript: (out.transcript || '').trim(), model };
  } catch (err) {
    return { error: String(err && err.message || err) };
  }
}

function createNoteDoc_(folder, stamp, result, audioFile, durationMs) {
  const name = result.error ? `${PENDING_PREFIX}${stamp}` : result.title ? `${stamp} – ${result.title}` : stamp;
  const doc = DocumentApp.create(name);
  writeBody_(doc, stamp, result, audioFile, durationMs);
  DriveApp.getFileById(doc.getId()).moveTo(folder);
  // Remember what still needs a transcript (Drive search can't reliably find the ⏳ in titles).
  if (result.error) PropertiesService.getScriptProperties().setProperty(
    'pend_' + doc.getId(), JSON.stringify({ audioId: audioFile.getId(), stamp, durationMs: durationMs || null }));
  return doc;
}

function writeBody_(doc, stamp, result, audioFile, durationMs) {
  const body = doc.getBody();
  body.clear();
  const mins = durationMs ? ` · ${Math.floor(durationMs / 60000)}:${String(Math.floor(durationMs / 1000) % 60).padStart(2, '0')}` : '';
  body.appendParagraph(result.title || 'הקלטה').setHeading(DocumentApp.ParagraphHeading.HEADING1);
  body.appendParagraph(`${stamp}${mins} | הקלטה קולית`);
  const link = body.appendParagraph('קובץ השמע');
  link.setLinkUrl(audioFile.getUrl());
  body.appendParagraph(`audioId: ${audioFile.getId()}`).setForegroundColor('#999999');
  if (result.error === 'queued') {
    body.appendParagraph('⏳ התמליל ייכתב כאן בעוד כדקה.');
  } else if (result.error) {
    body.appendParagraph('⏳ ממתין לתמלול. הניסיון הבא אוטומטי.');
    body.appendParagraph(result.error).setForegroundColor('#999999');
  } else {
    body.appendParagraph('תמליל').setHeading(DocumentApp.ParagraphHeading.HEADING2);
    result.transcript.split(/\n\s*\n/).forEach(p => body.appendParagraph(p));
  }
  doc.saveAndClose();
}

/** Transcribes every doc still waiting (runs ~10 s after an upload, and hourly as a safety net). */
function retryPending() {
  // A user lock (not the script lock), so uploads are never blocked while Gemini works.
  const lock = LockService.getUserLock();
  if (!lock.tryLock(1000)) return;            // another run is already on it
  try {
    const props = PropertiesService.getScriptProperties();
    const all = props.getProperties();
    Object.keys(all).filter(k => k.startsWith('pend_')).forEach(key => {
      const docId = key.slice(5), info = JSON.parse(all[key]);
      let doc, audioFile;
      try { doc = DocumentApp.openById(docId); audioFile = DriveApp.getFileById(info.audioId); }
      catch (e) { props.deleteProperty(key); return; }   // doc or audio was removed by hand
      const result = transcribe_(audioFile.getBlob());
      if (result.error) { writeBody_(doc, info.stamp, result, audioFile, info.durationMs); return; }
      writeBody_(doc, info.stamp, result, audioFile, info.durationMs);
      DriveApp.getFileById(docId).setName(result.title ? `${info.stamp} – ${result.title}` : info.stamp);
      props.deleteProperty(key);
    });
  } finally {
    lock.releaseLock();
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

/** Run from the editor: shows which models will be tried, and that ideas.json is readable. */
function testModels() {
  CacheService.getScriptCache().remove('flashModels');
  Logger.log('models: ' + modelsToTry_().join(', '));
  const ideas = readIdeas_();
  Logger.log('ideas.json OK – ' + ideas.ideas.length + ' ideas, regions: ' + Object.keys(ideas.regions).join(', '));
}
