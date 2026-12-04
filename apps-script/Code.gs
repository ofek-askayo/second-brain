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
 *   IDEAS_FILE_ID     – the old ideas.json in 05_System; its folder is where ideas/ is looked for
 *   SYSTEM_FOLDER_ID  – optional: the 05_System folder, if IDEAS_FILE_ID is ever gone
 */

const DEFAULT_MODEL = 'gemini-3.8-flash';
const PENDING_PREFIX = '⏳ ';
const TZ = 'Asia/Jerusalem';

/**
 * The ideas store: one Markdown file per idea in 05_System/ideas ("i-0007 name.md").
 * Claude can only create Drive files, not edit them, so a save is a new file; until the old
 * version is moved to ideas/history, the newest file of each id wins.
 * File format (the lines this reader needs):
 *   # 🧗 name
 *   id: i-0007 | אזור: fun | שלב: discussing | עודכן: 2026-11-28
 *   קשור ל: i-0012, i-0003
 *   **מטרה:** …   **מצב:** …   **חסר:** …
 * Before the first migration there is no ideas folder; then the old ideas.json is read.
 */
function systemFolder_() {
  return prop_('SYSTEM_FOLDER_ID', '')
    ? DriveApp.getFolderById(prop_('SYSTEM_FOLDER_ID'))
    : DriveApp.getFileById(prop_('IDEAS_FILE_ID')).getParents().next();
}
function subFolder_(parent, name, create) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : (create ? parent.createFolder(name) : null);
}
/** id -> the newest file of that idea in ideas/ (direct children only: history/ is skipped). */
function newestIdeaFiles_(dir) {
  const newest = {};
  const files = dir.getFiles();
  while (files.hasNext()) {
    const f = files.next();
    const m = f.getName().match(/^(i-\d+)/);
    if (!m || f.isTrashed() || !/\.md$/i.test(f.getName())) continue;
    if (!newest[m[1]] || f.getDateCreated() > newest[m[1]].getDateCreated()) newest[m[1]] = f;
  }
  return newest;
}

function readIdeas_() {
  const dir = subFolder_(systemFolder_(), 'ideas', false);
  if (!dir) return readIdeasJson_();
  const newest = newestIdeaFiles_(dir);
  const ideas = [], warnings = [];
  Object.keys(newest).sort().forEach(id => {
    const idea = parseIdeaMd_(newest[id].getBlob().getDataAsString('UTF-8'));
    if (idea && idea.id && idea.region && idea.stage) ideas.push(idea);
    else warnings.push(newest[id].getName());
  });
  return { ideas, warnings, updatedAt: new Date().toISOString() };
}

function parseIdeaMd_(text) {
  const lines = text.split(/\r?\n/);
  const title = (lines.find(l => /^#\s/.test(l)) || '').replace(/^#\s+/, '').trim();
  const sp = title.indexOf(' ');
  const field = label => {
    const re = new RegExp('^\\*\\*' + label + ':?\\*\\*:?\\s*(.*)$');
    for (const l of lines) { const m = l.trim().match(re); if (m) return m[1].trim(); }
    return '';
  };
  const meta = {};
  const metaLine = lines.find(l => /^id:/.test(l.trim())) || '';
  metaLine.split('|').forEach(part => {
    const i = part.indexOf(':');
    if (i > 0) meta[part.slice(0, i).trim()] = part.slice(i + 1).trim();
  });
  const linked = (lines.find(l => /^קשור ל:/.test(l.trim())) || '').replace(/^.*?:/, '');
  return {
    id: meta['id'],
    icon: sp > 0 ? title.slice(0, sp) : '💡',
    name: sp > 0 ? title.slice(sp + 1) : title,
    region: meta['אזור'],
    stage: meta['שלב'],
    updatedAt: meta['עודכן'] || '',
    goal: field('מטרה'),
    description: field('מצב'),
    missing: field('חסר'),
    chains: (linked.match(/i-\d+/g) || []).map(to => ({ to })),
    deep: deepDives_(lines),
  };
}

/**
 * "## לשבת לעומק": topics the meetup left for a longer session, up to 3 per idea.
 *   "- 2026-12-05: the question | כבר אמרנו: what was already said"
 */
function deepDives_(lines) {
  const out = [];
  let inside = false;
  for (const raw of lines) {
    const l = raw.trim();
    if (/^##\s/.test(l)) { inside = /^##\s*לשבת לעומק/.test(l); continue; }
    if (!inside) continue;
    const m = l.match(/^-\s*(\d{4}-\d{2}-\d{2})?:?\s*([^|]+?)\s*(?:\|\s*(?:כבר אמרנו:)?\s*(.*))?$/);
    if (m && m[2]) out.push({ at: m[1] || '', q: m[2].trim(), said: (m[3] || '').trim() });
  }
  return out.slice(0, 3);
}

/**
 * Big projects keep their own map in 05_System/projects:
 *   "<key>.components.json" – written by that project (a new file each time; the newest wins)
 *   "<key>.notes.md"        – Ofek's 💬 notes from the phone, one line each:
 *                             "- 2026-12-01 20:10 | <component id or —> | text"
 * A small idea without a components file keeps its notes under its own id ("i-0005.notes.md").
 */
function readProjects_() {
  const dir = subFolder_(systemFolder_(), 'projects', false);
  if (!dir) return {};
  const comps = {}, notes = {};
  const files = dir.getFiles();
  while (files.hasNext()) {
    const f = files.next();
    if (f.isTrashed()) continue;
    let m = f.getName().match(/^(.+)\.components\.json$/);
    if (m) { if (!comps[m[1]] || f.getDateCreated() > comps[m[1]].getDateCreated()) comps[m[1]] = f; continue; }
    m = f.getName().match(/^(.+)\.notes\.md$/);
    if (m) notes[m[1]] = f;
  }
  const out = {};
  Object.keys(comps).forEach(k => {
    try { out[k] = JSON.parse(comps[k].getBlob().getDataAsString('UTF-8')); }
    catch (e) { out[k] = { error: 'bad json: ' + e.message }; }
  });
  Object.keys(notes).forEach(k => {
    (out[k] = out[k] || {}).notes = notes[k].getBlob().getDataAsString('UTF-8').split(/\r?\n/)
      .map(l => l.match(/^-\s*([^|]+)\|\s*([^|]+)\|\s*(.*)$/)).filter(Boolean)
      .map(m => ({ at: m[1].trim(), comp: m[2].trim() === '—' ? null : m[2].trim(), text: m[3].trim() }));
  });
  return out;
}

const oneLine_ = v => String(v == null ? '' : v).replace(/[\r\n|]+/g, ' ').trim();

function appendLine_(folder, name, header, line) {
  const it = folder.getFilesByName(name);
  if (it.hasNext()) { const f = it.next(); f.setContent(f.getBlob().getDataAsString('UTF-8').replace(/\s*$/, '\n') + line + '\n'); }
  else folder.createFile(name, `${header}\n\n${line}\n`, 'text/markdown');
}

/** 💬 from the phone: one line appended to "<key>.notes.md". noteId makes a retry harmless. */
function addNote_(key, comp, text, noteId) {
  key = oneLine_(key).replace(/[^\w.-]/g, '');
  text = String(text || '').replace(/[\r\n|]+/g, ' ').trim();
  if (!key || !text) return { ok: false, error: 'empty note' };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const props = PropertiesService.getScriptProperties();
    if (noteId && props.getProperty('note_' + noteId)) return { ok: true, duplicate: true };
    const line = `- ${Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm')} | ${oneLine_(comp) || '—'} | ${text}`;
    appendLine_(subFolder_(systemFolder_(), 'projects', true), key + '.notes.md', `# 💬 ${key}`, line);
    if (noteId) props.setProperty('note_' + noteId, '1');
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ✏️ from the phone: changes fields of an idea in its newest file. The old text is copied to
 * ideas/history first, and the change is logged in 05_System/phone-edits.md for the next meetup.
 * fields: any of icon, name, region, stage, goal, description, missing.
 * If Claude saved a newer file after the phone loaded the idea, that file is the one edited:
 * the phone's fields win, and the log says so for the meetup.
 */
const EDIT_STAGES_ = ['raw', 'discussing', 'approved', 'ready', 'beta', 'recycle'];
const EDIT_REGIONS_ = ['build', 'learn', 'self', 'fun', 'life'];
function editIdea_(id, fields, editId, seenUpdatedAt) {
  if (!/^i-\d+$/.test(id || '')) return { ok: false, error: 'bad id' };
  fields = fields || {};
  if (fields.stage && EDIT_STAGES_.indexOf(fields.stage) < 0) return { ok: false, error: 'bad stage' };
  if (fields.region && EDIT_REGIONS_.indexOf(fields.region) < 0) return { ok: false, error: 'bad region' };
  const system = systemFolder_();
  const dir = subFolder_(system, 'ideas', false);
  const file = dir && newestIdeaFiles_(dir)[id];
  if (!file) return { ok: false, error: 'idea not found' };

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const props = PropertiesService.getScriptProperties();
    if (editId && props.getProperty('edit_' + editId)) return { ok: true, duplicate: true };
    const old = file.getBlob().getDataAsString('UTF-8');
    const cur = parseIdeaMd_(old);
    const lines = old.split(/\r?\n/);
    const changed = [];
    const icon = fields.icon ? oneLine_(fields.icon) : cur.icon, name = fields.name ? oneLine_(fields.name) : cur.name;
    if (icon !== cur.icon || name !== cur.name) {
      const i = lines.findIndex(l => /^#\s/.test(l));
      if (i >= 0) lines[i] = `# ${icon} ${name}`;
      changed.push('שם');
    }
    const mi = lines.findIndex(l => /^id:/.test(l.trim()));
    if (mi >= 0) {
      const parts = lines[mi].split('|').map(x => x.trim());
      const setMeta = (label, v) => { const k = parts.findIndex(x => x.indexOf(label + ':') === 0); if (k >= 0) parts[k] = `${label}: ${v}`; };
      if (fields.region && fields.region !== cur.region) { setMeta('אזור', fields.region); changed.push('אזור→' + fields.region); }
      if (fields.stage && fields.stage !== cur.stage) { setMeta('שלב', fields.stage); changed.push('שלב→' + fields.stage); }
      setMeta('עודכן', Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'));
      lines[mi] = parts.join(' | ');
    }
    [['goal', 'מטרה'], ['description', 'מצב'], ['missing', 'חסר']].forEach(([k, label]) => {
      if (fields[k] == null || oneLine_(fields[k]) === cur[k]) return;
      const v = oneLine_(fields[k]);
      const re = new RegExp('^\\*\\*' + label + ':?\\*\\*');
      const i = lines.findIndex(l => re.test(l.trim()));
      if (i >= 0) lines[i] = `**${label}:** ${v}`;
      else {   // add it after the last header field
        const after = ['חסר', 'מצב', 'מטרה'].map(x => lines.findIndex(l => l.trim().indexOf('**' + x) === 0));
        lines.splice(Math.max(Math.max.apply(null, after), mi + 2) + 1, 0, `**${label}:** ${v}`);
      }
      changed.push(label);
    });
    if (!changed.length) return { ok: true, unchanged: true };

    const now = new Date();
    file.makeCopy(`${id} ${Utilities.formatDate(now, TZ, 'yyyy-MM-dd HH-mm')}.md`, subFolder_(dir, 'history', true));
    file.setContent(lines.join('\n'));
    if (name !== cur.name) file.setName(`${id} ${name}.md`);
    const clash = seenUpdatedAt && cur.updatedAt && cur.updatedAt > seenUpdatedAt ? ' | ⚠️ התנגשות: קלוד שמר גרסה חדשה יותר, והשינוי מהטלפון נכתב עליה' : '';
    appendLine_(system, 'phone-edits.md', '# ✏️ עריכות מהטלפון',
      `- ${Utilities.formatDate(now, TZ, 'yyyy-MM-dd HH:mm')} | ${id} ${name} | ${changed.join(', ')}${clash}`);
    if (editId) props.setProperty('edit_' + editId, '1');
    return { ok: true, changed };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Tasks: "משימות.md" in 05_System. Every update is a new file with the same name; the newest wins.
 *   ## 👤 משימות של אופק          (a header with "Claude" in it starts Claude's list)
 *   - [ ] t-0004 | i-0005 Second Brain | the task | נוצר: 2026-12-04 | עד: 2026-12-04 21:00
 * "עד" is a date, a date and time, free text, or "—".
 */
const TASKS_NAME_ = 'משימות.md';
function newestTasksFile_(system) {
  let newest = null;
  const it = system.getFilesByName(TASKS_NAME_);
  while (it.hasNext()) {
    const f = it.next();
    if (!f.isTrashed() && (!newest || f.getDateCreated() > newest.getDateCreated())) newest = f;
  }
  return newest;
}
const TASK_RE_ = /^\s*-\s*\[([ xX])\]\s*(t-\d+)\s*\|(.*)$/;
function parseTasks_(text) {
  const tasks = [];
  let who = 'ofek';
  text.split(/\r?\n/).forEach(l => {
    if (/^##\s/.test(l.trim())) { who = /claude/i.test(l) ? 'claude' : 'ofek'; return; }
    const m = l.match(TASK_RE_);
    if (!m) return;
    const parts = m[3].split('|').map(x => x.trim());
    const take = label => { const i = parts.findIndex(x => x.indexOf(label + ':') === 0); return i < 0 ? '' : parts.splice(i, 1)[0].slice(label.length + 1).trim(); };
    const due = take('עד'), created = take('נוצר');
    const idea = parts.shift() || '';
    tasks.push({ id: m[2], done: m[1] !== ' ', who, idea, text: parts.join(' | '), created, due: due === '—' ? '' : due });
  });
  return tasks;
}
function readTasks_() {
  const f = newestTasksFile_(systemFolder_());
  if (!f) return { tasks: [], file: null };
  return { tasks: parseTasks_(f.getBlob().getDataAsString('UTF-8')), file: f.getDateCreated().toISOString() };
}

/** ✓ from the phone: a new "משימות.md" with [x] on that task's line, and a line in phone-edits.md. */
function taskDone_(id) {
  if (!/^t-\d+$/.test(id || '')) return { ok: false, error: 'bad id' };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const system = systemFolder_();
    const f = newestTasksFile_(system);
    if (!f) return { ok: false, error: 'no tasks file' };
    const lines = f.getBlob().getDataAsString('UTF-8').split(/\r?\n/);
    const i = lines.findIndex(l => { const m = l.match(TASK_RE_); return m && m[2] === id; });
    if (i < 0) return { ok: false, error: 'task not found' };
    if (lines[i].match(TASK_RE_)[1] !== ' ') return { ok: true, already: true };   // a retry, or Claude marked it first
    lines[i] = lines[i].replace(/\[ \]/, '[x]');
    const now = new Date(), day = Utilities.formatDate(now, TZ, 'yyyy-MM-dd');
    const u = lines.findIndex(l => /^עודכן:/.test(l.trim()));
    if (u >= 0) lines[u] = 'עודכן: ' + day;
    system.createFile(TASKS_NAME_, lines.join('\n'), 'text/markdown');
    const t = parseTasks_(lines[i])[0];
    appendLine_(system, 'phone-edits.md', '# ✏️ עריכות מהטלפון',
      `- ${Utilities.formatDate(now, TZ, 'yyyy-MM-dd HH:mm')} | ${id} ${oneLine_(t && t.text).slice(0, 80)} | ✅ סומנה כבוצעה`);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/** The old single-file store, used only until the first migration creates ideas/. */
function readIdeasJson_() {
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
      const ideas = readIdeas_();
      ideas.projects = readProjects_();
      return json_({ ok: true, ideas });
    }
    if (body.action === 'note') return json_(addNote_(body.key, body.comp, body.text, body.noteId));
    if (body.action === 'edit') return json_(editIdea_(body.id, body.fields, body.editId, body.seenUpdatedAt));
    if (body.action === 'tasks') return json_(Object.assign({ ok: true }, readTasks_()));
    if (body.action === 'taskDone') return json_(taskDone_(body.id));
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
