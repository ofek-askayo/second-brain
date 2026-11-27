// Shared by the page and the service worker: IndexedDB queue of recordings + settings,
// and the upload of one queued recording to the Apps Script backend.
const DB_NAME = 'second-brain', DB_VER = 1;

function openDb() {
  return new Promise((res, rej) => {
    const r = indexedDB.open(DB_NAME, DB_VER);
    r.onupgradeneeded = () => {
      const db = r.result;
      if (!db.objectStoreNames.contains('queue')) db.createObjectStore('queue', { keyPath: 'id' });
      if (!db.objectStoreNames.contains('kv')) db.createObjectStore('kv');
    };
    r.onsuccess = () => res(r.result);
    r.onerror = () => rej(r.error);
  });
}
async function tx(store, mode, fn) {
  const db = await openDb();
  return new Promise((res, rej) => {
    const t = db.transaction(store, mode), s = t.objectStore(store);
    const out = fn(s);
    t.oncomplete = () => res(out && 'result' in out ? out.result : undefined);
    t.onerror = () => rej(t.error);
  });
}
const kvGet = key => tx('kv', 'readonly', s => s.get(key));
const kvSet = (key, val) => tx('kv', 'readwrite', s => s.put(val, key));
const queueAdd = item => tx('queue', 'readwrite', s => s.put(item));
const queueAll = () => tx('queue', 'readonly', s => s.getAll());
const queueDel = id => tx('queue', 'readwrite', s => s.delete(id));

function blobToBase64(blob) {
  return new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(String(r.result).split(',')[1]);
    r.onerror = () => rej(r.error);
    r.readAsDataURL(blob);
  });
}

// Uploads every queued recording. Returns { sent, left, error }.
let flushing = null;
function flushQueue() {
  // The page and the service worker may both try; a Web Lock lets only one upload at a time.
  const run = self.navigator && navigator.locks ? () => navigator.locks.request('sb-flush', doFlush) : doFlush;
  if (!flushing) flushing = run().finally(() => { flushing = null; });
  return flushing;
}
async function doFlush() {
  const cfg = await kvGet('config');
  const items = await queueAll();
  if (!cfg || !cfg.url || !cfg.secret) return { sent: 0, left: items.length, error: 'not-configured' };
  let sent = 0, error = null;
  for (const it of items) {
    try {
      const res = await fetch(cfg.url, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },   // no CORS preflight
        body: JSON.stringify({
          secret: cfg.secret, id: it.id, recordedAt: it.recordedAt, durationMs: it.durationMs,
          mimeType: it.blob.type, audio: await blobToBase64(it.blob),
        }),
      });
      const out = await res.json();
      if (!out.ok) { error = out.error || 'server error'; break; }
      await queueDel(it.id); sent++;
    } catch (e) { error = String(e.message || e); break; }
  }
  return { sent, left: items.length - sent, error };
}
