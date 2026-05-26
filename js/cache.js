// =====================================================================
// Local crash-safety cache (IndexedDB)
// =====================================================================
// Holds a working copy of each TIDP the user has opened, keyed by
// `${projectId}|${company}`. Every edit is written here immediately so a
// browser crash, refresh, or lost connection never loses work. The record:
//
//   {
//     key:        "b.xxxx|Keltbray",
//     projectId, company,
//     data:       { …TIDP data object… },   // current in-browser state
//     dirty:      true,                       // unsaved edits exist
//     loadedEtag: "\"3\"" | null,             // SharePoint etag when last synced
//     itemId:     42 | null,                  // SharePoint list item id (if known)
//     savedAt:    1716284400000               // last local write (ms)
//   }
//
// On open, app.js compares this record against what SharePoint returns to
// decide whether to prompt the user to resolve a conflict.
// =====================================================================

const Cache = (() => {
  const DB_NAME = 'aureos-tidp';
  const STORE = 'tidps';
  const VERSION = 1;
  let dbPromise = null;

  function open() {
    if (dbPromise) return dbPromise;
    dbPromise = new Promise((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, VERSION);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(STORE)) {
          db.createObjectStore(STORE, { keyPath: 'key' });
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
    return dbPromise;
  }

  function keyFor(projectId, company) {
    return `${projectId}|${company}`;
  }

  async function tx(mode, fn) {
    const db = await open();
    return new Promise((resolve, reject) => {
      const t = db.transaction(STORE, mode);
      const store = t.objectStore(STORE);
      const result = fn(store);
      t.oncomplete = () => resolve(result.value);
      t.onerror = () => reject(t.error);
      t.onabort = () => reject(t.error);
    });
  }

  // Read the cached record for a project/company, or null.
  async function get(projectId, company) {
    const result = { value: null };
    return tx('readonly', store => {
      const req = store.get(keyFor(projectId, company));
      req.onsuccess = () => { result.value = req.result || null; };
      return result;
    });
  }

  // Write/replace the working copy. `patch` is merged over any existing record.
  async function put(projectId, company, patch) {
    const existing = await get(projectId, company);
    const record = {
      key: keyFor(projectId, company),
      projectId,
      company,
      data: null,
      dirty: false,
      loadedEtag: null,
      itemId: null,
      ...existing,
      ...patch,
      savedAt: Date.now(),
    };
    const result = { value: record };
    return tx('readwrite', store => { store.put(record); return result; });
  }

  // Convenience: store the current data and mark it dirty (unsaved).
  async function markDirty(projectId, company, data) {
    return put(projectId, company, { data, dirty: true });
  }

  // Convenience: record a successful SharePoint save (no longer dirty).
  async function markSynced(projectId, company, data, itemId, etag) {
    return put(projectId, company, {
      data, itemId, loadedEtag: etag, dirty: false,
    });
  }

  async function remove(projectId, company) {
    const result = { value: true };
    return tx('readwrite', store => { store.delete(keyFor(projectId, company)); return result; });
  }

  // All cached records — used to surface "you have unsaved local drafts" on startup.
  async function getAll() {
    const result = { value: [] };
    return tx('readonly', store => {
      const req = store.getAll();
      req.onsuccess = () => { result.value = req.result || []; };
      return result;
    });
  }

  return { get, put, markDirty, markSynced, remove, getAll, keyFor };
})();
