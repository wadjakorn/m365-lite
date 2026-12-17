const DB_NAME = 'm365_lite_proactive_v1';
const DB_VERSION = 2;

let dbPromise = null;

function openDb() {
  if (dbPromise) return dbPromise;
  dbPromise = new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains('triageItems')) {
        const store = db.createObjectStore('triageItems', { keyPath: 'id' });
        store.createIndex('status', 'status', { unique: false });
        store.createIndex('updatedAt', 'updatedAt', { unique: false });
      }
      if (!db.objectStoreNames.contains('seenEvents')) {
        const seen = db.createObjectStore('seenEvents', { keyPath: 'fingerprint' });
        seen.createIndex('seenAt', 'seenAt', { unique: false });
      }
      if (!db.objectStoreNames.contains('meta')) {
        db.createObjectStore('meta', { keyPath: 'key' });
      }
      if (!db.objectStoreNames.contains('chatThreads')) {
        const threads = db.createObjectStore('chatThreads', { keyPath: 'id' });
        threads.createIndex('updatedAt', 'updatedAt', { unique: false });
        threads.createIndex('itemId', 'itemId', { unique: false });
      }
    };
    req.onsuccess = () => {
      const db = req.result;
      db.onversionchange = () => {
        db.close();
        dbPromise = null;
      };
      resolve(db);
    };
    req.onerror = () => {
      dbPromise = null;
      reject(req.error);
    };
  });
  return dbPromise;
}

function reqToPromise(req) {
  return new Promise((resolve, reject) => {
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

function txDone(tx) {
  return new Promise((resolve, reject) => {
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
    tx.onabort = () => reject(tx.error || new Error('Transaction aborted'));
  });
}

export async function getAllTriageItems() {
  const db = await openDb();
  const tx = db.transaction('triageItems', 'readonly');
  const items = await reqToPromise(tx.objectStore('triageItems').getAll());
  return items.sort((a, b) => (b.updatedAt || 0) - (a.updatedAt || 0));
}

export async function getTriageItem(id) {
  const db = await openDb();
  const tx = db.transaction('triageItems', 'readonly');
  return reqToPromise(tx.objectStore('triageItems').get(id));
}

export async function putTriageItem(item) {
  const db = await openDb();
  const tx = db.transaction('triageItems', 'readwrite');
  tx.objectStore('triageItems').put(item);
  await txDone(tx);
  return item;
}

export async function deleteTriageItem(id) {
  const db = await openDb();
  const tx = db.transaction('triageItems', 'readwrite');
  tx.objectStore('triageItems').delete(id);
  await txDone(tx);
}

export async function clearItemsByStatus(status) {
  const items = await getAllTriageItems();
  const db = await openDb();
  const tx = db.transaction('triageItems', 'readwrite');
  const store = tx.objectStore('triageItems');
  let removed = 0;
  for (const item of items) {
    if (item.status === status) {
      store.delete(item.id);
      removed++;
    }
  }
  await txDone(tx);
  return removed;
}

export async function hasSeenEvent(fingerprint) {
  const db = await openDb();
  const tx = db.transaction('seenEvents', 'readonly');
  const found = await reqToPromise(tx.objectStore('seenEvents').get(fingerprint));
  return Boolean(found);
}

export async function markSeenEvent(fingerprint) {
  const db = await openDb();
  const tx = db.transaction('seenEvents', 'readwrite');
  tx.objectStore('seenEvents').put({ fingerprint, seenAt: Date.now() });
  await txDone(tx);
}

export async function pruneSeenEvents(maxAgeMs = 14 * 24 * 60 * 60 * 1000) {
  const cutoff = Date.now() - maxAgeMs;
  const db = await openDb();
  const tx = db.transaction('seenEvents', 'readwrite');
  const index = tx.objectStore('seenEvents').index('seenAt');
  const range = IDBKeyRange.upperBound(cutoff);
  let deleted = 0;
  await new Promise((resolve, reject) => {
    const req = index.openCursor(range);
    req.onsuccess = () => {
      const cursor = req.result;
      if (!cursor) {
        resolve();
        return;
      }
      cursor.delete();
      deleted++;
      cursor.continue();
    };
    req.onerror = () => reject(req.error);
  });
  await txDone(tx);
  return deleted;
}

export async function getMeta(key, fallback = null) {
  const db = await openDb();
  const tx = db.transaction('meta', 'readonly');
  const row = await reqToPromise(tx.objectStore('meta').get(key));
  return row ? row.value : fallback;
}

export async function setMeta(key, value) {
  const db = await openDb();
  const tx = db.transaction('meta', 'readwrite');
  tx.objectStore('meta').put({ key, value, updatedAt: Date.now() });
  await txDone(tx);
}

// ---- Chat Threads (Per-Item + General + Custom Topic Threads) ----

export async function getAllChatThreads() {
  const db = await openDb();
  const tx = db.transaction('chatThreads', 'readonly');
  const threads = await reqToPromise(tx.objectStore('chatThreads').getAll());
  return threads.sort((a, b) => {
    if (a.id === 'general') return -1;
    if (b.id === 'general') return 1;
    return (b.updatedAt || 0) - (a.updatedAt || 0);
  });
}

export async function getChatThread(id) {
  const db = await openDb();
  const tx = db.transaction('chatThreads', 'readonly');
  return reqToPromise(tx.objectStore('chatThreads').get(id));
}

export async function putChatThread(thread) {
  const db = await openDb();
  const tx = db.transaction('chatThreads', 'readwrite');
  tx.objectStore('chatThreads').put(thread);
  await txDone(tx);
  return thread;
}

export async function deleteChatThread(id) {
  const db = await openDb();
  const tx = db.transaction('chatThreads', 'readwrite');
  tx.objectStore('chatThreads').delete(id);
  await txDone(tx);
}
