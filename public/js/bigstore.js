'use strict';

/* ════════════════════════════════════════════════════════════════════
   BIGSTORE — guarda objetos grandes (diario_data / semanal_data) em
   IndexedDB em vez de sessionStorage, que tem limite ~5MB por origem
   e passou a estourar com o crescimento da aba "dados".
   ════════════════════════════════════════════════════════════════════ */

const _BS_DB = 'dashguilherme_store';
const _BS_STORE = 'kv';

function _bsOpenDb() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(_BS_DB, 1);
    req.onupgradeneeded = () => { req.result.createObjectStore(_BS_STORE); };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function bigStoreSet(key, value) {
  const db = await _bsOpenDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(_BS_STORE, 'readwrite');
    tx.objectStore(_BS_STORE).put(value, key);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

async function bigStoreGet(key) {
  const db = await _bsOpenDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(_BS_STORE, 'readonly');
    const req = tx.objectStore(_BS_STORE).get(key);
    req.onsuccess = () => resolve(req.result == null ? null : req.result);
    req.onerror = () => reject(req.error);
  });
}
