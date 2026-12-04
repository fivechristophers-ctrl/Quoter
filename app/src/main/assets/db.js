/**
 * Deatons Mechanical - Lightweight IndexedDB Engine
 * Handles async storage for Catalog, Settings, Assembly Templates, and Quotes.
 */
const DB_NAME = 'DeatonsMechanicalDB';
const DB_VERSION = 1;

let dbInstance = null;

function initDB() {
  return new Promise((resolve, reject) => {
    if (dbInstance) return resolve(dbInstance);

    const request = indexedDB.open(DB_NAME, DB_VERSION);

    request.onupgradeneeded = (evt) => {
      const db = evt.target.result;

      // 1. App State / Settings Store (Key-Value)
      if (!db.objectStoreNames.contains('app_state')) {
        db.createObjectStore('app_state');
      }

      // 2. Saved Quotes Object Store (Primary Key: id)
      if (!db.objectStoreNames.contains('quotes')) {
        const quoteStore = db.createObjectStore('quotes', { keyPath: 'id' });
        quoteStore.createIndex('ticketNumber', 'ticketNumber', { unique: false });
        quoteStore.createIndex('date', 'date', { unique: false });
      }
    };

    request.onsuccess = (evt) => {
      dbInstance = evt.target.result;
      resolve(dbInstance);
    };

    request.onerror = (evt) => {
      console.error('IndexedDB error:', evt.target.error);
      reject(evt.target.error);
    };
  });
}

// Generic Key-Value Getter (App State, Catalog, Config, Templates)
async function dbGetState(key) {
  const db = await initDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction('app_state', 'readonly');
    const store = tx.objectStore('app_state');
    const request = store.get(key);
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

// Generic Key-Value Setter
async function dbSetState(key, val) {
  const db = await initDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction('app_state', 'readwrite');
    const store = tx.objectStore('app_state');
    const request = store.put(val, key);
    request.onsuccess = () => resolve();
    request.onerror = () => reject(request.error);
  });
}

// Dedicated Quotes Store Functions
async function dbGetAllQuotes() {
  const db = await initDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction('quotes', 'readonly');
    const store = tx.objectStore('quotes');
    const request = store.getAll();
    request.onsuccess = () => resolve(request.result || []);
    request.onerror = () => reject(request.error);
  });
}

async function dbSaveQuote(quote) {
  const db = await initDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction('quotes', 'readwrite');
    const store = tx.objectStore('quotes');
    const request = store.put(quote);
    request.onsuccess = () => resolve();
    request.onerror = () => reject(request.error);
  });
}

async function dbDeleteQuote(id) {
  const db = await initDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction('quotes', 'readwrite');
    const store = tx.objectStore('quotes');
    const request = store.delete(id);
    request.onsuccess = () => resolve();
    request.onerror = () => reject(request.error);
  });
}