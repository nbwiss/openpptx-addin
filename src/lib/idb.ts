/**
 * HIST-1: everything the user accumulates lives in IndexedDB on this device.
 * Nothing here syncs or uploads. The database survives add-in updates because
 * it is keyed to the pane's origin, not to the add-in package.
 */

const DB_NAME = "openpptx-addin";
const DB_VERSION = 1;

export type StoreName = "chats" | "skills" | "snapshots" | "attachments" | "kv";

let dbPromise: Promise<IDBDatabase> | null = null;

function open(): Promise<IDBDatabase> {
  if (dbPromise) return dbPromise;
  dbPromise = new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains("chats")) {
        const chats = db.createObjectStore("chats", { keyPath: "id" });
        chats.createIndex("updatedAt", "updatedAt");
        chats.createIndex("docKey", "docKey");
      }
      if (!db.objectStoreNames.contains("skills")) {
        const skills = db.createObjectStore("skills", { keyPath: "id" });
        skills.createIndex("scope", "scope");
      }
      if (!db.objectStoreNames.contains("snapshots")) {
        const snaps = db.createObjectStore("snapshots", { keyPath: "id" });
        snaps.createIndex("createdAt", "createdAt");
        snaps.createIndex("turnId", "turnId");
      }
      if (!db.objectStoreNames.contains("attachments")) {
        db.createObjectStore("attachments", { keyPath: "id" });
      }
      if (!db.objectStoreNames.contains("kv")) {
        db.createObjectStore("kv");
      }
    };
    req.onsuccess = () => {
      req.result.onversionchange = () => {
        req.result.close();
        dbPromise = null;
      };
      resolve(req.result);
    };
    req.onerror = () => reject(req.error);
    req.onblocked = () => reject(new Error("IndexedDB upgrade blocked by another pane instance"));
  });
  return dbPromise;
}

function run<T>(store: StoreName, mode: IDBTransactionMode, fn: (s: IDBObjectStore) => IDBRequest<T>): Promise<T> {
  return open().then(
    (db) =>
      new Promise<T>((resolve, reject) => {
        const tx = db.transaction(store, mode);
        const req = fn(tx.objectStore(store));
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => reject(req.error);
        tx.onabort = () => reject(tx.error);
      })
  );
}

export const idb = {
  get<T>(store: StoreName, key: IDBValidKey): Promise<T | undefined> {
    return run<T | undefined>(store, "readonly", (s) => s.get(key) as IDBRequest<T | undefined>);
  },
  put<T>(store: StoreName, value: T, key?: IDBValidKey): Promise<IDBValidKey> {
    return run(store, "readwrite", (s) => s.put(value, key));
  },
  delete(store: StoreName, key: IDBValidKey): Promise<undefined> {
    return run(store, "readwrite", (s) => s.delete(key));
  },
  clear(store: StoreName): Promise<undefined> {
    return run(store, "readwrite", (s) => s.clear());
  },
  count(store: StoreName): Promise<number> {
    return run(store, "readonly", (s) => s.count());
  },
  all<T>(store: StoreName): Promise<T[]> {
    return run<T[]>(store, "readonly", (s) => s.getAll() as IDBRequest<T[]>);
  },
  /** Newest-first read of an index, used for the history list (HIST-2). */
  async byIndexDesc<T>(store: StoreName, index: string, limit = 200): Promise<T[]> {
    const db = await open();
    return new Promise<T[]>((resolve, reject) => {
      const out: T[] = [];
      const req = db.transaction(store, "readonly").objectStore(store).index(index).openCursor(null, "prev");
      req.onsuccess = () => {
        const cur = req.result;
        if (!cur || out.length >= limit) return resolve(out);
        out.push(cur.value as T);
        cur.continue();
      };
      req.onerror = () => reject(req.error);
    });
  },
};
