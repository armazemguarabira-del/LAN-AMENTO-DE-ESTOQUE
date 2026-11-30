/** Salvamento automático local (IndexedDB). */

const DB_NAME = 'lancamento_estoque_db';
const DB_STORE = 'edits';

export interface SavedEdit {
  key: string;
  sheet: string;
  r: number;
  c: number;
  value: string;
}

let dbPromise: Promise<IDBDatabase> | null = null;

function openLocalDB(): Promise<IDBDatabase> {
  if (dbPromise) return dbPromise;
  dbPromise = new Promise((resolve, reject) => {
    if (!('indexedDB' in window)) {
      reject(new Error('Este navegador não permite salvar localmente'));
      return;
    }
    const req = indexedDB.open(DB_NAME, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(DB_STORE)) db.createObjectStore(DB_STORE, { keyPath: 'key' });
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
  return dbPromise;
}

export class EditStore {
  private pending = new Map<string, SavedEdit>();
  private timer: ReturnType<typeof setTimeout> | null = null;

  /** Quando false, edições não são enfileiradas (usado ao restaurar dados salvos). */
  enabled = true;

  constructor(
    private onSaved: () => void,
    private onError: (message: string) => void,
    private onQueued?: () => void,
  ) {}

  queue(sheet: string, r: number, c: number, value: string): void {
    if (!this.enabled) return;
    const key = sheet + '!' + r + ':' + c;
    this.pending.set(key, { key, sheet, r, c, value: String(value) });
    this.onQueued?.();
    if (this.timer) clearTimeout(this.timer);
    this.timer = setTimeout(() => void this.flush(), 350);
  }

  async flush(): Promise<void> {
    if (this.timer) {
      clearTimeout(this.timer);
      this.timer = null;
    }
    if (!this.pending.size) return;
    const batch = [...this.pending.values()];
    this.pending.clear();
    try {
      const db = await openLocalDB();
      await new Promise<void>((resolve, reject) => {
        const tx = db.transaction(DB_STORE, 'readwrite');
        const st = tx.objectStore(DB_STORE);
        batch.forEach((item) => st.put(item));
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
        tx.onabort = () => reject(tx.error);
      });
      this.onSaved();
    } catch (e) {
      console.warn(e);
      this.onError((e as Error).message);
    }
  }

  async readAll(): Promise<SavedEdit[]> {
    try {
      const db = await openLocalDB();
      return await new Promise<SavedEdit[]>((resolve, reject) => {
        const tx = db.transaction(DB_STORE, 'readonly');
        const req = tx.objectStore(DB_STORE).getAll();
        req.onsuccess = () => resolve((req.result as SavedEdit[]) || []);
        req.onerror = () => reject(req.error);
      });
    } catch (e) {
      console.warn(e);
      return [];
    }
  }

  async clear(): Promise<void> {
    const db = await openLocalDB();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(DB_STORE, 'readwrite');
      tx.objectStore(DB_STORE).clear();
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
  }

  async clearSheet(sheetName: string): Promise<void> {
    // 1. Limpa da fila em memória
    for (const [k, item] of this.pending.entries()) {
      if (item.sheet === sheetName || k.startsWith(sheetName + '!')) {
        this.pending.delete(k);
      }
    }
    // 2. Limpa do IndexedDB
    try {
      const db = await openLocalDB();
      await new Promise<void>((resolve, reject) => {
        const tx = db.transaction(DB_STORE, 'readwrite');
        const st = tx.objectStore(DB_STORE);
        const req = st.openCursor();
        req.onsuccess = () => {
          const cursor = req.result;
          if (cursor) {
            const val = cursor.value as SavedEdit;
            const keyStr = String(cursor.key);
            if (val.sheet === sheetName || keyStr.startsWith(sheetName + '!')) {
              cursor.delete();
            }
            cursor.continue();
          } else {
            resolve();
          }
        };
        req.onerror = () => reject(req.error);
        tx.oncomplete = () => resolve();
      });
    } catch (e) {
      console.warn('Erro ao limpar sheet do DB:', e);
    }
  }

  async downloadBackup(): Promise<void> {
    await this.flush();
    const items = await this.readAll();
    const blob = new Blob(
      [JSON.stringify({ app: 'Lançamento de Estoque', version: 1, exportedAt: new Date().toISOString(), edits: items }, null, 2)],
      { type: 'application/json' },
    );
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = 'backup_lancamento_estoque.json';
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  }
}
