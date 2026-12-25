import initSqlJs, { type Database, type SqlJsStatic } from 'sql.js';
import { collection, getDocs } from 'firebase/firestore';
import { db } from './firebase';

const IDB_NAME = 'sam_erp_sqlite_storage_v1';
const IDB_STORE = 'sqlite_files';
const IDB_KEY = 'main_db_binary';

let sqlModulePromise: Promise<SqlJsStatic> | null = null;
let sqliteDbInstance: Database | null = null;

export interface SqliteStats {
  ready: boolean;
  totalRows: number;
  dbSizeBytes: number;
  lastIndexedAt: string | null;
  tableCounts: Record<string, number>;
}

function openIdb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(IDB_NAME, 1);
    req.onupgradeneeded = () => {
      const idb = req.result;
      if (!idb.objectStoreNames.contains(IDB_STORE)) {
        idb.createObjectStore(IDB_STORE);
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function loadBinaryFromIdb(): Promise<Uint8Array | null> {
  try {
    const idb = await openIdb();
    return await new Promise((resolve, reject) => {
      const tx = idb.transaction(IDB_STORE, 'readonly');
      const store = tx.objectStore(IDB_STORE);
      const req = store.get(IDB_KEY);
      req.onsuccess = () => {
        const val = req.result;
        resolve(val instanceof Uint8Array ? val : null);
      };
      req.onerror = () => reject(req.error);
    });
  } catch {
    return null;
  }
}

async function saveBinaryToIdb(bytes: Uint8Array): Promise<void> {
  try {
    const idb = await openIdb();
    await new Promise<void>((resolve, reject) => {
      const tx = idb.transaction(IDB_STORE, 'readwrite');
      const store = tx.objectStore(IDB_STORE);
      const req = store.put(bytes, IDB_KEY);
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  } catch {
    // Ignore IDB persistence issues in restricted modes
  }
}

function ensureSchema(sqlite: Database): void {
  sqlite.run(`
    CREATE TABLE IF NOT EXISTS warehouses (
      id TEXT PRIMARY KEY,
      name TEXT NOT NULL,
      location TEXT,
      updated_at TEXT
    );
    CREATE TABLE IF NOT EXISTS categories (
      id TEXT PRIMARY KEY,
      name TEXT NOT NULL,
      warehouse_id TEXT,
      image_path TEXT,
      updated_at TEXT
    );
    CREATE TABLE IF NOT EXISTS products (
      id TEXT PRIMARY KEY,
      code TEXT,
      barcode TEXT,
      name TEXT NOT NULL,
      purchase_price REAL DEFAULT 0,
      selling_price REAL DEFAULT 0,
      quantity INTEGER DEFAULT 0,
      category_id TEXT,
      warehouse_id TEXT,
      updated_at TEXT
    );
    CREATE TABLE IF NOT EXISTS customers (
      id TEXT PRIMARY KEY,
      name TEXT NOT NULL,
      phone TEXT,
      city TEXT,
      updated_at TEXT
    );
    CREATE TABLE IF NOT EXISTS suppliers (
      id TEXT PRIMARY KEY,
      name TEXT NOT NULL,
      phone TEXT,
      updated_at TEXT
    );
    CREATE TABLE IF NOT EXISTS sales (
      id TEXT PRIMARY KEY,
      invoice_no TEXT NOT NULL,
      customer_name TEXT,
      total REAL DEFAULT 0,
      paid_amount REAL DEFAULT 0,
      remaining_amount REAL DEFAULT 0,
      payment_method TEXT,
      status TEXT,
      items_json TEXT,
      created_at TEXT
    );
    CREATE TABLE IF NOT EXISTS purchases (
      id TEXT PRIMARY KEY,
      order_no TEXT NOT NULL,
      supplier_name TEXT,
      total REAL DEFAULT 0,
      paid_amount REAL DEFAULT 0,
      remaining_amount REAL DEFAULT 0,
      status TEXT,
      items_json TEXT,
      created_at TEXT
    );
    CREATE TABLE IF NOT EXISTS expenses (
      id TEXT PRIMARY KEY,
      category TEXT,
      amount REAL DEFAULT 0,
      date TEXT,
      description TEXT
    );
    CREATE TABLE IF NOT EXISTS safes (
      id TEXT PRIMARY KEY,
      name TEXT NOT NULL,
      balance REAL DEFAULT 0,
      currency TEXT
    );
    CREATE TABLE IF NOT EXISTS sync_meta (
      key TEXT PRIMARY KEY,
      value TEXT
    );
  `);
}

function toIsoString(val: unknown): string {
  if (!val) return '';
  if (typeof val === 'string') return val;
  if (typeof val === 'object' && typeof (val as { toDate?: () => Date }).toDate === 'function') {
    return (val as { toDate: () => Date }).toDate().toISOString();
  }
  return '';
}

export async function getLocalSqliteDb(): Promise<Database> {
  if (sqliteDbInstance) {
    return sqliteDbInstance;
  }

  if (!sqlModulePromise) {
    sqlModulePromise = initSqlJs({
      locateFile: () => '/sql-wasm.wasm',
    }).catch((err) => {
      sqlModulePromise = null;
      throw err;
    });
  }

  const SQL = await sqlModulePromise;
  const savedBytes = await loadBinaryFromIdb();
  const instance = savedBytes ? new SQL.Database(savedBytes) : new SQL.Database();
  ensureSchema(instance);
  sqliteDbInstance = instance;
  return instance;
}

export async function syncCollectionsToLocalSqlite(): Promise<SqliteStats> {
  const sqlite = await getLocalSqliteDb();

  const [
    whSnap,
    catSnap,
    prodSnap,
    custSnap,
    suppSnap,
    saleSnap,
    purchSnap,
    expSnap,
    safeSnap,
  ] = await Promise.all([
    getDocs(collection(db, 'warehouses')),
    getDocs(collection(db, 'categories')),
    getDocs(collection(db, 'products')),
    getDocs(collection(db, 'customers')),
    getDocs(collection(db, 'suppliers')),
    getDocs(collection(db, 'sales')),
    getDocs(collection(db, 'purchases')),
    getDocs(collection(db, 'expenses')),
    getDocs(collection(db, 'safes')),
  ]);

  const syncedAt = new Date().toISOString();

  sqlite.run('BEGIN TRANSACTION;');
  try {
    sqlite.run(`
      DELETE FROM warehouses;
      DELETE FROM categories;
      DELETE FROM products;
      DELETE FROM customers;
      DELETE FROM suppliers;
      DELETE FROM sales;
      DELETE FROM purchases;
      DELETE FROM expenses;
      DELETE FROM safes;
    `);

    const whStmt = sqlite.prepare('INSERT OR REPLACE INTO warehouses (id, name, location, updated_at) VALUES (?, ?, ?, ?)');
    whSnap.docs.forEach((d) => {
      const v = d.data();
      whStmt.run([d.id, String(v.name || ''), String(v.location || ''), toIsoString(v.updatedAt || v.createdAt)]);
    });
    whStmt.free();

    const catStmt = sqlite.prepare('INSERT OR REPLACE INTO categories (id, name, warehouse_id, image_path, updated_at) VALUES (?, ?, ?, ?, ?)');
    catSnap.docs.forEach((d) => {
      const v = d.data();
      catStmt.run([d.id, String(v.name || ''), String(v.warehouseId || ''), String(v.imagePath || ''), toIsoString(v.updatedAt || v.createdAt)]);
    });
    catStmt.free();

    const prodStmt = sqlite.prepare('INSERT OR REPLACE INTO products (id, code, barcode, name, purchase_price, selling_price, quantity, category_id, warehouse_id, updated_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)');
    prodSnap.docs.forEach((d) => {
      const v = d.data();
      prodStmt.run([
        d.id,
        String(v.code || ''),
        String(v.barcode || ''),
        String(v.name || ''),
        Number(v.purchasePrice || 0),
        Number(v.sellingPrice || 0),
        Number(v.quantity || 0),
        String(v.categoryId || ''),
        String(v.warehouseId || ''),
        toIsoString(v.updatedAt || v.createdAt),
      ]);
    });
    prodStmt.free();

    const custStmt = sqlite.prepare('INSERT OR REPLACE INTO customers (id, name, phone, city, updated_at) VALUES (?, ?, ?, ?, ?)');
    custSnap.docs.forEach((d) => {
      const v = d.data();
      custStmt.run([d.id, String(v.name || ''), String(v.phone || ''), String(v.city || ''), toIsoString(v.updatedAt || v.createdAt)]);
    });
    custStmt.free();

    const suppStmt = sqlite.prepare('INSERT OR REPLACE INTO suppliers (id, name, phone, updated_at) VALUES (?, ?, ?, ?)');
    suppSnap.docs.forEach((d) => {
      const v = d.data();
      suppStmt.run([d.id, String(v.name || ''), String(v.phone || ''), toIsoString(v.updatedAt || v.createdAt)]);
    });
    suppStmt.free();

    const saleStmt = sqlite.prepare('INSERT OR REPLACE INTO sales (id, invoice_no, customer_name, total, paid_amount, remaining_amount, payment_method, status, items_json, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)');
    saleSnap.docs.forEach((d) => {
      const v = d.data();
      saleStmt.run([
        d.id,
        String(v.invoiceNo || ''),
        String(v.customerName || ''),
        Number(v.total || v.amount || 0),
        Number(v.paidAmount || 0),
        Number(v.remainingAmount || 0),
        String(v.paymentMethod || 'cash'),
        String(v.status || 'completed'),
        JSON.stringify(v.items || []),
        toIsoString(v.createdAt),
      ]);
    });
    saleStmt.free();

    const purchStmt = sqlite.prepare('INSERT OR REPLACE INTO purchases (id, order_no, supplier_name, total, paid_amount, remaining_amount, status, items_json, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)');
    purchSnap.docs.forEach((d) => {
      const v = d.data();
      purchStmt.run([
        d.id,
        String(v.orderNo || ''),
        String(v.supplierName || ''),
        Number(v.total || v.amount || 0),
        Number(v.paidAmount || 0),
        Number(v.remainingAmount || 0),
        String(v.status || 'completed'),
        JSON.stringify(v.items || []),
        toIsoString(v.createdAt),
      ]);
    });
    purchStmt.free();

    const expStmt = sqlite.prepare('INSERT OR REPLACE INTO expenses (id, category, amount, date, description) VALUES (?, ?, ?, ?, ?)');
    expSnap.docs.forEach((d) => {
      const v = d.data();
      expStmt.run([d.id, String(v.category || ''), Number(v.amount || 0), String(v.date || ''), String(v.description || '')]);
    });
    expStmt.free();

    const safeStmt = sqlite.prepare('INSERT OR REPLACE INTO safes (id, name, balance, currency) VALUES (?, ?, ?, ?)');
    safeSnap.docs.forEach((d) => {
      const v = d.data();
      safeStmt.run([d.id, String(v.name || ''), Number(v.balance || 0), String(v.currency || 'EGP')]);
    });
    safeStmt.free();

    sqlite.run("INSERT OR REPLACE INTO sync_meta (key, value) VALUES ('last_indexed_at', ?);", [syncedAt]);
    sqlite.run('COMMIT;');
  } catch (err) {
    sqlite.run('ROLLBACK;');
    throw err;
  }

  const exported = sqlite.export();
  await saveBinaryToIdb(exported);

  return readStatsFromDb(sqlite, exported.byteLength);
}

function readStatsFromDb(sqlite: Database, byteLength?: number): SqliteStats {
  const tables = ['warehouses', 'categories', 'products', 'customers', 'suppliers', 'sales', 'purchases', 'expenses', 'safes'];
  const tableCounts: Record<string, number> = {};
  let totalRows = 0;

  for (const tbl of tables) {
    const res = sqlite.exec(`SELECT COUNT(*) FROM ${tbl};`);
    const count = Number(res[0]?.values?.[0]?.[0] || 0);
    tableCounts[tbl] = count;
    totalRows += count;
  }

  const metaRes = sqlite.exec("SELECT value FROM sync_meta WHERE key = 'last_indexed_at';");
  const lastIndexedAt = metaRes[0]?.values?.[0]?.[0] ? String(metaRes[0].values[0][0]) : null;
  const dbSizeBytes = byteLength ?? sqlite.export().byteLength;

  return {
    ready: true,
    totalRows,
    dbSizeBytes,
    lastIndexedAt,
    tableCounts,
  };
}

export async function getLocalSqliteStats(): Promise<SqliteStats> {
  const sqlite = await getLocalSqliteDb();
  return readStatsFromDb(sqlite);
}

export async function exportSqliteDatabaseFile(): Promise<{ fileName: string; sizeBytes: number }> {
  const sqlite = await getLocalSqliteDb();
  const binary = sqlite.export();
  const dateStamp = new Date().toISOString().slice(0, 10);
  const fileName = `SAM_ERP_Local_${dateStamp}.sqlite`;

  const win = window as unknown as {
    showSaveFilePicker?: (opts: unknown) => Promise<{
      createWritable: () => Promise<{
        write: (data: BlobPart) => Promise<void>;
        close: () => Promise<void>;
      }>;
    }>;
  };

  const blobBytes = new Uint8Array(binary);

  if (typeof win.showSaveFilePicker === 'function') {
    try {
      const handle = await win.showSaveFilePicker({
        suggestedName: fileName,
        types: [
          {
            description: 'SQLite Database File (.sqlite)',
            accept: { 'application/x-sqlite3': ['.sqlite', '.db'] },
          },
        ],
      });
      const writable = await handle.createWritable();
      await writable.write(new Blob([blobBytes], { type: 'application/x-sqlite3' }));
      await writable.close();
      return { fileName, sizeBytes: binary.byteLength };
    } catch (err) {
      if ((err as DOMException)?.name === 'AbortError') {
        throw err;
      }
    }
  }

  const blob = new Blob([blobBytes], { type: 'application/x-sqlite3' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);

  return { fileName, sizeBytes: binary.byteLength };
}
