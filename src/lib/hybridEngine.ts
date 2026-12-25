import {
  collection,
  disableNetwork,
  doc,
  enableNetwork,
  getDocs,
  onSnapshot,
  onSnapshotsInSync,
  setDoc,
  waitForPendingWrites,
  writeBatch,
} from 'firebase/firestore';
import { db, isOfflinePersistenceActive } from './firebase';

export type HybridMode = 'hybrid-auto' | 'local-offline' | 'cloud';

export interface HybridPreferences {
  enabled: boolean;
  mode: HybridMode;
  desktopWideLayout: boolean;
  shortcutsEnabled: boolean;
  autoBackupReminderDays: number;
  lastBackupAt: string | null;
  lastSyncAt: string | null;
}

export interface StorageStats {
  usageBytes: number;
  quotaBytes: number;
  usageMB: string;
  quotaMB: string;
  percentUsed: number;
  persisted: boolean;
}

export interface LocalFirstSyncStatus {
  pendingWritesCount: number;
  pendingCollections: string[];
  servingFromLocalCache: boolean;
  lastSyncedAt: string | null;
}

const PREFS_KEY = 'sam_erp_hybrid_desktop_prefs_v1';

export const ACCOUNTING_COLLECTIONS = [
  'sales',
  'sales_returns',
  'held_sales',
  'purchases',
  'products',
  'categories',
  'warehouses',
  'customers',
  'customerPayments',
  'suppliers',
  'supplierPayments',
  'expenses',
  'safes',
  'fin_accounts',
  'fin_transactions',
  'settings',
  'invoice_settings',
] as const;

const TRACKED_SYNC_COLLECTIONS = [
  'sales',
  'sales_returns',
  'held_sales',
  'purchases',
  'products',
  'categories',
  'warehouses',
  'customers',
  'suppliers',
  'expenses',
  'safes',
  'fin_transactions',
] as const;

export const DEFAULT_HYBRID_PREFS: HybridPreferences = {
  enabled: true,
  mode: 'hybrid-auto',
  desktopWideLayout: true,
  shortcutsEnabled: true,
  autoBackupReminderDays: 7,
  lastBackupAt: null,
  lastSyncAt: null,
};

export function loadHybridPrefs(): HybridPreferences {
  try {
    const raw = localStorage.getItem(PREFS_KEY);
    if (!raw) return DEFAULT_HYBRID_PREFS;
    const parsed = JSON.parse(raw);
    return {
      ...DEFAULT_HYBRID_PREFS,
      ...parsed,
      mode:
        parsed.mode === 'local-offline' || parsed.mode === 'cloud' || parsed.mode === 'hybrid-auto'
          ? parsed.mode
          : 'hybrid-auto',
    };
  } catch {
    return DEFAULT_HYBRID_PREFS;
  }
}

export function saveHybridPrefs(prefs: HybridPreferences): void {
  try {
    localStorage.setItem(PREFS_KEY, JSON.stringify(prefs));
    window.dispatchEvent(new CustomEvent('sam-erp-hybrid-prefs-changed', { detail: prefs }));
  } catch {
    // Ignore storage quota errors
  }
}

export async function applyHybridNetworkMode(mode: HybridMode): Promise<void> {
  if (mode === 'local-offline') {
    await disableNetwork(db);
  } else {
    await enableNetwork(db);
  }
}

export async function forceCloudSyncNow(): Promise<string> {
  await enableNetwork(db);
  await waitForPendingWrites(db);
  const ts = new Date().toISOString();
  const prefs = loadHybridPrefs();
  saveHybridPrefs({ ...prefs, lastSyncAt: ts });
  return ts;
}

export function subscribeSnapshotsSynced(onSynced: (isoTime: string) => void): () => void {
  return onSnapshotsInSync(db, () => {
    const iso = new Date().toISOString();
    onSynced(iso);
  });
}

export function subscribeLocalFirstSyncStatus(
  onChange: (status: LocalFirstSyncStatus) => void
): () => void {
  const pendingDocsByCol: Record<string, number> = {};
  const fromCacheByCol: Record<string, boolean> = {};
  let lastSyncedAt = loadHybridPrefs().lastSyncAt;

  const emit = () => {
    const pendingCollections = Object.entries(pendingDocsByCol)
      .filter(([, count]) => count > 0)
      .map(([col]) => col);
    const pendingWritesCount = Object.values(pendingDocsByCol).reduce((sum, n) => sum + n, 0);
    const servingFromLocalCache = Object.values(fromCacheByCol).some(Boolean);
    onChange({
      pendingWritesCount,
      pendingCollections,
      servingFromLocalCache,
      lastSyncedAt,
    });
  };

  const unsubs = TRACKED_SYNC_COLLECTIONS.map((colName) =>
    onSnapshot(
      collection(db, colName),
      { includeMetadataChanges: true },
      (snapshot) => {
        let pendingCount = 0;
        snapshot.docs.forEach((d) => {
          if (d.metadata.hasPendingWrites) pendingCount += 1;
        });
        if (pendingCount === 0 && snapshot.metadata.hasPendingWrites) {
          pendingCount = 1;
        }
        pendingDocsByCol[colName] = pendingCount;
        fromCacheByCol[colName] = snapshot.metadata.fromCache;
        emit();
      },
      () => {
        // Non-blocking status listener fallback
      }
    )
  );

  const unsubSync = onSnapshotsInSync(db, () => {
    const hasPending = Object.values(pendingDocsByCol).some((c) => c > 0);
    if (!hasPending && navigator.onLine && loadHybridPrefs().mode !== 'local-offline') {
      lastSyncedAt = new Date().toISOString();
      const prefs = loadHybridPrefs();
      saveHybridPrefs({ ...prefs, lastSyncAt: lastSyncedAt });
    }
    emit();
  });

  emit();

  return () => {
    unsubs.forEach((u) => u());
    unsubSync();
  };
}

export function isLocalPersistenceReady(): boolean {
  return isOfflinePersistenceActive;
}

export async function requestPersistentStorage(): Promise<boolean> {
  try {
    if (navigator.storage && typeof navigator.storage.persist === 'function') {
      return await navigator.storage.persist();
    }
  } catch {
    // Ignore unsupported storage persist API
  }
  return false;
}

export async function getLocalStorageEstimate(): Promise<StorageStats> {
  let persisted = false;
  try {
    if (navigator.storage && typeof navigator.storage.persisted === 'function') {
      persisted = await navigator.storage.persisted();
    }
  } catch {
    persisted = false;
  }

  try {
    if (navigator.storage && typeof navigator.storage.estimate === 'function') {
      const est = await navigator.storage.estimate();
      const usage = est.usage || 0;
      const quota = est.quota || 0;
      const usageMB = (usage / (1024 * 1024)).toFixed(2);
      const quotaMB = (quota / (1024 * 1024)).toFixed(0);
      const percentUsed = quota > 0 ? Math.min(100, Number(((usage / quota) * 100).toFixed(2))) : 0;
      return {
        usageBytes: usage,
        quotaBytes: quota,
        usageMB,
        quotaMB,
        percentUsed,
        persisted,
      };
    }
  } catch {
    // Ignore unsupported storage estimate API
  }
  return {
    usageBytes: 0,
    quotaBytes: 0,
    usageMB: '0.00',
    quotaMB: '0',
    percentUsed: 0,
    persisted,
  };
}

function serializeValue(val: unknown): unknown {
  if (val === null || val === undefined) return val;
  if (typeof val === 'object') {
    const maybeTs = val as { toDate?: () => Date; seconds?: number; nanoseconds?: number };
    if (typeof maybeTs.toDate === 'function') {
      return { __samTimestamp: maybeTs.toDate().toISOString() };
    }
    if (Array.isArray(val)) {
      return val.map(serializeValue);
    }
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(val as Record<string, unknown>)) {
      out[k] = serializeValue(v);
    }
    return out;
  }
  return val;
}

function deserializeValue(val: unknown): unknown {
  if (val === null || val === undefined) return val;
  if (typeof val === 'object') {
    const obj = val as Record<string, unknown>;
    if (typeof obj.__samTimestamp === 'string') {
      return new Date(obj.__samTimestamp);
    }
    if (Array.isArray(val)) {
      return val.map(deserializeValue);
    }
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(obj)) {
      out[k] = deserializeValue(v);
    }
    return out;
  }
  return val;
}

export interface LocalVaultSnapshot {
  app: 'SAM ERP Hybrid Desktop Accounting';
  version: number;
  exportedAt: string;
  companyName: string;
  collections: Record<string, Array<{ id: string; data: Record<string, unknown> }>>;
  totalRecords: number;
}

export async function exportLocalVaultBackup(companyName: string): Promise<{
  fileName: string;
  totalRecords: number;
  savedViaFilePicker: boolean;
}> {
  const collectionsData: LocalVaultSnapshot['collections'] = {};
  let totalRecords = 0;

  for (const colName of ACCOUNTING_COLLECTIONS) {
    try {
      const snap = await getDocs(collection(db, colName));
      const docs = snap.docs.map((d) => ({
        id: d.id,
        data: serializeValue(d.data()) as Record<string, unknown>,
      }));
      collectionsData[colName] = docs;
      totalRecords += docs.length;
    } catch {
      collectionsData[colName] = [];
    }
  }

  const snapshot: LocalVaultSnapshot = {
    app: 'SAM ERP Hybrid Desktop Accounting',
    version: 1,
    exportedAt: new Date().toISOString(),
    companyName: companyName || 'SAM ERP',
    collections: collectionsData,
    totalRecords,
  };

  const jsonString = JSON.stringify(snapshot, null, 2);
  const dateStamp = new Date().toISOString().slice(0, 10);
  const fileName = `SAM_ERP_Hybrid_Backup_${dateStamp}.json`;

  let savedViaFilePicker = false;
  const win = window as unknown as {
    showSaveFilePicker?: (opts: unknown) => Promise<{
      createWritable: () => Promise<{
        write: (data: string) => Promise<void>;
        close: () => Promise<void>;
      }>;
    }>;
  };

  if (typeof win.showSaveFilePicker === 'function') {
    try {
      const handle = await win.showSaveFilePicker({
        suggestedName: fileName,
        types: [
          {
            description: 'SAM ERP Local Vault Backup (JSON)',
            accept: { 'application/json': ['.json'] },
          },
        ],
      });
      const writable = await handle.createWritable();
      await writable.write(jsonString);
      await writable.close();
      savedViaFilePicker = true;
    } catch (err) {
      // If user canceled file picker, rethrow abort cleanly; otherwise fall back to download
      if ((err as DOMException)?.name === 'AbortError') {
        throw err;
      }
    }
  }

  if (!savedViaFilePicker) {
    const blob = new Blob([jsonString], { type: 'application/json;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }

  const prefs = loadHybridPrefs();
  saveHybridPrefs({ ...prefs, lastBackupAt: snapshot.exportedAt });

  return { fileName, totalRecords, savedViaFilePicker };
}

export async function importLocalVaultBackup(file: File): Promise<{
  restoredRecords: number;
  collectionsCount: number;
}> {
  const text = await file.text();
  const parsed = JSON.parse(text) as Partial<LocalVaultSnapshot>;
  if (!parsed || typeof parsed !== 'object' || !parsed.collections) {
    throw new Error('INVALID_BACKUP_FILE');
  }

  const allowedSet = new Set<string>(ACCOUNTING_COLLECTIONS);
  let restoredRecords = 0;
  let collectionsCount = 0;

  for (const [colName, rows] of Object.entries(parsed.collections)) {
    if (!allowedSet.has(colName) || !Array.isArray(rows) || rows.length === 0) continue;
    collectionsCount += 1;

    // Commit in chunks of 400 to stay safely within Firestore batch limits
    for (let i = 0; i < rows.length; i += 400) {
      const slice = rows.slice(i, i + 400);
      const batch = writeBatch(db);
      for (const item of slice) {
        if (!item?.id || !item?.data || typeof item.data !== 'object') continue;
        const cleanData = deserializeValue(item.data) as Record<string, unknown>;
        batch.set(doc(db, colName, item.id), cleanData, { merge: true });
        restoredRecords += 1;
      }
      try {
        await batch.commit();
      } catch {
        // Fallback per-doc merge if a single record has a rule mismatch
        for (const item of slice) {
          if (!item?.id || !item?.data) continue;
          try {
            const cleanData = deserializeValue(item.data) as Record<string, unknown>;
            await setDoc(doc(db, colName, item.id), cleanData, { merge: true });
          } catch {
            // Skip invalid document without aborting entire restore
          }
        }
      }
    }
  }

  return { restoredRecords, collectionsCount };
}
