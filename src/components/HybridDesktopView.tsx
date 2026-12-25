import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  CheckCircle2,
  Cloud,
  CloudOff,
  Command,
  Database,
  Download,
  HardDrive,
  Keyboard,
  Laptop,
  Maximize2,
  RefreshCw,
  Search,
  ShieldCheck,
  Sparkles,
  Upload,
  Wifi,
  WifiOff,
  X,
} from 'lucide-react';
import { useOnlineStatus, usePWAInstall } from '../hooks/usePWAInstall';
import {
  applyHybridNetworkMode,
  exportLocalVaultBackup,
  forceCloudSyncNow,
  getLocalStorageEstimate,
  importLocalVaultBackup,
  isLocalPersistenceReady,
  loadHybridPrefs,
  requestPersistentStorage,
  saveHybridPrefs,
  subscribeLocalFirstSyncStatus,
  subscribeSnapshotsSynced,
  type HybridMode,
  type HybridPreferences,
  type LocalFirstSyncStatus,
  type StorageStats,
} from '../lib/hybridEngine';
import {
  exportSqliteDatabaseFile,
  getLocalSqliteStats,
  syncCollectionsToLocalSqlite,
  type SqliteStats,
} from '../lib/sqliteLocalEngine';

/* ============================================================================
 * 1. Mandatory In-App PWA / Desktop Install Button
 * ==========================================================================*/
export const PWAInstallButton: React.FC<{
  lang: 'ar' | 'en';
  compact?: boolean;
  showDesktopFallback?: boolean;
  fullWidth?: boolean;
}> = ({ lang, compact = false, showDesktopFallback = false, fullWidth = false }) => {
  const isAr = lang === 'ar';
  const { isInstallable, isInstalled, isIOS, isAndroid, install } = usePWAInstall();
  const [showGuide, setShowGuide] = useState(false);

  if (isInstalled) {
    return null;
  }

  const widthClass = fullWidth ? 'w-full min-h-[44px]' : '';

  if (isInstallable) {
    return (
      <button
        type="button"
        onClick={install}
        className={`inline-flex items-center justify-center gap-2 rounded-lg bg-slate-900 text-white font-bold hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0 ${widthClass} ${
          compact ? 'px-3 py-1.5 text-xs' : 'px-4 py-2.5 text-sm'
        }`}
      >
        <Download size={compact ? 14 : 16} />
        <span>
          {isAndroid
            ? isAr
              ? 'تثبيت التطبيق على الموبايل'
              : 'Install Mobile App'
            : isAr
              ? 'تثبيت التطبيق'
              : 'Install App'}
        </span>
      </button>
    );
  }

  if (isIOS || isAndroid || showDesktopFallback) {
    return (
      <>
        <button
          type="button"
          onClick={() => setShowGuide(true)}
          className={`inline-flex items-center justify-center gap-2 rounded-lg border border-slate-300 bg-white text-slate-800 font-bold hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0 ${widthClass} ${
            compact ? 'px-3 py-1.5 text-xs' : 'px-4 py-2.5 text-sm'
          }`}
        >
          <Laptop size={compact ? 14 : 16} />
          <span>
            {isIOS
              ? isAr
                ? 'تثبيت على iPhone / iPad'
                : 'Install on iOS'
              : isAndroid
                ? isAr
                  ? 'تثبيت على Android'
                  : 'Install on Android'
                : isAr
                  ? 'تثبيت على Windows / موبايل'
                  : 'Install App'}
          </span>
        </button>

        {showGuide && (
          <div
            className="fixed inset-0 z-[140] flex items-center justify-center bg-slate-950/60 p-4"
            dir={isAr ? 'rtl' : 'ltr'}
            onClick={() => setShowGuide(false)}
          >
            <div
              className="w-full max-w-md rounded-xl bg-white border border-slate-200 p-6 shadow-xl space-y-4"
              onClick={(e) => e.stopPropagation()}
            >
              <div className="flex items-center justify-between">
                <h3 className="text-base font-bold text-slate-900">
                  {isIOS
                    ? isAr
                      ? 'التثبيت على iPhone و iPad'
                      : 'Install on iPhone & iPad'
                    : isAndroid
                      ? isAr
                        ? 'التثبيت على موبايل Android'
                        : 'Install on Android'
                      : isAr
                        ? 'تثبيت SAM ERP على Windows والموبايل'
                        : 'Install SAM ERP on Windows & Mobile'}
                </h3>
                <button
                  type="button"
                  onClick={() => setShowGuide(false)}
                  aria-label={isAr ? 'إغلاق' : 'Close'}
                  className="p-1.5 rounded-lg text-slate-500 hover:bg-slate-100"
                >
                  <X size={18} />
                </button>
              </div>

              {isIOS ? (
                <ol className="space-y-2 text-sm text-slate-600 list-decimal list-inside leading-relaxed">
                  <li>
                    {isAr
                      ? 'اضغط على زر المشاركة (Share) في شريط متصفح Safari.'
                      : 'Tap the Share button in the Safari toolbar.'}
                  </li>
                  <li>
                    {isAr
                      ? 'اختر «إضافة إلى الشاشة الرئيسية» (Add to Home Screen).'
                      : 'Scroll down and tap Add to Home Screen.'}
                  </li>
                  <li>
                    {isAr
                      ? 'اضغط «إضافة» لفتح النظام كتطبيق مستقل بدون شريط المتصفح.'
                      : 'Tap Add to launch SAM ERP in standalone app mode.'}
                  </li>
                </ol>
              ) : isAndroid ? (
                <ol className="space-y-2 text-sm text-slate-600 list-decimal list-inside leading-relaxed">
                  <li>
                    {isAr
                      ? 'افتح رابط النظام مباشرة في متصفح Google Chrome (خارج نافذة المعاينة).'
                      : 'Open the app URL directly in Google Chrome.'}
                  </li>
                  <li>
                    {isAr
                      ? 'اضغط القائمة (⋮) في أعلى المتصفح ثم اختر «تثبيت التطبيق» أو «الإضافة إلى الشاشة الرئيسية».'
                      : 'Tap the browser menu (⋮) and choose Install app or Add to Home screen.'}
                  </li>
                  <li>
                    {isAr
                      ? 'سيعمل النظام كتطبيق موبايل مستقل ويدعم العمل دون إنترنت.'
                      : 'SAM ERP will launch as a standalone mobile app with offline support.'}
                  </li>
                </ol>
              ) : (
                <div className="space-y-3 text-sm text-slate-600 leading-relaxed">
                  <ol className="space-y-2 list-decimal list-inside">
                    <li>
                      {isAr
                        ? 'افتح رابط النظام مباشرة في Google Chrome أو Microsoft Edge (خارج نافذة المعاينة).'
                        : 'Open the app URL directly in Google Chrome or Microsoft Edge.'}
                    </li>
                    <li>
                      {isAr
                        ? 'اضغط أيقونة التثبيت في شريط العنوان أو اختر «تثبيت SAM ERP» من قائمة المتصفح.'
                        : 'Click the Install icon in the address bar or choose Install SAM ERP from the menu.'}
                    </li>
                    <li>
                      {isAr
                        ? 'سيظهر النظام كبرنامج مستقل على سطح المكتب وفي قائمة ابدأ ويعمل حتى بدون إنترنت.'
                        : 'SAM ERP will launch in its own desktop window with offline persistence.'}
                    </li>
                  </ol>
                  <div className="rounded-lg border border-slate-200 bg-slate-50 p-3 text-xs text-slate-700 space-y-1">
                    <div className="font-bold text-slate-900">
                      {isAr ? 'ملف تثبيت Windows EXE (Setup):' : 'Windows EXE Installer:'}
                    </div>
                    <p>
                      {isAr
                        ? 'المشروع مجهز بإعدادات Electron و electron-builder. لبناء ملف .exe نفّذ على Windows:'
                        : 'Electron and electron-builder configs are included. Build locally on Windows:'}
                    </p>
                    <code className="block font-mono text-[11px] bg-white border border-slate-200 rounded px-2 py-1 text-slate-900" dir="ltr">
                      npm run desktop:win
                    </code>
                  </div>
                </div>
              )}

              <button
                type="button"
                onClick={() => setShowGuide(false)}
                className="w-full rounded-lg bg-slate-900 py-2.5 text-sm font-bold text-white hover:bg-slate-800 transition-colors"
              >
                {isAr ? 'حسناً' : 'Got it'}
              </button>
            </div>
          </div>
        )}
      </>
    );
  }

  return null;
};

/* ============================================================================
 * 2. Offline / Local Mode Connectivity Banner
 * ==========================================================================*/
export const OfflineIndicator: React.FC<{
  lang: 'ar' | 'en';
  hybridMode: HybridMode;
  pendingWritesCount?: number;
  onReconnect?: () => void;
  hidden?: boolean;
}> = ({ lang, hybridMode, pendingWritesCount = 0, onReconnect, hidden = false }) => {
  const isOnline = useOnlineStatus();
  const isAr = lang === 'ar';

  if (hidden || (isOnline && hybridMode !== 'local-offline' && pendingWritesCount === 0)) {
    return null;
  }

  const isManualOffline = isOnline && hybridMode === 'local-offline';
  const isSyncingPendingOnline = isOnline && hybridMode !== 'local-offline' && pendingWritesCount > 0;

  return (
    <div
      dir={isAr ? 'rtl' : 'ltr'}
      className="fixed bottom-20 lg:bottom-4 left-3 right-3 sm:left-4 sm:right-auto sm:max-w-lg z-[60] flex items-center justify-between gap-3 rounded-xl border border-amber-300 bg-amber-50 px-3.5 sm:px-4 py-2.5 text-xs font-bold text-amber-900 shadow-lg"
    >
      <div className="flex items-center gap-2 min-w-0">
        {isManualOffline || isSyncingPendingOnline ? (
          <HardDrive size={16} className="shrink-0 text-amber-700" />
        ) : (
          <WifiOff size={16} className="shrink-0 text-amber-700" />
        )}
        <span className="truncate">
          {isSyncingPendingOnline
            ? isAr
              ? `جاري مزامنة ${pendingWritesCount} سجل محلي مع السحابة...`
              : `Syncing ${pendingWritesCount} local record(s) to cloud...`
            : isManualOffline
              ? isAr
                ? `الوضع المحلي (Local-First) مفعل${pendingWritesCount > 0 ? ` — ${pendingWritesCount} سجل بانتظار المزامنة` : ' — الحفظ محلياً على جهازك'}`
                : `Local-First Offline Mode active${pendingWritesCount > 0 ? ` — ${pendingWritesCount} pending sync` : ' — saving locally'}`
              : isAr
                ? `العمل بدون إنترنت${pendingWritesCount > 0 ? ` (${pendingWritesCount} سجل محفوظ محلياً)` : ' — الحفظ محلياً والمزامنة تلقائياً عند العودة'}`
                : `Working Offline${pendingWritesCount > 0 ? ` (${pendingWritesCount} saved locally)` : ' — changes saved locally'}`}
        </span>
      </div>
      {(isManualOffline || isSyncingPendingOnline) && onReconnect && (
        <button
          type="button"
          onClick={onReconnect}
          className="px-2.5 py-1 rounded-md bg-amber-700 text-white hover:bg-amber-800 whitespace-nowrap shrink-0 transition-colors"
        >
          {isAr ? 'مزامنة الآن' : 'Sync Now'}
        </button>
      )}
    </div>
  );
};

/* ============================================================================
 * 3. Desktop Quick Command Palette (Ctrl+K / Alt+K)
 * ==========================================================================*/
export interface CommandPaletteItem {
  id: string;
  label: string;
  category: string;
  shortcut?: string;
  onSelect: () => void;
}

export const DesktopCommandPalette: React.FC<{
  isOpen: boolean;
  onClose: () => void;
  lang: 'ar' | 'en';
  items: CommandPaletteItem[];
}> = ({ isOpen, onClose, lang, items }) => {
  const isAr = lang === 'ar';
  const [queryText, setQueryText] = useState('');
  const [activeIndex, setActiveIndex] = useState(0);
  const inputRef = useRef<HTMLInputElement>(null);

  const filtered = useMemo(() => {
    const q = queryText.trim().toLowerCase();
    if (!q) return items.slice(0, 14);
    return items
      .filter(
        (it) =>
          it.label.toLowerCase().includes(q) ||
          it.category.toLowerCase().includes(q) ||
          (it.shortcut && it.shortcut.toLowerCase().includes(q))
      )
      .slice(0, 16);
  }, [items, queryText]);

  useEffect(() => {
    if (isOpen) {
      setQueryText('');
      setActiveIndex(0);
      setTimeout(() => inputRef.current?.focus(), 20);
    }
  }, [isOpen]);

  useEffect(() => {
    if (activeIndex >= filtered.length) {
      setActiveIndex(0);
    }
  }, [filtered.length, activeIndex]);

  if (!isOpen) return null;

  const handleKeyDown = (e: React.KeyboardEvent) => {
    if (e.key === 'Escape') {
      e.preventDefault();
      onClose();
    } else if (e.key === 'ArrowDown') {
      e.preventDefault();
      setActiveIndex((prev) => (filtered.length > 0 ? (prev + 1) % filtered.length : 0));
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      setActiveIndex((prev) =>
        filtered.length > 0 ? (prev - 1 + filtered.length) % filtered.length : 0
      );
    } else if (e.key === 'Enter' && filtered[activeIndex]) {
      e.preventDefault();
      filtered[activeIndex].onSelect();
      onClose();
    }
  };

  return (
    <div
      className="fixed inset-0 z-[150] flex items-start justify-center bg-slate-950/55 pt-16 sm:pt-24 p-4"
      dir={isAr ? 'rtl' : 'ltr'}
      onClick={onClose}
    >
      <div
        className="w-full max-w-xl rounded-xl bg-white border border-slate-200 shadow-2xl overflow-hidden"
        onClick={(e) => e.stopPropagation()}
        onKeyDown={handleKeyDown}
      >
        <div className="flex items-center gap-3 px-4 py-3 border-b border-slate-200">
          <Search size={18} className="text-slate-400 shrink-0" />
          <input
            ref={inputRef}
            type="text"
            value={queryText}
            onChange={(e) => setQueryText(e.target.value)}
            placeholder={
              isAr
                ? 'اكتب اسم شاشة، عميل، صنف، أو أمر محاسبي... (Esc للإغلاق)'
                : 'Jump to module, customer, item, or action... (Esc to close)'
            }
            className="flex-1 bg-transparent text-sm font-medium text-slate-900 placeholder:text-slate-400 outline-none"
          />
          <button
            type="button"
            onClick={onClose}
            className="p-1 rounded-md text-slate-400 hover:text-slate-700 hover:bg-slate-100"
          >
            <X size={16} />
          </button>
        </div>

        <div className="max-h-80 overflow-y-auto divide-y divide-slate-100">
          {filtered.length === 0 ? (
            <div className="p-8 text-center text-sm text-slate-500">
              {isAr ? 'لا توجد نتائج مطابقة' : 'No matching commands found'}
            </div>
          ) : (
            filtered.map((item, idx) => (
              <button
                key={item.id}
                type="button"
                onClick={() => {
                  item.onSelect();
                  onClose();
                }}
                onMouseEnter={() => setActiveIndex(idx)}
                className={`w-full px-4 py-2.5 flex items-center justify-between gap-3 text-sm transition-colors ${
                  idx === activeIndex ? 'bg-slate-100 text-slate-950' : 'text-slate-700 hover:bg-slate-50'
                }`}
              >
                <div className="flex items-center gap-2 min-w-0">
                  <span className="font-semibold truncate">{item.label}</span>
                  <span className="text-xs text-slate-400 shrink-0">· {item.category}</span>
                </div>
                {item.shortcut && (
                  <kbd className="font-mono text-[11px] font-bold text-slate-500 bg-white border border-slate-200 rounded px-1.5 py-0.5 shrink-0">
                    {item.shortcut}
                  </kbd>
                )}
              </button>
            ))
          )}
        </div>
      </div>
    </div>
  );
};

/* ============================================================================
 * 4. Full Hybrid Desktop Accounting System Control Center
 * ==========================================================================*/
export interface HybridDesktopViewProps {
  lang: 'ar' | 'en';
  companyName: string;
  prefs: HybridPreferences;
  onUpdatePrefs: (next: HybridPreferences) => void;
  onNavigate: (view: string) => void;
  onOpenCommandPalette: () => void;
  recordCounts: {
    products: number;
    customers: number;
    suppliers: number;
    heldSales: number;
  };
}

export const HybridDesktopView: React.FC<HybridDesktopViewProps> = ({
  lang,
  companyName,
  prefs,
  onUpdatePrefs,
  onNavigate,
  onOpenCommandPalette,
  recordCounts,
}) => {
  const isAr = lang === 'ar';
  const isOnline = useOnlineStatus();
  const { isStandalone, isInstallable, isElectron } = usePWAInstall();

  const [storageStats, setStorageStats] = useState<StorageStats | null>(null);
  const [sqliteStats, setSqliteStats] = useState<SqliteStats | null>(null);
  const [sqliteSyncing, setSqliteSyncing] = useState(false);
  const [sqliteExporting, setSqliteExporting] = useState(false);
  const [aiPrompt, setAiPrompt] = useState('');
  const [aiLoading, setAiLoading] = useState(false);
  const [aiReply, setAiReply] = useState<string | null>(null);
  const [syncing, setSyncing] = useState(false);
  const [backingUp, setBackingUp] = useState(false);
  const [restoring, setRestoring] = useState(false);
  const [lockingStorage, setLockingStorage] = useState(false);
  const [lastSyncedAt, setLastSyncedAt] = useState<string | null>(prefs.lastSyncAt);
  const [localSyncStatus, setLocalSyncStatus] = useState<LocalFirstSyncStatus>({
    pendingWritesCount: 0,
    pendingCollections: [],
    servingFromLocalCache: false,
    lastSyncedAt: prefs.lastSyncAt,
  });
  const [feedback, setFeedback] = useState<{ type: 'success' | 'error'; text: string } | null>(
    null
  );
  const fileInputRef = useRef<HTMLInputElement>(null);

  const persistenceActive = isLocalPersistenceReady();

  useEffect(() => {
    let active = true;
    getLocalStorageEstimate().then((est) => {
      if (active) setStorageStats(est);
    });
    getLocalSqliteStats()
      .then((stats) => {
        if (active) setSqliteStats(stats);
      })
      .catch(() => {});
    const unsub = subscribeSnapshotsSynced((iso) => {
      if (active) setLastSyncedAt(iso);
    });
    const unsubLocalStatus = subscribeLocalFirstSyncStatus((status) => {
      if (active) {
        setLocalSyncStatus(status);
        if (status.lastSyncedAt) setLastSyncedAt(status.lastSyncedAt);
      }
    });
    return () => {
      active = false;
      unsub();
      unsubLocalStatus();
    };
  }, []);

  const handleProtectLocalStorage = async () => {
    setLockingStorage(true);
    try {
      const granted = await requestPersistentStorage();
      const est = await getLocalStorageEstimate();
      setStorageStats(est);
      showToast(
        granted ? 'success' : 'error',
        granted
          ? isAr
            ? 'تم تأمين قاعدة البيانات المحلية (IndexedDB) ضد المسح التلقائي من المتصفح.'
            : 'Local IndexedDB database is now protected against automatic browser eviction.'
          : isAr
            ? 'لم يمنح المتصفح صلاحية القفل الدائم بعد (قم بتثبيت التطبيق أو تكرار الاستخدام).'
            : 'Persistent storage permission was not granted yet by the browser.'
      );
    } finally {
      setLockingStorage(false);
    }
  };

  const showToast = (type: 'success' | 'error', text: string) => {
    setFeedback({ type, text });
  };

  const handleChangeMode = async (mode: HybridMode) => {
    try {
      await applyHybridNetworkMode(mode);
      const next: HybridPreferences = { ...prefs, enabled: true, mode };
      saveHybridPrefs(next);
      onUpdatePrefs(next);
      showToast(
        'success',
        mode === 'local-offline'
          ? isAr
            ? 'تم التحويل إلى الوضع المحلي الكامل (أوفلاين) — جميع الفواتير تحفظ محلياً حتى إعادة المزامنة.'
            : 'Switched to Local Offline Mode — all entries save locally until you reconnect.'
          : mode === 'hybrid-auto'
            ? isAr
              ? 'تم تفعيل الوضع الهجين التلقائي (تخزين محلي فوري + مزامنة سحابية تلقائية).'
              : 'Hybrid Auto mode activated (local IndexedDB cache + automatic cloud sync).'
            : isAr
              ? 'تم التحويل إلى الوضع السحابي المباشر.'
              : 'Switched to Direct Cloud Sync mode.'
      );
    } catch {
      showToast(
        'error',
        isAr ? 'تعذر تغيير وضع الاتصال حالياً.' : 'Unable to switch connectivity mode right now.'
      );
    }
  };

  const handleSyncNow = async () => {
    setSyncing(true);
    try {
      const ts = await forceCloudSyncNow();
      setLastSyncedAt(ts);
      const next: HybridPreferences = {
        ...prefs,
        mode: prefs.mode === 'local-offline' ? 'hybrid-auto' : prefs.mode,
        lastSyncAt: ts,
      };
      saveHybridPrefs(next);
      onUpdatePrefs(next);

      let sqliteRows = sqliteStats?.totalRows || 0;
      try {
        const nextSqlite = await syncCollectionsToLocalSqlite();
        setSqliteStats(nextSqlite);
        sqliteRows = nextSqlite.totalRows;
      } catch {
        // Keep cloud sync successful even if local SQLite re-index is skipped
      }

      fetch('/api/sync/checkpoint', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          deviceId: typeof navigator !== 'undefined' ? navigator.userAgent.slice(0, 48) : 'desktop',
          pendingCount: localSyncStatus.pendingWritesCount,
          sqliteRows,
        }),
      }).catch(() => {});

      const est = await getLocalStorageEstimate();
      setStorageStats(est);
      showToast(
        'success',
        isAr
          ? `تمت المزامنة السحابية وتحديث قاعدة SQLite المحلية (${sqliteRows.toLocaleString()} سجل) بنجاح.`
          : `Cloud ledgers & local SQLite (${sqliteRows.toLocaleString()} rows) synchronized successfully.`
      );
    } catch {
      showToast(
        'error',
        isAr
          ? 'الجهاز غير متصل بالإنترنت حالياً؛ تم حفظ التعديلات محلياً وستُزامن تلقائياً فور عودة الاتصال.'
          : 'Device is offline; local changes remain safely cached and will sync automatically.'
      );
    } finally {
      setSyncing(false);
    }
  };

  const handleSyncLocalSqlite = async () => {
    setSqliteSyncing(true);
    try {
      const stats = await syncCollectionsToLocalSqlite();
      setSqliteStats(stats);
      showToast(
        'success',
        isAr
          ? `تم تحديث قاعدة بيانات SQLite المحلية (${stats.totalRows.toLocaleString()} سجل — ${(stats.dbSizeBytes / 1024).toFixed(1)} KB).`
          : `Local SQLite database updated (${stats.totalRows.toLocaleString()} rows — ${(stats.dbSizeBytes / 1024).toFixed(1)} KB).`
      );
    } catch {
      showToast(
        'error',
        isAr ? 'تعذر فهرسة قاعدة بيانات SQLite المحلية حالياً.' : 'Failed to index local SQLite database.'
      );
    } finally {
      setSqliteSyncing(false);
    }
  };

  const handleExportSqlite = async () => {
    setSqliteExporting(true);
    try {
      const stats = await syncCollectionsToLocalSqlite();
      setSqliteStats(stats);
      const out = await exportSqliteDatabaseFile();
      showToast(
        'success',
        isAr
          ? `تم تصدير ملف قاعدة البيانات المحلي ${out.fileName} (${(out.sizeBytes / 1024).toFixed(1)} KB)`
          : `Exported local SQLite database ${out.fileName} (${(out.sizeBytes / 1024).toFixed(1)} KB)`
      );
    } catch (err) {
      if ((err as DOMException)?.name !== 'AbortError') {
        showToast(
          'error',
          isAr ? 'فشل تصدير ملف SQLite المحلي.' : 'Failed to export local SQLite database file.'
        );
      }
    } finally {
      setSqliteExporting(false);
    }
  };

  const handleAskAiAnalyst = async (customQuestion?: string) => {
    const promptText = (customQuestion ?? aiPrompt).trim();
    if (!promptText) return;
    setAiLoading(true);
    setAiReply(null);
    try {
      const res = await fetch('/api/ai/insights', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          prompt: promptText,
          lang,
          erpContext: {
            companyName,
            productsCount: recordCounts.products,
            customersCount: recordCounts.customers,
            suppliersCount: recordCounts.suppliers,
            heldSalesCount: recordCounts.heldSales,
            sqliteRows: sqliteStats?.totalRows || 0,
            sqliteTables: sqliteStats?.tableCounts || {},
            pendingLocalWrites: localSyncStatus.pendingWritesCount,
            hybridMode: prefs.mode,
          },
        }),
      });
      const rawText = await res.text();
      let parsed: { reply?: string; error?: string } = {};
      try {
        parsed = JSON.parse(rawText);
      } catch {
        throw new Error(isAr ? 'خدمة التحليل غير متاحة حالياً.' : 'AI endpoint returned an invalid response.');
      }
      if (!res.ok) {
        throw new Error(parsed.error || (isAr ? 'تعذر الحصول على رد الذكاء الاصطناعي.' : 'AI request failed.'));
      }
      setAiReply(parsed.reply || '');
    } catch (err: any) {
      showToast('error', err?.message || (isAr ? 'فشل الاتصال بخدمة الذكاء الاصطناعي.' : 'AI request failed.'));
    } finally {
      setAiLoading(false);
    }
  };

  const handleExportLocalVault = async () => {
    setBackingUp(true);
    try {
      const result = await exportLocalVaultBackup(companyName);
      const updated = loadHybridPrefs();
      onUpdatePrefs(updated);
      showToast(
        'success',
        isAr
          ? `تم حفظ النسخة المحلية (${result.totalRecords.toLocaleString()} سجل) باسم ${result.fileName}`
          : `Saved local vault backup (${result.totalRecords.toLocaleString()} records) as ${result.fileName}`
      );
    } catch (err) {
      if ((err as DOMException)?.name !== 'AbortError') {
        showToast(
          'error',
          isAr ? 'فشل تصدير النسخة المحلية.' : 'Failed to export local vault backup.'
        );
      }
    } finally {
      setBackingUp(false);
    }
  };

  const handleImportLocalVault = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    setRestoring(true);
    try {
      const res = await importLocalVaultBackup(file);
      showToast(
        'success',
        isAr
          ? `تمت استعادة ${res.restoredRecords.toLocaleString()} سجل عبر ${res.collectionsCount} دفتر محاسبي بنجاح.`
          : `Restored ${res.restoredRecords.toLocaleString()} records across ${res.collectionsCount} ledgers.`
      );
    } catch {
      showToast(
        'error',
        isAr
          ? 'ملف النسخة الاحتياطية غير صالح. يرجى اختيار ملف JSON صادر من النظام.'
          : 'Invalid backup file. Please select a SAM ERP JSON vault snapshot.'
      );
    } finally {
      setRestoring(false);
    }
  };

  const togglePref = (key: 'desktopWideLayout' | 'shortcutsEnabled') => {
    const next = { ...prefs, [key]: !prefs[key] };
    saveHybridPrefs(next);
    onUpdatePrefs(next);
  };

  const shortcutsList = [
    { key: 'Ctrl + K', ar: 'لوحة الأوامر والانتقال السريع', en: 'Quick Command Launcher', view: null },
    { key: 'F1', ar: 'شاشة المبيعات ونقطة البيع (POS)', en: 'Sales & POS Screen', view: 'sales' },
    { key: 'F10 / Ctrl+P', ar: 'حفظ وطباعة الفاتورة مباشرة (داخل المبيعات)', en: 'Direct Save & Print (in POS)', view: 'sales' },
    { key: 'Ctrl + S', ar: 'حفظ سريع للفاتورة بدون تأكيد (داخل المبيعات)', en: 'Quick Save Invoice (in POS)', view: 'sales' },
    { key: 'F2', ar: 'حجوزات الفواتير (إكسل)', en: 'Held Invoices (Excel)', view: 'held_sales' },
    { key: 'F3', ar: 'إدارة المشتريات (إكسل)', en: 'Purchases Workbook', view: 'purchases' },
    { key: 'F4', ar: 'دليل العملاء (إكسل)', en: 'Customers Workbook', view: 'customers' },
    { key: 'F6', ar: 'الحسابات المالية والخزينة', en: 'Financial Accounts & Treasury', view: 'accounts' },
    { key: 'F7', ar: 'مركز التقارير والطباعة PDF', en: 'Reports & PDF Center', view: 'reports' },
    { key: 'F8', ar: 'سجل الموردين (إكسل)', en: 'Suppliers Workbook', view: 'suppliers' },
    { key: 'F9', ar: 'سجل المصروفات (إكسل)', en: 'Expenses Workbook', view: 'expenses' },
    { key: 'Alt + S', ar: 'مزامنة فورية مع السحابة', en: 'Force Cloud Sync Now', view: 'sync' },
  ];

  const formatTime = (iso: string | null) => {
    if (!iso) return isAr ? 'لم يتم بعد' : 'Not yet';
    try {
      return new Date(iso).toLocaleString(isAr ? 'ar-EG' : 'en-US', {
        dateStyle: 'short',
        timeStyle: 'short',
      });
    } catch {
      return iso;
    }
  };

  return (
    <div className="space-y-6 pb-8" dir={isAr ? 'rtl' : 'ltr'}>
      {/* Header Row */}
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 border-b border-slate-200 pb-5">
        <div className="space-y-1">
          <h1 className="text-2xl font-bold tracking-tight text-slate-900">
            {isAr
              ? 'النظام المحاسبي الهجين المحلي أولاً (Local-First)'
              : 'Local-First Hybrid Desktop Accounting System'}
          </h1>
          <p className="text-sm text-slate-500">
            {isAr
              ? 'تنفيذ فوري للعمليات في قاعدة البيانات المحلية (IndexedDB) + طابور مزامنة سحابية تلقائي + نسخ احتياطي على الجهاز.'
              : 'Instant local IndexedDB reads/writes, automatic outbox cloud sync, persistent storage protection, and local vault backups.'}
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2.5 shrink-0">
          <PWAInstallButton lang={lang} showDesktopFallback />
          <button
            type="button"
            onClick={handleSyncNow}
            disabled={syncing}
            className="inline-flex items-center gap-2 rounded-lg bg-emerald-600 px-4 py-2.5 text-sm font-bold text-white hover:bg-emerald-700 disabled:opacity-60 transition-colors whitespace-nowrap shrink-0"
          >
            <RefreshCw size={16} className={syncing ? 'animate-spin' : ''} />
            <span>
              {syncing
                ? isAr
                  ? 'جاري المزامنة...'
                  : 'Syncing...'
                : localSyncStatus.pendingWritesCount > 0
                  ? isAr
                    ? `مزامنة المعلق (${localSyncStatus.pendingWritesCount})`
                    : `Sync Pending (${localSyncStatus.pendingWritesCount})`
                  : isAr
                    ? 'مزامنة الآن'
                    : 'Sync Now'}
            </span>
          </button>
        </div>
      </div>

      {/* Feedback Banner */}
      {feedback && (
        <div
          className={`flex items-center justify-between gap-3 rounded-xl border px-4 py-3 text-sm font-semibold ${
            feedback.type === 'success'
              ? 'border-emerald-200 bg-emerald-50 text-emerald-900'
              : 'border-rose-200 bg-rose-50 text-rose-900'
          }`}
        >
          <span>{feedback.text}</span>
          <button
            type="button"
            onClick={() => setFeedback(null)}
            className="p-1 rounded hover:bg-black/5 shrink-0"
          >
            <X size={16} />
          </button>
        </div>
      )}

      {/* Key Metrics Strip (Single-elevation, tabular numerals) */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
        <div className="rounded-xl border border-slate-200 bg-white p-4 space-y-1.5">
          <div className="flex items-center justify-between text-xs font-semibold text-slate-500">
            <span>{isAr ? 'حالة المزامنة وطابور المحلي' : 'Local-First Outbox & Sync'}</span>
            {isOnline && prefs.mode !== 'local-offline' ? (
              <Wifi size={16} className="text-emerald-600" />
            ) : (
              <WifiOff size={16} className="text-amber-600" />
            )}
          </div>
          <div className="text-lg font-bold text-slate-900">
            {localSyncStatus.pendingWritesCount > 0
              ? isAr
                ? `${localSyncStatus.pendingWritesCount} معلق محلياً`
                : `${localSyncStatus.pendingWritesCount} Local Pending`
              : !isOnline
                ? isAr
                  ? 'أوفلاين (محلي)'
                  : 'Offline (Local)'
                : prefs.mode === 'local-offline'
                  ? isAr
                    ? 'وضع محلي يدوي'
                    : 'Manual Local Mode'
                  : isAr
                    ? 'متصل ومتزامن 100%'
                    : 'Online & Synced'}
          </div>
          <div className="text-xs text-slate-500 font-mono tabular-nums">
            {localSyncStatus.pendingCollections.length > 0
              ? `${isAr ? 'بانتظار الرفع:' : 'Pending:'} ${localSyncStatus.pendingCollections.join(', ')}`
              : `${isAr ? 'آخر مزامنة:' : 'Last sync:'} ${formatTime(lastSyncedAt)}`}
          </div>
        </div>

        <div className="rounded-xl border border-slate-200 bg-white p-4 space-y-1.5">
          <div className="flex items-center justify-between text-xs font-semibold text-slate-500">
            <span>{isAr ? 'قاعدة البيانات المحلية' : 'Local Database Cache'}</span>
            <Database size={16} className={persistenceActive ? 'text-emerald-600' : 'text-amber-600'} />
          </div>
          <div className="text-lg font-bold text-slate-900">
            {persistenceActive
              ? isAr
                ? 'IndexedDB مفعّل'
                : 'IndexedDB Active'
              : isAr
                ? 'ذاكرة الجلسة'
                : 'Memory Cache'}
          </div>
          <div className="flex items-center justify-between gap-2 text-xs text-slate-500 font-mono tabular-nums">
            <span>
              {storageStats
                ? `${storageStats.usageMB} MB / ${storageStats.quotaMB} MB`
                : isAr
                  ? 'جاري القياس...'
                  : 'Calculating...'}
            </span>
            {storageStats?.persisted ? (
              <span className="text-emerald-700 font-sans font-bold">
                {isAr ? 'محمي' : 'Locked'}
              </span>
            ) : (
              <button
                type="button"
                onClick={handleProtectLocalStorage}
                disabled={lockingStorage}
                className="text-indigo-600 hover:underline font-sans font-bold"
              >
                {lockingStorage ? '...' : isAr ? 'حماية التخزين' : 'Protect'}
              </button>
            )}
          </div>
        </div>

        <div className="rounded-xl border border-slate-200 bg-white p-4 space-y-1.5">
          <div className="flex items-center justify-between text-xs font-semibold text-slate-500">
            <span>{isAr ? 'بيئة سطح المكتب' : 'Desktop Runtime'}</span>
            <Laptop size={16} className="text-slate-700" />
          </div>
          <div className="text-lg font-bold text-slate-900">
            {isElectron
              ? isAr
                ? 'تطبيق Windows (EXE)'
                : 'Windows App (EXE)'
              : isStandalone
                ? isAr
                  ? 'تطبيق مستقل مثبت'
                  : 'Standalone App'
                : isInstallable
                  ? isAr
                    ? 'جاهز للتثبيت الآن'
                    : 'Ready to Install'
                  : isAr
                    ? 'وضع الويب الهجين'
                    : 'Hybrid Web Mode'}
          </div>
          <div className="text-xs text-slate-500">
            {isElectron
              ? isAr
                ? 'يعمل عبر Electron المحلي'
                : 'Running inside Electron'
              : isStandalone
                ? isAr
                  ? 'يعمل بنافذة مستقلة'
                  : 'Running in desktop window'
                : isAr
                  ? 'يدعم التثبيت والعمل أوفلاين'
                  : 'Installable & offline ready'}
          </div>
        </div>

        <div className="rounded-xl border border-slate-200 bg-white p-4 space-y-1.5">
          <div className="flex items-center justify-between text-xs font-semibold text-slate-500">
            <span>{isAr ? 'السجلات المزامنة محلياً' : 'Cached Ledger Records'}</span>
            <ShieldCheck size={16} className="text-emerald-600" />
          </div>
          <div className="text-lg font-bold text-slate-900 font-mono tabular-nums">
            {(
              recordCounts.products +
              recordCounts.customers +
              recordCounts.suppliers +
              recordCounts.heldSales
            ).toLocaleString()}
          </div>
          <div className="text-xs text-slate-500 font-mono tabular-nums">
            {isAr
              ? `${recordCounts.products} صنف · ${recordCounts.customers} عميل · ${recordCounts.suppliers} مورد`
              : `${recordCounts.products} items · ${recordCounts.customers} clients · ${recordCounts.suppliers} vendors`}
          </div>
        </div>
      </div>

      {/* Main 2-Column Hybrid Architecture Grid */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 items-start">
        {/* Operating Mode & Local Vault Backup (7 cols) */}
        <div className="lg:col-span-7 space-y-6">
          {/* Mode Selector */}
          <section className="rounded-xl border border-slate-200 bg-white p-5 space-y-4">
            <div>
              <h2 className="text-base font-bold text-slate-900">
                {isAr ? 'وضع تشغيل النظام الهجين' : 'Hybrid Operating Mode'}
              </h2>
              <p className="text-xs text-slate-500 mt-0.5">
                {isAr
                  ? 'تحكم في كيفية حفظ الفواتير والقيود بين جهازك المحلي والسحابة.'
                  : 'Control how invoices and accounting entries synchronize between local storage and cloud.'}
              </p>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
              {(
                [
                  {
                    id: 'hybrid-auto' as HybridMode,
                    icon: <RefreshCw size={18} />,
                    titleAr: 'هجين تلقائي (موصى به)',
                    titleEn: 'Hybrid Auto (Recommended)',
                    descAr: 'حفظ محلي فوري مع مزامنة سحابية تلقائية عند توفر الإنترنت.',
                    descEn: 'Instant local writes with automatic cloud sync whenever online.',
                  },
                  {
                    id: 'local-offline' as HybridMode,
                    icon: <CloudOff size={18} />,
                    titleAr: 'محلي بالكامل (أوفلاين)',
                    titleEn: 'Local Offline Mode',
                    descAr: 'فصل المزامنة مؤقتاً للعمل المحلي السريع ثم المزامنة لاحقاً.',
                    descEn: 'Pause network sync for local-only desktop work; sync on demand.',
                  },
                  {
                    id: 'cloud' as HybridMode,
                    icon: <Cloud size={18} />,
                    titleAr: 'سحابي مباشر',
                    titleEn: 'Direct Cloud Sync',
                    descAr: 'مزامنة لحظية مباشرة بين جميع الفروع والكاشير المتعدد.',
                    descEn: 'Continuous live cloud sync across branches and terminals.',
                  },
                ] as const
              ).map((option) => {
                const active = prefs.mode === option.id;
                return (
                  <button
                    key={option.id}
                    type="button"
                    onClick={() => handleChangeMode(option.id)}
                    className={`text-start p-4 rounded-xl border transition-all flex flex-col gap-2 ${
                      active
                        ? 'border-emerald-600 bg-emerald-50/50 text-slate-900'
                        : 'border-slate-200 bg-white text-slate-700 hover:border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    <div className="flex items-center justify-between w-full">
                      <span className={active ? 'text-emerald-700' : 'text-slate-500'}>
                        {option.icon}
                      </span>
                      {active && <CheckCircle2 size={16} className="text-emerald-600" />}
                    </div>
                    <div className="text-sm font-bold">
                      {isAr ? option.titleAr : option.titleEn}
                    </div>
                    <div className="text-xs text-slate-500 leading-relaxed">
                      {isAr ? option.descAr : option.descEn}
                    </div>
                  </button>
                );
              })}
            </div>
          </section>

          {/* Local PC Vault Backup & Restore */}
          <section className="rounded-xl border border-slate-200 bg-white p-5 space-y-4">
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
              <div>
                <h2 className="text-base font-bold text-slate-900">
                  {isAr ? 'خزينة النسخ الاحتياطي المحلي على الجهاز' : 'Local PC Vault Backup & Restore'}
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  {isAr
                    ? 'احفظ نسخة كاملة من جميع الفواتير والمخازن والعملاء والموردين والحسابات على القرص الصلب.'
                    : 'Save or restore a complete JSON snapshot of all 17 accounting collections directly on disk.'}
                </p>
              </div>
              <div className="text-xs text-slate-500 font-mono tabular-nums shrink-0">
                {isAr ? 'آخر نسخة:' : 'Last backup:'} {formatTime(prefs.lastBackupAt)}
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-3 pt-1">
              <button
                type="button"
                onClick={handleExportLocalVault}
                disabled={backingUp}
                className="inline-flex items-center gap-2 rounded-lg bg-slate-900 px-4 py-2.5 text-sm font-bold text-white hover:bg-slate-800 disabled:opacity-60 transition-colors"
              >
                <Download size={16} />
                <span>
                  {backingUp
                    ? isAr
                      ? 'جاري تجهيز النسخة...'
                      : 'Exporting Vault...'
                    : isAr
                      ? 'حفظ نسخة كاملة على الجهاز (.json)'
                      : 'Save Full Local Backup (.json)'}
                </span>
              </button>

              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                disabled={restoring}
                className="inline-flex items-center gap-2 rounded-lg border border-slate-300 bg-white px-4 py-2.5 text-sm font-bold text-slate-800 hover:bg-slate-50 disabled:opacity-60 transition-colors"
              >
                <Upload size={16} />
                <span>
                  {restoring
                    ? isAr
                      ? 'جاري الاستعادة...'
                      : 'Restoring...'
                    : isAr
                      ? 'استعادة نسخة من الجهاز'
                      : 'Restore Local Snapshot'}
                </span>
              </button>

              <input
                ref={fileInputRef}
                type="file"
                accept=".json,application/json"
                onChange={handleImportLocalVault}
                className="hidden"
              />
            </div>

            {/* Embedded SQLite Local Database Controls */}
            <div className="mt-3 pt-4 border-t border-slate-100 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
              <div className="space-y-0.5">
                <div className="text-sm font-bold text-slate-900 flex items-center gap-2">
                  <Database size={16} className="text-indigo-600" />
                  <span>{isAr ? 'قاعدة البيانات المحلية SQLite (.sqlite)' : 'Local SQLite Database Engine (.sqlite)'}</span>
                </div>
                <p className="text-xs text-slate-500 font-mono tabular-nums">
                  {sqliteStats
                    ? isAr
                      ? `${sqliteStats.totalRows.toLocaleString()} صف مفهرس · ${(sqliteStats.dbSizeBytes / 1024).toFixed(1)} KB`
                      : `${sqliteStats.totalRows.toLocaleString()} indexed rows · ${(sqliteStats.dbSizeBytes / 1024).toFixed(1)} KB`
                    : isAr
                      ? 'جاهز للفهرسة المحلية السريعة'
                      : 'Ready for local relational indexing'}
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={handleSyncLocalSqlite}
                  disabled={sqliteSyncing}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-indigo-200 bg-indigo-50 px-3 py-2 text-xs font-bold text-indigo-800 hover:bg-indigo-100 disabled:opacity-60 transition-colors"
                >
                  <RefreshCw size={14} className={sqliteSyncing ? 'animate-spin' : ''} />
                  <span>{isAr ? 'فهرسة SQLite الآن' : 'Index SQLite'}</span>
                </button>
                <button
                  type="button"
                  onClick={handleExportSqlite}
                  disabled={sqliteExporting}
                  className="inline-flex items-center gap-1.5 rounded-lg bg-indigo-600 px-3 py-2 text-xs font-bold text-white hover:bg-indigo-700 disabled:opacity-60 transition-colors"
                >
                  <Download size={14} />
                  <span>{isAr ? 'تصدير ملف .sqlite' : 'Export .sqlite'}</span>
                </button>
              </div>
            </div>
          </section>

          {/* AI Business Analyst Card */}
          <section className="rounded-xl border border-slate-200 bg-white p-5 space-y-4">
            <div className="flex items-center justify-between gap-3">
              <div>
                <h2 className="text-base font-bold text-slate-900 flex items-center gap-2">
                  <Sparkles size={17} className="text-indigo-600" />
                  <span>{isAr ? 'المحلل المالي الذكي (AI API)' : 'Smart ERP AI Analyst (AI API)'}</span>
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  {isAr
                    ? 'استخرج ملخصات ذكية للمبيعات والمخزون وحالة المزامنة عبر واجهة الذكاء الاصطناعي الخادمية.'
                    : 'Generate concise business and inventory insights via the server-side AI endpoint.'}
                </p>
              </div>
            </div>

            <div className="flex flex-wrap gap-2">
              {[
                isAr ? 'لخّص حالة المخزون والأقسام والمزامنة الحالية' : 'Summarize current inventory and sync state',
                isAr ? 'ما هي أهم توصيات تشغيل نقاط البيع بدون إنترنت؟' : 'Best practices for running offline POS smoothly?',
              ].map((q) => (
                <button
                  key={q}
                  type="button"
                  onClick={() => {
                    setAiPrompt(q);
                    handleAskAiAnalyst(q);
                  }}
                  disabled={aiLoading}
                  className="px-3 py-1.5 rounded-lg border border-slate-200 bg-slate-50 hover:bg-slate-100 text-xs font-semibold text-slate-700 transition-colors"
                >
                  {q}
                </button>
              ))}
            </div>

            <div className="flex flex-col sm:flex-row gap-2">
              <input
                type="text"
                value={aiPrompt}
                onChange={(e) => setAiPrompt(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') handleAskAiAnalyst();
                }}
                placeholder={isAr ? 'اسأل المستشار الذكي عن بيانات نظامك...' : 'Ask the AI analyst about your ERP data...'}
                className="flex-1 rounded-lg border border-slate-200 bg-slate-50 px-3.5 py-2 text-sm text-slate-900 outline-none focus:border-indigo-500 focus:bg-white"
              />
              <button
                type="button"
                onClick={() => handleAskAiAnalyst()}
                disabled={aiLoading || !aiPrompt.trim()}
                className="inline-flex items-center gap-1.5 rounded-lg bg-indigo-600 px-4 py-2 text-sm font-bold text-white hover:bg-indigo-700 disabled:opacity-50 transition-colors shrink-0"
              >
                <Sparkles size={15} />
                <span>{aiLoading ? (isAr ? 'جاري التحليل...' : 'Analyzing...') : (isAr ? 'تحليل' : 'Analyze')}</span>
              </button>
            </div>

            {aiReply && (
              <div className="rounded-xl border border-indigo-100 bg-indigo-50/50 p-4 text-sm text-slate-800 leading-relaxed whitespace-pre-wrap">
                {aiReply}
              </div>
            )}
          </section>

          {/* Desktop Workspace Preferences */}
          <section className="rounded-xl border border-slate-200 bg-white p-5 space-y-4">
            <h2 className="text-base font-bold text-slate-900">
              {isAr ? 'إعدادات بيئة العمل المكتبية' : 'Desktop Workspace Preferences'}
            </h2>

            <div className="divide-y divide-slate-100">
              <div className="py-3 flex flex-wrap sm:flex-nowrap items-center justify-between gap-3 sm:gap-4">
                <div className="space-y-0.5">
                  <div className="text-sm font-bold text-slate-800 flex items-center gap-2">
                    <Maximize2 size={15} className="text-slate-500" />
                    <span>
                      {isAr ? 'عرض الشاشة الكاملة لسطح المكتب' : 'Full-Width Desktop Canvas'}
                    </span>
                  </div>
                  <p className="text-xs text-slate-500">
                    {isAr
                      ? 'توسيع صفحات الإكسل والتقارير لتستغل كامل عرض شاشات الكمبيوتر.'
                      : 'Expand Excel sheets and financial ledgers across the full desktop viewport.'}
                  </p>
                </div>
                <button
                  type="button"
                  role="switch"
                  aria-checked={prefs.desktopWideLayout}
                  onClick={() => togglePref('desktopWideLayout')}
                  className={`px-3 py-1.5 rounded-lg text-xs font-bold border transition-colors shrink-0 ${
                    prefs.desktopWideLayout
                      ? 'bg-emerald-600 border-emerald-600 text-white'
                      : 'bg-slate-100 border-slate-200 text-slate-600'
                  }`}
                >
                  {prefs.desktopWideLayout
                    ? isAr
                      ? 'مفعّل'
                      : 'Enabled'
                    : isAr
                      ? 'معطّل'
                      : 'Disabled'}
                </button>
              </div>

              <div className="py-3 flex flex-wrap sm:flex-nowrap items-center justify-between gap-3 sm:gap-4">
                <div className="space-y-0.5">
                  <div className="text-sm font-bold text-slate-800 flex items-center gap-2">
                    <Keyboard size={15} className="text-slate-500" />
                    <span>
                      {isAr
                        ? 'اختصارات لوحة المفاتيح المحاسبية (F1–F9 و Ctrl+K)'
                        : 'Accounting Keyboard Shortcuts (F1–F9 & Ctrl+K)'}
                    </span>
                  </div>
                  <p className="text-xs text-slate-500">
                    {isAr
                      ? 'تنقل فوري بين المبيعات والحجوزات والمشتريات والحسابات بدون استخدام الماوس.'
                      : 'Jump instantaneously between POS, purchases, customers, and accounts.'}
                  </p>
                </div>
                <button
                  type="button"
                  role="switch"
                  aria-checked={prefs.shortcutsEnabled}
                  onClick={() => togglePref('shortcutsEnabled')}
                  className={`px-3 py-1.5 rounded-lg text-xs font-bold border transition-colors shrink-0 ${
                    prefs.shortcutsEnabled
                      ? 'bg-emerald-600 border-emerald-600 text-white'
                      : 'bg-slate-100 border-slate-200 text-slate-600'
                  }`}
                >
                  {prefs.shortcutsEnabled
                    ? isAr
                      ? 'مفعّل'
                      : 'Enabled'
                    : isAr
                      ? 'معطّل'
                      : 'Disabled'}
                </button>
              </div>
            </div>
          </section>
        </div>

        {/* Interactive Keyboard Shortcuts Directory (5 cols) */}
        <section className="lg:col-span-5 rounded-xl border border-slate-200 bg-white overflow-hidden">
          <div className="p-4 border-b border-slate-200 flex items-center justify-between gap-3">
            <div>
              <h2 className="text-base font-bold text-slate-900">
                {isAr ? 'اختصارات سطح المكتب السريعة' : 'Desktop Quick Shortcuts'}
              </h2>
              <p className="text-xs text-slate-500">
                {isAr ? 'اضغط على أي اختصار للانتقال المباشر' : 'Click any row to launch immediately'}
              </p>
            </div>
            <button
              type="button"
              onClick={onOpenCommandPalette}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 bg-slate-50 hover:bg-slate-100 text-xs font-bold text-slate-700 whitespace-nowrap shrink-0"
            >
              <Command size={13} />
              <span>Ctrl + K</span>
            </button>
          </div>

          <div className="divide-y divide-slate-100">
            {shortcutsList.map((sc) => (
              <button
                key={sc.key}
                type="button"
                onClick={() => {
                  if (sc.view === null) {
                    onOpenCommandPalette();
                  } else if (sc.view === 'sync') {
                    handleSyncNow();
                  } else {
                    onNavigate(sc.view);
                  }
                }}
                className="w-full px-4 py-3 flex items-center justify-between gap-3 text-sm hover:bg-slate-50 transition-colors"
              >
                <span className="font-semibold text-slate-800">
                  {isAr ? sc.ar : sc.en}
                </span>
                <kbd className="font-mono text-xs font-bold text-slate-600 bg-slate-100 border border-slate-200 rounded px-2 py-0.5 shrink-0">
                  {sc.key}
                </kbd>
              </button>
            ))}
          </div>

          {/* Hybrid Tech Stack Matrix */}
          <div className="p-4 border-t border-slate-200 bg-slate-50/70 space-y-2.5">
            <div className="text-xs font-bold text-slate-700">
              {isAr ? 'بنية النظام الهجين (Local-First Architecture)' : 'Local-First Hybrid Stack'}
            </div>
            <div className="grid grid-cols-2 gap-2 text-xs">
              {[
                { k: isAr ? 'الواجهة' : 'UI', v: 'React 19 + Vite' },
                { k: isAr ? 'سطح مكتب Windows' : 'Windows App', v: 'PWA + Electron' },
                { k: isAr ? 'القاعدة المحلية' : 'Local DB', v: 'SQLite WASM + IndexedDB' },
                { k: isAr ? 'المزامنة المركزية' : 'Cloud Sync', v: 'Sync Engine + API' },
                { k: isAr ? 'الوسائط والسحابة' : 'Cloud Storage', v: 'Cloud Assets + Local Cache' },
                { k: isAr ? 'الذكاء والأمان' : 'AI & Auth', v: 'AI API + RBAC Roles' },
              ].map((row) => (
                <div key={row.k} className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5">
                  <div className="text-[10px] font-bold text-slate-400">{row.k}</div>
                  <div className="font-semibold text-slate-800 truncate">{row.v}</div>
                </div>
              ))}
            </div>
          </div>

          {/* Windows EXE Packaging Guide */}
          <div className="p-4 border-t border-slate-200 bg-white space-y-2.5">
            <div className="flex items-center gap-2 text-xs font-bold text-slate-900">
              <Laptop size={14} className="text-emerald-600 shrink-0" />
              <span>{isAr ? 'تحويل النظام إلى ملف تثبيت Windows (.exe)' : 'Build Windows Setup (.exe)'}</span>
            </div>
            <p className="text-xs text-slate-600 leading-relaxed">
              {isAr
                ? 'المشروع جاهز بملفات Electron و electron-builder ومسار GitHub Actions لبناء نسختي Setup و Portable.'
                : 'Ready with Electron, electron-builder, and a GitHub Actions workflow for Setup & Portable EXE builds.'}
            </p>
            <div className="space-y-1.5 text-[11px] font-mono" dir="ltr">
              <div className="rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-slate-800">
                npm install -D electron electron-builder
              </div>
              <div className="rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-slate-800">
                npm run desktop:win
              </div>
              <div className="rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-slate-800">
                npm run desktop:portable
              </div>
            </div>
          </div>
        </section>
      </div>
    </div>
  );
};
