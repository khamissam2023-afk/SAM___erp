import React, { useState, useEffect, useMemo } from "react";
import {
  collection,
  doc,
  getDoc,
  onSnapshot,
  setDoc,
  updateDoc,
  serverTimestamp,
  addDoc,
} from "firebase/firestore";
import {
  Settings2,
  Save,
  RotateCcw,
  User as UserIcon,
  Shield,
  LayoutDashboard,
  ShoppingCart,
  Printer,
  Bell,
  Warehouse,
  Wallet,
  Globe,
  Palette,
  CheckCircle2,
  AlertTriangle,
  Percent,
  BarChart3,
  Volume2,
  Image as ImageIcon,
  Trash2,
} from "lucide-react";
import { Card } from "@/components/ui/card";
import { db, auth } from "../lib/firebase";
import {
  UserSettings,
  AccentColorId,
  BackgroundMode,
  PaymentMethodType,
  ReportPeriodType,
  getDefaultUserSettings,
  getRoleDefinition,
  getRoleLabel,
  normalizeRole,
  sanitizeUserSettings,
} from "../lib/userSettings";

export interface TargetUserSummary {
  id: string;
  username: string;
  fullName?: string;
  role: string;
  permissions?: string[];
  warehouseId?: string | null;
  safeId?: string | null;
}

interface UserSettingsPanelProps {
  lang: "ar" | "en";
  currentUser: TargetUserSummary | null;
  targetUser?: TargetUserSummary | null;
  onSettingsSaved?: (settings: UserSettings) => void;
  onError?: (error: unknown, operation: string, path: string) => void;
  allowUserSwitching?: boolean;
}

export const UserSettingsPanel: React.FC<UserSettingsPanelProps> = ({
  lang,
  currentUser,
  targetUser,
  onSettingsSaved,
  onError,
  allowUserSwitching = false,
}) => {
  const isCurrentUserAdmin = currentUser?.role === "admin";
  const [allUsers, setAllUsers] = useState<TargetUserSummary[]>([]);
  const [selectedUserId, setSelectedUserId] = useState<string>(
    targetUser?.id || currentUser?.id || ""
  );

  useEffect(() => {
    if (targetUser?.id) {
      setSelectedUserId(targetUser.id);
    } else if (currentUser?.id && !selectedUserId) {
      setSelectedUserId(currentUser.id);
    }
  }, [targetUser?.id, currentUser?.id]);

  // Fetch all users if admin switching is enabled
  useEffect(() => {
    if (!allowUserSwitching || !isCurrentUserAdmin) return;
    const unsub = onSnapshot(
      collection(db, "users"),
      (snap) => {
        const list = snap.docs.map((d) => ({ id: d.id, ...d.data() } as TargetUserSummary));
        setAllUsers(list);
      },
      (err) => {
        console.warn("Could not load user directory for settings switching:", err.message);
      }
    );
    return () => unsub();
  }, [allowUserSwitching, isCurrentUserAdmin]);

  const effectiveTarget: TargetUserSummary | null = useMemo(() => {
    if (allowUserSwitching && isCurrentUserAdmin && selectedUserId) {
      const found = allUsers.find((u) => u.id === selectedUserId);
      if (found) return found;
    }
    return targetUser || currentUser;
  }, [allowUserSwitching, isCurrentUserAdmin, selectedUserId, allUsers, targetUser, currentUser]);

  const roleDef = useMemo(() => getRoleDefinition(effectiveTarget?.role), [effectiveTarget?.role]);
  const isEditingSelf = effectiveTarget?.id === currentUser?.id;

  const [warehouses, setWarehouses] = useState<{ id: string; name: string }[]>([]);
  const [safes, setSafes] = useState<{ id: string; name: string }[]>([]);
  const [printers, setPrinters] = useState<{ id: string; name: string; purpose?: string }[]>([]);

  const [form, setForm] = useState<UserSettings>(() =>
    getDefaultUserSettings(
      effectiveTarget || { id: "default", username: "User", role: "cashier" }
    )
  );
  const [loading, setLoading] = useState(true);
  const [saving, setSaving] = useState(false);
  const [feedback, setFeedback] = useState<{ type: "success" | "error"; message: string } | null>(
    null
  );

  // Load reference lists: warehouses, safes, printers
  useEffect(() => {
    const unsubWh = onSnapshot(collection(db, "warehouses"), (snap) => {
      setWarehouses(snap.docs.map((d) => ({ id: d.id, name: d.data().name || d.id })));
    });
    const unsubSafes = onSnapshot(collection(db, "safes"), (snap) => {
      setSafes(snap.docs.map((d) => ({ id: d.id, name: d.data().name || d.id })));
    });
    const unsubConfig = onSnapshot(doc(db, "settings", "config"), (snap) => {
      if (snap.exists()) {
        setPrinters(snap.data().printers || []);
      }
    });
    return () => {
      unsubWh();
      unsubSafes();
      unsubConfig();
    };
  }, []);

  // Load target user's saved settings from Firestore
  useEffect(() => {
    if (!effectiveTarget?.id) return;
    setLoading(true);
    setFeedback(null);
    const defaults = getDefaultUserSettings(effectiveTarget);
    const settingsRef = doc(db, "user_settings", effectiveTarget.id);

    const unsub = onSnapshot(
      settingsRef,
      (snap) => {
        if (snap.exists()) {
          setForm(sanitizeUserSettings(snap.data() as Partial<UserSettings>, defaults));
        } else {
          setForm(defaults);
        }
        setLoading(false);
      },
      (err) => {
        console.error("Failed loading user settings:", err);
        setForm(defaults);
        setLoading(false);
        onError?.(err, "get", `user_settings/${effectiveTarget.id}`);
      }
    );

    return () => unsub();
  }, [effectiveTarget?.id, effectiveTarget?.role]);

  const availableViews = useMemo(() => {
    const perms = effectiveTarget?.permissions || roleDef.permissions;
    const isAdmin = normalizeRole(effectiveTarget?.role) === "admin";
    const can = (p: string) => isAdmin || perms.includes(p);

    const views = [
      { id: "overview", labelAr: "لوحة التحكم الرئيسية", labelEn: "Main Overview", allowed: true },
      { id: "sales", labelAr: "نقطة البيع والمبيعات", labelEn: "POS & Sales", allowed: can("pos") || can("sales") },
      { id: "accounts", labelAr: "الحسابات المالية والخزن", labelEn: "Financial Accounts", allowed: can("accounts") },
      { id: "expenses", labelAr: "المصروفات", labelEn: "Expenses", allowed: can("expenses") },
      { id: "purchases", labelAr: "المشتريات", labelEn: "Purchases", allowed: can("purchases") },
      { id: "inventory", labelAr: "المخزون والأصناف", labelEn: "Inventory & Items", allowed: can("inventory") },
      { id: "reports", labelAr: "التقارير التحليلية", labelEn: "Reports & Analytics", allowed: can("reports") },
      { id: "customers", labelAr: "العملاء", labelEn: "Customers", allowed: can("customers") },
      { id: "suppliers", labelAr: "الموردين", labelEn: "Suppliers", allowed: can("suppliers") },
      { id: "warehouses", labelAr: "المخازن", labelEn: "Warehouses", allowed: can("warehouses") },
      { id: "safes", labelAr: "الخزن", labelEn: "Safes", allowed: can("safes") },
      { id: "users", labelAr: "إدارة المستخدمين", labelEn: "User Management", allowed: can("users") },
      { id: "settings", labelAr: "إعدادات الشركة العامة", labelEn: "Company Settings", allowed: can("settings") },
    ];
    return views.filter((v) => v.allowed);
  }, [effectiveTarget?.permissions, effectiveTarget?.role, roleDef.permissions]);

  const accentColors: { id: AccentColorId; nameAr: string; nameEn: string; swatch: string }[] = [
    { id: "indigo", nameAr: "نيلي", nameEn: "Indigo", swatch: "bg-indigo-500" },
    { id: "emerald", nameAr: "زمردي", nameEn: "Emerald", swatch: "bg-emerald-500" },
    { id: "rose", nameAr: "وردي", nameEn: "Rose", swatch: "bg-rose-500" },
    { id: "amber", nameAr: "ذهبي", nameEn: "Amber", swatch: "bg-amber-500" },
    { id: "slate", nameAr: "رمادي", nameEn: "Slate", swatch: "bg-slate-600" },
    { id: "violet", nameAr: "بنفسجي", nameEn: "Violet", swatch: "bg-violet-500" },
  ];

  const handleWallpaperUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    if (file.size > 500 * 1024) {
      setFeedback({
        type: "error",
        message:
          lang === "ar"
            ? "حجم الصورة كبير جداً، يرجى اختيار صورة أقل من 500 كيلوبايت"
            : "Image is too large. Please choose an image under 500KB.",
      });
      return;
    }
    const reader = new FileReader();
    reader.onloadend = () => {
      setForm((prev) => ({ ...prev, backgroundImage: reader.result as string }));
    };
    reader.readAsDataURL(file);
  };

  const handleResetDefaults = () => {
    if (!effectiveTarget) return;
    const defaults = getDefaultUserSettings(effectiveTarget);
    setForm(defaults);
    setFeedback({
      type: "success",
      message:
        lang === "ar"
          ? `تمت استعادة الإعدادات الافتراضية لدور (${roleDef.nameAr}) — اضغط حفظ للتأكيد`
          : `Reset to ${roleDef.name} defaults — click Save to confirm`,
    });
  };

  const handleSave = async () => {
    if (!effectiveTarget?.id) return;
    setSaving(true);
    setFeedback(null);
    try {
      const defaults = getDefaultUserSettings(effectiveTarget);
      const sanitized = sanitizeUserSettings(
        {
          ...form,
          userId: effectiveTarget.id,
          username: effectiveTarget.username,
          role: normalizeRole(effectiveTarget.role),
        },
        defaults
      );

      await setDoc(
        doc(db, "user_settings", effectiveTarget.id),
        {
          ...sanitized,
          updatedAt: serverTimestamp(),
        },
        { merge: true }
      );

      // Keep assigned warehouseId and safeId synced on the user record if it exists in `users`
      try {
        const userDocRef = doc(db, "users", effectiveTarget.id);
        const userDocSnap = await getDoc(userDocRef);
        if (userDocSnap.exists()) {
          await updateDoc(userDocRef, {
            warehouseId: sanitized.defaultWarehouseId || null,
            safeId: sanitized.defaultSafeId || null,
            updatedAt: serverTimestamp(),
          });
        }
      } catch (syncErr) {
        console.warn("Optional user doc warehouse/safe sync skipped:", syncErr);
      }

      // Write audit log
      try {
        await addDoc(collection(db, "system_logs"), {
          action: "USER_SETTINGS_UPDATED",
          userId: currentUser?.id || auth.currentUser?.uid || "system",
          username: currentUser?.username || auth.currentUser?.email || "System",
          details: `Updated personal settings for ${effectiveTarget.username} (${roleDef.name})`,
          entity: "user_settings",
          timestamp: serverTimestamp(),
        });
      } catch {
        // Non-blocking log
      }

      onSettingsSaved?.(sanitized);
      setFeedback({
        type: "success",
        message:
          lang === "ar"
            ? `تم حفظ إعدادات ${effectiveTarget.fullName || effectiveTarget.username} بنجاح`
            : `Settings saved successfully for ${effectiveTarget.fullName || effectiveTarget.username}`,
      });
    } catch (err: any) {
      console.error("Failed saving user settings:", err);
      setFeedback({
        type: "error",
        message:
          lang === "ar"
            ? `تعذر حفظ الإعدادات: ${err?.message || "خطأ غير متوقع"}`
            : `Failed to save settings: ${err?.message || "Unexpected error"}`,
      });
      onError?.(err, "write", `user_settings/${effectiveTarget.id}`);
    } finally {
      setSaving(false);
    }
  };

  if (!effectiveTarget) return null;

  const normalizedRole = normalizeRole(effectiveTarget.role);
  const canUsePos =
    normalizedRole === "admin" ||
    normalizedRole === "manager" ||
    normalizedRole === "cashier" ||
    effectiveTarget.permissions?.includes("pos") ||
    effectiveTarget.permissions?.includes("sales");
  const canUseReportsOrAccounting =
    normalizedRole === "admin" ||
    normalizedRole === "manager" ||
    normalizedRole === "accountant" ||
    effectiveTarget.permissions?.includes("reports") ||
    effectiveTarget.permissions?.includes("accounts");

  return (
    <div className="space-y-6 max-w-5xl mx-auto">
      {/* Header Banner */}
      <Card className="p-6 border-none shadow-xl bg-white rounded-[2rem] overflow-hidden relative">
        <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
          <div className="flex items-center gap-4">
            <div
              className={`w-14 h-14 rounded-2xl flex items-center justify-center text-white font-black text-xl shadow-lg ${roleDef.badgeClass}`}
            >
              {(effectiveTarget.fullName || effectiveTarget.username || "U")
                .charAt(0)
                .toUpperCase()}
            </div>
            <div>
              <div className="flex flex-wrap items-center gap-2">
                <h2 className="text-xl font-black text-slate-900">
                  {isEditingSelf
                    ? lang === "ar"
                      ? "إعداداتي الخاصة للنظام"
                      : "My Personal System Settings"
                    : lang === "ar"
                      ? `إعدادات المستخدم: ${effectiveTarget.fullName || effectiveTarget.username}`
                      : `User Settings: ${effectiveTarget.fullName || effectiveTarget.username}`}
                </h2>
                <span
                  className={`px-3 py-1 rounded-full text-xs font-black border ${roleDef.pillClass}`}
                >
                  {getRoleLabel(effectiveTarget.role, lang)}
                </span>
              </div>
              <p className="text-xs text-slate-500 font-medium mt-1">
                {lang === "ar" ? roleDef.descriptionAr : roleDef.description}
              </p>
            </div>
          </div>

          {allowUserSwitching && isCurrentUserAdmin && allUsers.length > 0 && (
            <div className="min-w-[240px]">
              <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest block mb-1">
                {lang === "ar" ? "اختر المستخدم لتخصيص إعداداته" : "Select User to Configure"}
              </label>
              <select
                value={effectiveTarget.id}
                onChange={(e) => setSelectedUserId(e.target.value)}
                className="w-full p-2.5 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold text-slate-800 outline-none focus:ring-2 focus:ring-indigo-200"
              >
                {currentUser && !allUsers.some((u) => u.id === currentUser.id) && (
                  <option value={currentUser.id}>
                    {currentUser.fullName || currentUser.username} ({getRoleLabel(currentUser.role, lang)})
                  </option>
                )}
                {allUsers.map((u) => (
                  <option key={u.id} value={u.id}>
                    {u.fullName || u.username} — {getRoleLabel(u.role, lang)}
                  </option>
                ))}
              </select>
            </div>
          )}
        </div>

        {feedback && (
          <div
            className={`mt-4 p-3.5 rounded-xl flex items-center gap-2.5 text-sm font-bold ${
              feedback.type === "success"
                ? "bg-emerald-50 text-emerald-700 border border-emerald-200"
                : "bg-rose-50 text-rose-700 border border-rose-200"
            }`}
          >
            {feedback.type === "success" ? <CheckCircle2 size={18} /> : <AlertTriangle size={18} />}
            <span>{feedback.message}</span>
          </div>
        )}
      </Card>

      {loading ? (
        <Card className="p-12 border-none shadow-lg bg-white rounded-[2rem] flex items-center justify-center">
          <div className="w-8 h-8 border-4 border-indigo-600 border-t-transparent rounded-full animate-spin" />
        </Card>
      ) : (
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
          {/* 1. Interface & Language */}
          <Card className="p-6 border-none shadow-lg bg-white rounded-[2rem] space-y-5">
            <h3 className="text-base font-black text-slate-800 flex items-center gap-2.5 border-b border-slate-100 pb-3">
              <Palette size={20} className="text-indigo-500" />
              {lang === "ar" ? "الواجهة واللغة والمظهر" : "Interface, Language & Theme"}
            </h3>

            <div className="space-y-4">
              <div>
                <label className="text-xs font-black text-slate-500 flex items-center gap-1.5 mb-2">
                  <Globe size={14} />
                  {lang === "ar" ? "لغة النظام المفضلة" : "Preferred Language"}
                </label>
                <div className="grid grid-cols-2 gap-2">
                  <button
                    type="button"
                    onClick={() => setForm((p) => ({ ...p, language: "ar" }))}
                    className={`p-3 rounded-xl text-sm font-black border-2 transition-all ${
                      form.language === "ar"
                        ? "border-indigo-600 bg-indigo-50 text-indigo-700"
                        : "border-slate-100 text-slate-500 hover:bg-slate-50"
                    }`}
                  >
                    العربية (RTL)
                  </button>
                  <button
                    type="button"
                    onClick={() => setForm((p) => ({ ...p, language: "en" }))}
                    className={`p-3 rounded-xl text-sm font-black border-2 transition-all ${
                      form.language === "en"
                        ? "border-indigo-600 bg-indigo-50 text-indigo-700"
                        : "border-slate-100 text-slate-500 hover:bg-slate-50"
                    }`}
                  >
                    English (LTR)
                  </button>
                </div>
              </div>

              <div>
                <label className="text-xs font-black text-slate-500 block mb-2">
                  {lang === "ar" ? "اللون المميز للواجهة" : "Personal Accent Color"}
                </label>
                <div className="grid grid-cols-3 sm:grid-cols-6 gap-2">
                  {accentColors.map((c) => (
                    <button
                      key={c.id}
                      type="button"
                      onClick={() => setForm((p) => ({ ...p, accentColor: c.id }))}
                      className={`p-2 rounded-xl border-2 flex flex-col items-center gap-1.5 transition-all ${
                        form.accentColor === c.id
                          ? "border-slate-900 bg-slate-50 scale-105 shadow-sm"
                          : "border-slate-100 hover:border-slate-200"
                      }`}
                    >
                      <span className={`w-6 h-6 rounded-full ${c.swatch} shadow-sm`} />
                      <span className="text-[10px] font-bold text-slate-600">
                        {lang === "ar" ? c.nameAr : c.nameEn}
                      </span>
                    </button>
                  ))}
                </div>
              </div>

              <div>
                <label className="text-xs font-black text-slate-500 block mb-1.5">
                  {lang === "ar" ? "نمط الخلفية" : "Background Style"}
                </label>
                <select
                  value={form.background}
                  onChange={(e) =>
                    setForm((p) => ({ ...p, background: e.target.value as BackgroundMode }))
                  }
                  className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold text-slate-800 outline-none focus:ring-2 focus:ring-indigo-100"
                >
                  <option value="default">
                    {lang === "ar" ? "افتراضي فاتح" : "Default Light"}
                  </option>
                  <option value="minimal">
                    {lang === "ar" ? "أبيض نقي (بسيط)" : "Minimal Pure White"}
                  </option>
                  <option value="dark">
                    {lang === "ar" ? "وضع داكن مريح للعين" : "Dark Comfortable Mode"}
                  </option>
                </select>
              </div>

              <div>
                <label className="text-xs font-black text-slate-500 flex items-center gap-1.5 mb-1.5">
                  <ImageIcon size={14} />
                  {lang === "ar" ? "خلفية مخصصة (اختياري)" : "Custom Wallpaper (Optional)"}
                </label>
                <div className="flex gap-2">
                  <input
                    type="file"
                    accept="image/*"
                    onChange={handleWallpaperUpload}
                    className="hidden"
                    id={`user-bg-upload-${effectiveTarget.id}`}
                  />
                  <label
                    htmlFor={`user-bg-upload-${effectiveTarget.id}`}
                    className="flex-1 p-2.5 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-xl text-xs font-black text-center cursor-pointer transition-all"
                  >
                    {lang === "ar" ? "اختر صورة خلفية" : "Choose Wallpaper Image"}
                  </label>
                  {form.backgroundImage && (
                    <button
                      type="button"
                      onClick={() => setForm((p) => ({ ...p, backgroundImage: null }))}
                      className="px-3 bg-rose-50 hover:bg-rose-100 text-rose-600 rounded-xl flex items-center gap-1 text-xs font-black"
                    >
                      <Trash2 size={14} />
                      {lang === "ar" ? "إزالة" : "Remove"}
                    </button>
                  )}
                </div>
                {form.backgroundImage && (
                  <img
                    src={form.backgroundImage}
                    alt="User Wallpaper Preview"
                    className="mt-2 h-20 w-full object-cover rounded-xl border border-slate-200"
                  />
                )}
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 pt-1">
                <label className="flex items-center gap-2.5 p-3 bg-slate-50 rounded-xl cursor-pointer">
                  <input
                    type="checkbox"
                    checked={form.showCharts}
                    onChange={(e) => setForm((p) => ({ ...p, showCharts: e.target.checked }))}
                    className="w-4 h-4 text-indigo-600 rounded"
                  />
                  <span className="text-xs font-bold text-slate-700">
                    {lang === "ar" ? "إظهار الرسوم البيانية" : "Show Charts & Graphs"}
                  </span>
                </label>
                <label className="flex items-center gap-2.5 p-3 bg-slate-50 rounded-xl cursor-pointer">
                  <input
                    type="checkbox"
                    checked={form.compactMode}
                    onChange={(e) => setForm((p) => ({ ...p, compactMode: e.target.checked }))}
                    className="w-4 h-4 text-indigo-600 rounded"
                  />
                  <span className="text-xs font-bold text-slate-700">
                    {lang === "ar" ? "وضع العرض المضغوط" : "Compact Table Layout"}
                  </span>
                </label>
              </div>
            </div>
          </Card>

          {/* 2. Workspace, Default Screen, Branch Warehouse & Safe */}
          <Card className="p-6 border-none shadow-lg bg-white rounded-[2rem] space-y-5">
            <h3 className="text-base font-black text-slate-800 flex items-center gap-2.5 border-b border-slate-100 pb-3">
              <LayoutDashboard size={20} className="text-violet-500" />
              {lang === "ar" ? "بيئة العمل والمخزن والخزنة" : "Workspace, Branch Warehouse & Safe"}
            </h3>

            <div className="space-y-4">
              <div>
                <label className="text-xs font-black text-slate-500 block mb-1.5">
                  {lang === "ar"
                    ? "الشاشة الافتراضية عند تسجيل الدخول"
                    : "Default Startup Screen"}
                </label>
                <select
                  value={form.defaultView}
                  onChange={(e) => setForm((p) => ({ ...p, defaultView: e.target.value }))}
                  className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold text-slate-800 outline-none focus:ring-2 focus:ring-indigo-100"
                >
                  {availableViews.map((v) => (
                    <option key={v.id} value={v.id}>
                      {lang === "ar" ? v.labelAr : v.labelEn}
                    </option>
                  ))}
                </select>
              </div>

              <div>
                <label className="text-xs font-black text-slate-500 flex items-center gap-1.5 mb-1.5">
                  <Warehouse size={14} />
                  {lang === "ar" ? "المخزن الافتراضي للمستخدم" : "Default Assigned Warehouse"}
                </label>
                <select
                  value={form.defaultWarehouseId}
                  onChange={(e) =>
                    setForm((p) => ({ ...p, defaultWarehouseId: e.target.value }))
                  }
                  className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold text-slate-800 outline-none focus:ring-2 focus:ring-indigo-100"
                >
                  <option value="">
                    {lang === "ar" ? "-- كل المخازن / افتراضي --" : "-- All / Default Warehouse --"}
                  </option>
                  {warehouses.map((w) => (
                    <option key={w.id} value={w.id}>
                      {w.name}
                    </option>
                  ))}
                </select>
              </div>

              <div>
                <label className="text-xs font-black text-slate-500 flex items-center gap-1.5 mb-1.5">
                  <Wallet size={14} />
                  {lang === "ar" ? "الخزنة الافتراضية للمستخدم" : "Default Assigned Safe / Cashbox"}
                </label>
                <select
                  value={form.defaultSafeId}
                  onChange={(e) => setForm((p) => ({ ...p, defaultSafeId: e.target.value }))}
                  className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold text-slate-800 outline-none focus:ring-2 focus:ring-indigo-100"
                >
                  <option value="">
                    {lang === "ar" ? "-- الخزنة الرئيسية / افتراضي --" : "-- Main / Default Safe --"}
                  </option>
                  {safes.map((s) => (
                    <option key={s.id} value={s.id}>
                      {s.name}
                    </option>
                  ))}
                </select>
              </div>

              <div className="p-3.5 bg-indigo-50/60 border border-indigo-100 rounded-xl text-xs text-indigo-800 font-medium leading-relaxed">
                <div className="flex items-center gap-1.5 font-black mb-1">
                  <Shield size={14} />
                  {lang === "ar" ? "تطبيق تلقائي حسب الدور" : "Automatic Role Application"}
                </div>
                {lang === "ar"
                  ? "يتم تطبيق المخزن والخزنة والشاشة الافتراضية تلقائياً فور تسجيل دخول هذا المستخدم، سواء كان مدير عام أو مدير فرع أو محاسب أو كاشير."
                  : "Warehouse, safe, and startup screen apply automatically whenever this user signs in."}
              </div>
            </div>
          </Card>

          {/* 3. POS, Cashier & Printing Settings */}
          {canUsePos && (
            <Card className="p-6 border-none shadow-lg bg-white rounded-[2rem] space-y-5">
              <h3 className="text-base font-black text-slate-800 flex items-center gap-2.5 border-b border-slate-100 pb-3">
                <ShoppingCart size={20} className="text-emerald-500" />
                {lang === "ar"
                  ? "إعدادات نقطة البيع والكاشير والطباعة"
                  : "POS, Cashier & Receipt Printing"}
              </h3>

              <div className="space-y-4">
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                  <div>
                    <label className="text-xs font-black text-slate-500 block mb-1.5">
                      {lang === "ar" ? "طريقة الدفع الافتراضية" : "Default Payment Method"}
                    </label>
                    <select
                      value={form.defaultPaymentMethod}
                      onChange={(e) =>
                        setForm((p) => ({
                          ...p,
                          defaultPaymentMethod: e.target.value as PaymentMethodType,
                        }))
                      }
                      className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold text-slate-800 outline-none"
                    >
                      <option value="cash">{lang === "ar" ? "نقدي (كاش)" : "Cash"}</option>
                      <option value="card">{lang === "ar" ? "فيزا / بطاقة" : "Card / Visa"}</option>
                      <option value="bank">{lang === "ar" ? "تحويل بنكي" : "Bank Transfer"}</option>
                      <option value="vodafone">{lang === "ar" ? "فودافون كاش" : "Vodafone Cash"}</option>
                      <option value="instapay">{lang === "ar" ? "انستا باي" : "InstaPay"}</option>
                    </select>
                  </div>

                  <div>
                    <label className="text-xs font-black text-slate-500 flex items-center gap-1 mb-1.5">
                      <Percent size={13} />
                      {lang === "ar" ? "نسبة الضريبة الافتراضية (%)" : "Default Tax Rate (%)"}
                    </label>
                    <input
                      type="number"
                      min={0}
                      max={100}
                      value={form.defaultTaxRate}
                      onChange={(e) => {
                        const val = Number(e.target.value) || 0;
                        setForm((p) => ({ ...p, defaultTaxRate: val }));
                        if (val > 0) {
                          try { localStorage.setItem("pos_lock_tax_zero", "false"); } catch {}
                        }
                      }}
                      className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold text-slate-800 outline-none"
                    />
                    <label className="mt-2 inline-flex items-center gap-2 text-[11px] font-bold text-emerald-700 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={form.defaultTaxRate === 0}
                        onChange={(e) => {
                          const lockZero = e.target.checked;
                          setForm((p) => ({ ...p, defaultTaxRate: lockZero ? 0 : 14 }));
                          try { localStorage.setItem("pos_lock_tax_zero", String(lockZero)); } catch {}
                        }}
                        className="w-3.5 h-3.5 text-emerald-600 rounded"
                      />
                      <span>
                        {lang === "ar"
                          ? "تثبيت الضريبة دائماً صفر (0%)"
                          : "Always lock tax at 0%"}
                      </span>
                    </label>
                  </div>
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                  <div>
                    <label className="text-xs font-black text-slate-500 flex items-center justify-between mb-1.5">
                      <span>{lang === "ar" ? "الحد الأقصى للخصم (%)" : "Max Discount Limit (%)"}</span>
                      {!isCurrentUserAdmin && (
                        <span className="text-[10px] text-amber-600 font-bold">
                          {lang === "ar" ? "بواسطة المدير العام" : "Admin Only"}
                        </span>
                      )}
                    </label>
                    <input
                      type="number"
                      min={0}
                      max={100}
                      disabled={!isCurrentUserAdmin}
                      value={form.maxDiscountPercent}
                      onChange={(e) =>
                        setForm((p) => ({
                          ...p,
                          maxDiscountPercent: Math.min(100, Math.max(0, Number(e.target.value) || 0)),
                        }))
                      }
                      className={`w-full p-3 border rounded-xl text-sm font-bold outline-none ${
                        isCurrentUserAdmin
                          ? "bg-slate-50 border-slate-200 text-slate-800"
                          : "bg-slate-100 border-slate-200 text-slate-500 cursor-not-allowed"
                      }`}
                    />
                  </div>

                  <div>
                    <label className="text-xs font-black text-slate-500 flex items-center gap-1 mb-1.5">
                      <Printer size={13} />
                      {lang === "ar" ? "الطابعة المفضلة" : "Preferred Printer"}
                    </label>
                    <select
                      value={form.preferredPrinterId}
                      onChange={(e) =>
                        setForm((p) => ({ ...p, preferredPrinterId: e.target.value }))
                      }
                      className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold text-slate-800 outline-none"
                    >
                      <option value="">
                        {lang === "ar" ? "-- الطابعة الافتراضية للنظام --" : "-- System Default Printer --"}
                      </option>
                      {printers.map((pr) => (
                        <option key={pr.id} value={pr.id}>
                          {pr.name}
                        </option>
                      ))}
                    </select>
                  </div>
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 pt-1">
                  <label className="flex items-center gap-2.5 p-3 bg-emerald-50/60 border border-emerald-100 rounded-xl cursor-pointer">
                    <input
                      type="checkbox"
                      checked={form.autoPrintReceipt}
                      onChange={(e) =>
                        setForm((p) => ({ ...p, autoPrintReceipt: e.target.checked }))
                      }
                      className="w-4 h-4 text-emerald-600 rounded"
                    />
                    <span className="text-xs font-bold text-slate-700">
                      {lang === "ar"
                        ? "طباعة الفاتورة تلقائياً بعد الحفظ"
                        : "Auto-Print Receipt on Checkout"}
                    </span>
                  </label>

                  <label className="flex items-center gap-2.5 p-3 bg-slate-50 rounded-xl cursor-pointer">
                    <input
                      type="checkbox"
                      checked={form.showPosNumpad}
                      onChange={(e) => setForm((p) => ({ ...p, showPosNumpad: e.target.checked }))}
                      className="w-4 h-4 text-indigo-600 rounded"
                    />
                    <span className="text-xs font-bold text-slate-700">
                      {lang === "ar"
                        ? "إظهار لوحة أرقام الدفع افتراضياً"
                        : "Show POS Payment Pad by Default"}
                    </span>
                  </label>
                </div>
              </div>
            </Card>
          )}

          {/* 4. Accounting, Reports & Notifications */}
          <Card className="p-6 border-none shadow-lg bg-white rounded-[2rem] space-y-5">
            <h3 className="text-base font-black text-slate-800 flex items-center gap-2.5 border-b border-slate-100 pb-3">
              <BarChart3 size={20} className="text-amber-500" />
              {lang === "ar"
                ? "إعدادات المحاسبة والتقارير والتنبيهات"
                : "Accounting, Reports & Alerts"}
            </h3>

            <div className="space-y-4">
              {canUseReportsOrAccounting && (
                <div>
                  <label className="text-xs font-black text-slate-500 block mb-1.5">
                    {lang === "ar" ? "الفترة الافتراضية للتقارير" : "Default Report Period"}
                  </label>
                  <select
                    value={form.defaultReportPeriod}
                    onChange={(e) =>
                      setForm((p) => ({
                        ...p,
                        defaultReportPeriod: e.target.value as ReportPeriodType,
                      }))
                    }
                    className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold text-slate-800 outline-none"
                  >
                    <option value="today">{lang === "ar" ? "اليوم" : "Today"}</option>
                    <option value="week">{lang === "ar" ? "هذا الأسبوع" : "This Week"}</option>
                    <option value="month">{lang === "ar" ? "هذا الشهر" : "This Month"}</option>
                    <option value="year">{lang === "ar" ? "هذا العام" : "This Year"}</option>
                  </select>
                </div>
              )}

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 items-center">
                <label className="flex items-center gap-2.5 p-3 bg-amber-50/60 border border-amber-100 rounded-xl cursor-pointer">
                  <input
                    type="checkbox"
                    checked={form.lowStockAlertEnabled}
                    onChange={(e) =>
                      setForm((p) => ({ ...p, lowStockAlertEnabled: e.target.checked }))
                    }
                    className="w-4 h-4 text-amber-600 rounded"
                  />
                  <span className="text-xs font-bold text-slate-700 flex items-center gap-1.5">
                    <Bell size={14} className="text-amber-600" />
                    {lang === "ar" ? "تنبيهات انخفاض المخزون" : "Low Stock Alerts"}
                  </span>
                </label>

                <div>
                  <label className="text-xs font-black text-slate-500 block mb-1">
                    {lang === "ar" ? "حد تنبيه النواقص (كمية)" : "Low Stock Threshold"}
                  </label>
                  <input
                    type="number"
                    min={0}
                    max={10000}
                    disabled={!form.lowStockAlertEnabled}
                    value={form.lowStockThreshold}
                    onChange={(e) =>
                      setForm((p) => ({
                        ...p,
                        lowStockThreshold: Math.max(0, Number(e.target.value) || 0),
                      }))
                    }
                    className="w-full p-2.5 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold text-slate-800 outline-none disabled:opacity-50"
                  />
                </div>
              </div>

              <label className="flex items-center gap-2.5 p-3 bg-slate-50 rounded-xl cursor-pointer">
                <input
                  type="checkbox"
                  checked={form.soundEffects}
                  onChange={(e) => setForm((p) => ({ ...p, soundEffects: e.target.checked }))}
                  className="w-4 h-4 text-indigo-600 rounded"
                />
                <span className="text-xs font-bold text-slate-700 flex items-center gap-1.5">
                  <Volume2 size={14} className="text-indigo-500" />
                  {lang === "ar" ? "تفعيل الأصوات التنبيهية والباركود" : "Enable Action & Barcode Sounds"}
                </span>
              </label>
            </div>
          </Card>
        </div>
      )}

      {/* Action Footer */}
      <div className="flex flex-wrap items-center justify-between gap-3 pt-2">
        <button
          type="button"
          onClick={handleResetDefaults}
          disabled={saving || loading}
          className="px-5 py-3 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-xl text-xs font-black flex items-center gap-2 transition-all active:scale-95 disabled:opacity-50"
        >
          <RotateCcw size={16} />
          {lang === "ar"
            ? `استعادة افتراضيات (${roleDef.nameAr})`
            : `Reset to ${roleDef.name} Defaults`}
        </button>

        <button
          type="button"
          onClick={handleSave}
          disabled={saving || loading}
          className="px-8 py-3.5 bg-indigo-600 hover:bg-indigo-700 text-white rounded-xl text-sm font-black shadow-lg shadow-indigo-200 flex items-center gap-2.5 transition-all active:scale-95 disabled:opacity-50"
        >
          <Save size={18} />
          {saving
            ? lang === "ar"
              ? "جاري الحفظ..."
              : "Saving..."
            : lang === "ar"
              ? "حفظ إعدادات المستخدم"
              : "Save User Settings"}
        </button>
      </div>
    </div>
  );
};
