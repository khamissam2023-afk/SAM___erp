export type UserRoleKey = 'admin' | 'manager' | 'accountant' | 'cashier';

export interface RoleDefinition {
  id: UserRoleKey;
  name: string;
  nameAr: string;
  description: string;
  descriptionAr: string;
  badgeClass: string;
  pillClass: string;
  permissions: string[];
}

export const ROLE_DEFINITIONS: Record<UserRoleKey, RoleDefinition> = {
  admin: {
    id: 'admin',
    name: 'General Manager',
    nameAr: 'مدير عام',
    description: 'Full access to all system modules, user management, and global configurations.',
    descriptionAr: 'صلاحيات كاملة على جميع أقسام النظام وإدارة المستخدمين والإعدادات العامة.',
    badgeClass: 'bg-rose-500 shadow-rose-100',
    pillClass: 'bg-rose-50 text-rose-700 border-rose-200',
    permissions: [
      'pos', 'sales', 'purchases', 'users', 'settings', 'reports',
      'inventory', 'accounts', 'expenses', 'suppliers', 'customers',
      'categories', 'warehouses', 'safes', 'transfers'
    ],
  },
  manager: {
    id: 'manager',
    name: 'Branch Manager',
    nameAr: 'مدير فرع',
    description: 'Manages branch operations, inventory, sales, purchases, and branch reports.',
    descriptionAr: 'إدارة تشغيل الفرع، المخزون، المبيعات، المشتريات، والتقارير اليومية للفرع.',
    badgeClass: 'bg-blue-500 shadow-blue-100',
    pillClass: 'bg-blue-50 text-blue-700 border-blue-200',
    permissions: [
      'pos', 'sales', 'purchases', 'reports', 'inventory', 'accounts',
      'expenses', 'suppliers', 'customers', 'categories', 'warehouses',
      'safes', 'transfers'
    ],
  },
  accountant: {
    id: 'accountant',
    name: 'Accountant',
    nameAr: 'محاسب',
    description: 'Focused on financial accounts, safes, expenses, invoices, and financial reporting.',
    descriptionAr: 'مختص بالحسابات المالية، الخزن، المصروفات، الفواتير، والتقارير المحاسبية.',
    badgeClass: 'bg-amber-500 shadow-amber-100',
    pillClass: 'bg-amber-50 text-amber-700 border-amber-200',
    permissions: [
      'accounts', 'expenses', 'reports', 'sales', 'purchases',
      'suppliers', 'customers', 'safes'
    ],
  },
  cashier: {
    id: 'cashier',
    name: 'Cashier',
    nameAr: 'كاشير',
    description: 'Fast point-of-sale checkout, receipt printing, and customer billing.',
    descriptionAr: 'نقطة البيع السريعة، طباعة الإيصالات، وإدارة فواتير العملاء.',
    badgeClass: 'bg-emerald-500 shadow-emerald-100',
    pillClass: 'bg-emerald-50 text-emerald-700 border-emerald-200',
    permissions: ['pos', 'sales', 'customers'],
  },
};

export function normalizeRole(role?: string | null): UserRoleKey {
  if (role === 'admin' || role === 'manager' || role === 'accountant' || role === 'cashier') {
    return role;
  }
  // Map legacy 'employee' or unknown roles to cashier
  return 'cashier';
}

export function getRoleDefinition(role?: string | null): RoleDefinition {
  return ROLE_DEFINITIONS[normalizeRole(role)];
}

export function getRoleLabel(role: string | undefined | null, lang: 'ar' | 'en'): string {
  const def = getRoleDefinition(role);
  return lang === 'ar' ? def.nameAr : def.name;
}

export type AccentColorId = 'indigo' | 'emerald' | 'rose' | 'amber' | 'slate' | 'violet';
export type BackgroundMode = 'default' | 'minimal' | 'dark';
export type PaymentMethodType = 'cash' | 'card' | 'bank' | 'vodafone' | 'instapay';
export type ReportPeriodType = 'today' | 'week' | 'month' | 'year';

export const ACCENT_COLOR_HEX: Record<AccentColorId, string> = {
  indigo: '#6366f1',
  emerald: '#10b981',
  rose: '#f43f5e',
  amber: '#f59e0b',
  slate: '#475569',
  violet: '#8b5cf6',
};

export interface UserSettings {
  userId: string;
  username: string;
  role: string;
  // Interface & Appearance
  language: 'ar' | 'en';
  accentColor: AccentColorId;
  background: BackgroundMode;
  backgroundImage: string | null;
  showCharts: boolean;
  compactMode: boolean;
  // Workspace & Navigation
  defaultView: string;
  defaultWarehouseId: string;
  defaultSafeId: string;
  // POS & Cashier Preferences
  defaultPaymentMethod: PaymentMethodType;
  defaultTaxRate: number;
  maxDiscountPercent: number;
  autoPrintReceipt: boolean;
  preferredPrinterId: string;
  showPosNumpad: boolean;
  // Accounting, Reports & Alerts
  defaultReportPeriod: ReportPeriodType;
  lowStockAlertEnabled: boolean;
  lowStockThreshold: number;
  soundEffects: boolean;
  updatedAt?: any;
}

export function getDefaultUserSettings(user: {
  id: string;
  username: string;
  role?: string;
  warehouseId?: string | null;
  safeId?: string | null;
}): UserSettings {
  const roleKey = normalizeRole(user.role);

  const rolePresets: Record<UserRoleKey, Partial<UserSettings>> = {
    admin: {
      accentColor: 'indigo',
      defaultView: 'overview',
      showCharts: true,
      maxDiscountPercent: 100,
      defaultTaxRate: 14,
      autoPrintReceipt: false,
      showPosNumpad: false,
      defaultReportPeriod: 'month',
      lowStockAlertEnabled: true,
      lowStockThreshold: 5,
      soundEffects: true,
    },
    manager: {
      accentColor: 'violet',
      defaultView: 'overview',
      showCharts: true,
      maxDiscountPercent: 25,
      defaultTaxRate: 14,
      autoPrintReceipt: false,
      showPosNumpad: false,
      defaultReportPeriod: 'week',
      lowStockAlertEnabled: true,
      lowStockThreshold: 10,
      soundEffects: true,
    },
    accountant: {
      accentColor: 'amber',
      defaultView: 'accounts',
      showCharts: true,
      maxDiscountPercent: 15,
      defaultTaxRate: 14,
      autoPrintReceipt: false,
      showPosNumpad: false,
      defaultReportPeriod: 'month',
      lowStockAlertEnabled: false,
      lowStockThreshold: 5,
      soundEffects: false,
    },
    cashier: {
      accentColor: 'emerald',
      defaultView: 'sales',
      showCharts: false,
      maxDiscountPercent: 5,
      defaultTaxRate: 14,
      autoPrintReceipt: true,
      showPosNumpad: true,
      defaultReportPeriod: 'today',
      lowStockAlertEnabled: true,
      lowStockThreshold: 3,
      soundEffects: true,
    },
  };

  const preset = rolePresets[roleKey];

  return {
    userId: user.id,
    username: user.username || 'User',
    role: roleKey,
    language: 'ar',
    accentColor: preset.accentColor || 'indigo',
    background: 'default',
    backgroundImage: null,
    showCharts: preset.showCharts ?? true,
    compactMode: false,
    defaultView: preset.defaultView || 'overview',
    defaultWarehouseId: user.warehouseId || '',
    defaultSafeId: user.safeId || '',
    defaultPaymentMethod: 'cash',
    defaultTaxRate: preset.defaultTaxRate ?? 14,
    maxDiscountPercent: preset.maxDiscountPercent ?? 10,
    autoPrintReceipt: preset.autoPrintReceipt ?? false,
    preferredPrinterId: '',
    showPosNumpad: preset.showPosNumpad ?? false,
    defaultReportPeriod: preset.defaultReportPeriod || 'month',
    lowStockAlertEnabled: preset.lowStockAlertEnabled ?? true,
    lowStockThreshold: preset.lowStockThreshold ?? 5,
    soundEffects: preset.soundEffects ?? true,
  };
}

const VALID_ACCENTS: AccentColorId[] = ['indigo', 'emerald', 'rose', 'amber', 'slate', 'violet'];
const VALID_BACKGROUNDS: BackgroundMode[] = ['default', 'minimal', 'dark'];
const VALID_PAYMENTS: PaymentMethodType[] = ['cash', 'card', 'bank', 'vodafone', 'instapay'];
const VALID_PERIODS: ReportPeriodType[] = ['today', 'week', 'month', 'year'];

export function sanitizeUserSettings(
  raw: Partial<UserSettings> | null | undefined,
  fallback: UserSettings
): UserSettings {
  const src = raw || {};
  const clampNum = (val: any, min: number, max: number, def: number) => {
    const n = Number(val);
    if (!Number.isFinite(n)) return def;
    return Math.min(max, Math.max(min, n));
  };

  return {
    userId: String(src.userId || fallback.userId).slice(0, 128),
    username: String(src.username || fallback.username).slice(0, 100),
    role: String(src.role || fallback.role).slice(0, 50),
    language: src.language === 'en' ? 'en' : src.language === 'ar' ? 'ar' : fallback.language,
    accentColor: VALID_ACCENTS.includes(src.accentColor as AccentColorId)
      ? (src.accentColor as AccentColorId)
      : fallback.accentColor,
    background: VALID_BACKGROUNDS.includes(src.background as BackgroundMode)
      ? (src.background as BackgroundMode)
      : fallback.background,
    backgroundImage:
      typeof src.backgroundImage === 'string' && src.backgroundImage.length <= 800000
        ? src.backgroundImage
        : src.backgroundImage === null
          ? null
          : fallback.backgroundImage,
    showCharts: typeof src.showCharts === 'boolean' ? src.showCharts : fallback.showCharts,
    compactMode: typeof src.compactMode === 'boolean' ? src.compactMode : fallback.compactMode,
    defaultView: String(src.defaultView || fallback.defaultView).slice(0, 50),
    defaultWarehouseId: String(src.defaultWarehouseId ?? fallback.defaultWarehouseId).slice(0, 128),
    defaultSafeId: String(src.defaultSafeId ?? fallback.defaultSafeId).slice(0, 128),
    defaultPaymentMethod: VALID_PAYMENTS.includes(src.defaultPaymentMethod as PaymentMethodType)
      ? (src.defaultPaymentMethod as PaymentMethodType)
      : fallback.defaultPaymentMethod,
    defaultTaxRate: clampNum(src.defaultTaxRate, 0, 100, fallback.defaultTaxRate),
    maxDiscountPercent: clampNum(src.maxDiscountPercent, 0, 100, fallback.maxDiscountPercent),
    autoPrintReceipt:
      typeof src.autoPrintReceipt === 'boolean' ? src.autoPrintReceipt : fallback.autoPrintReceipt,
    preferredPrinterId: String(src.preferredPrinterId ?? fallback.preferredPrinterId).slice(0, 128),
    showPosNumpad: typeof src.showPosNumpad === 'boolean' ? src.showPosNumpad : fallback.showPosNumpad,
    defaultReportPeriod: VALID_PERIODS.includes(src.defaultReportPeriod as ReportPeriodType)
      ? (src.defaultReportPeriod as ReportPeriodType)
      : fallback.defaultReportPeriod,
    lowStockAlertEnabled:
      typeof src.lowStockAlertEnabled === 'boolean'
        ? src.lowStockAlertEnabled
        : fallback.lowStockAlertEnabled,
    lowStockThreshold: clampNum(src.lowStockThreshold, 0, 10000, fallback.lowStockThreshold),
    soundEffects: typeof src.soundEffects === 'boolean' ? src.soundEffects : fallback.soundEffects,
  };
}
