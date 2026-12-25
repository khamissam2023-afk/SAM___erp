import React, { useEffect } from "react";
import {
  LayoutDashboard,
  DollarSign,
  Clock,
  ShoppingCart,
  Users as UsersIcon,
  Building2,
  Package,
  Tag,
  Warehouse,
  ArrowLeftRight,
  RefreshCcw,
  BookOpen,
  Receipt,
  Wallet,
  BarChart3,
  Settings,
  Settings2,
  LogOut,
  X,
  Laptop,
} from "lucide-react";
import { PWAInstallButton } from "./HybridDesktopView";

export interface MobileNavDrawerProps {
  isOpen: boolean;
  onClose: () => void;
  lang: "ar" | "en";
  currentView: string;
  onNavigate: (view: any) => void;
  hasPermission: (perm: string) => boolean;
  companyName?: string;
  userName: string;
  roleLabel: string;
  roleBadgeClass: string;
  heldSalesCount: number;
  customersCount: number;
  suppliersCount: number;
  productsCount: number;
  onLogout: () => void;
}

interface DrawerItem {
  id: string;
  labelAr: string;
  labelEn: string;
  icon: React.ReactNode;
  badge?: number;
  accent?: string;
  visible: boolean;
}

export const MobileNavDrawer: React.FC<MobileNavDrawerProps> = ({
  isOpen,
  onClose,
  lang,
  currentView,
  onNavigate,
  hasPermission,
  companyName,
  userName,
  roleLabel,
  roleBadgeClass,
  heldSalesCount,
  customersCount,
  suppliersCount,
  productsCount,
  onLogout,
}) => {
  const isAr = lang === "ar";

  useEffect(() => {
    if (!isOpen) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === "Escape") onClose();
    };
    document.body.style.overflow = "hidden";
    window.addEventListener("keydown", onKeyDown);
    return () => {
      document.body.style.overflow = "";
      window.removeEventListener("keydown", onKeyDown);
    };
  }, [isOpen, onClose]);

  if (!isOpen) return null;

  const groups: Array<{ titleAr: string; titleEn: string; items: DrawerItem[] }> = [
    {
      titleAr: "العمليات اليومية",
      titleEn: "Daily Operations",
      items: [
        {
          id: "overview",
          labelAr: "الصفحة الرئيسية",
          labelEn: "Home Dashboard",
          icon: <LayoutDashboard size={18} />,
          visible: true,
        },
        {
          id: "sales",
          labelAr: "شاشة المبيعات (POS)",
          labelEn: "Sales & POS",
          icon: <DollarSign size={18} />,
          accent: "emerald",
          visible: hasPermission("pos") || hasPermission("sales"),
        },
        {
          id: "held_sales",
          labelAr: "حجوزات الفواتير",
          labelEn: "Held Invoices",
          icon: <Clock size={18} />,
          badge: heldSalesCount > 0 ? heldSalesCount : undefined,
          accent: "amber",
          visible: hasPermission("pos") || hasPermission("sales"),
        },
        {
          id: "purchases",
          labelAr: "إدارة المشتريات",
          labelEn: "Purchases",
          icon: <ShoppingCart size={18} />,
          visible: hasPermission("purchases"),
        },
      ],
    },
    {
      titleAr: "العملاء والموردون",
      titleEn: "Customers & Suppliers",
      items: [
        {
          id: "customers",
          labelAr: "قسم العملاء (صفحات إكسل)",
          labelEn: "Customers (Excel)",
          icon: <UsersIcon size={18} />,
          badge: customersCount,
          visible: hasPermission("customers"),
        },
        {
          id: "suppliers",
          labelAr: "قسم الموردين",
          labelEn: "Suppliers",
          icon: <Building2 size={18} />,
          badge: suppliersCount,
          visible: hasPermission("suppliers"),
        },
      ],
    },
    {
      titleAr: "المخازن والمنتجات",
      titleEn: "Inventory & Warehouses",
      items: [
        {
          id: "inventory",
          labelAr: "المخزن والأصناف",
          labelEn: "Inventory & Items",
          icon: <Package size={18} />,
          badge: productsCount,
          visible: hasPermission("inventory"),
        },
        {
          id: "categories",
          labelAr: "الأقسام والتصنيفات",
          labelEn: "Categories",
          icon: <Tag size={18} />,
          visible: hasPermission("categories"),
        },
        {
          id: "warehouses",
          labelAr: "المخازن والفروع",
          labelEn: "Warehouses",
          icon: <Warehouse size={18} />,
          visible: hasPermission("warehouses"),
        },
        {
          id: "transfers",
          labelAr: "تحويلات المخزون",
          labelEn: "Stock Transfers",
          icon: <ArrowLeftRight size={18} />,
          visible: hasPermission("transfers"),
        },
        {
          id: "adjustments",
          labelAr: "تسويات المخزون",
          labelEn: "Stock Adjustments",
          icon: <RefreshCcw size={18} />,
          visible: hasPermission("inventory"),
        },
      ],
    },
    {
      titleAr: "المالية والتقارير",
      titleEn: "Finance & Reports",
      items: [
        {
          id: "accounts",
          labelAr: "الحسابات والخزينة",
          labelEn: "Accounts",
          icon: <BookOpen size={18} />,
          visible: hasPermission("accounts"),
        },
        {
          id: "expenses",
          labelAr: "المصروفات",
          labelEn: "Expenses",
          icon: <Receipt size={18} />,
          visible: hasPermission("expenses"),
        },
        {
          id: "safes",
          labelAr: "إدارة الخزائن",
          labelEn: "Safes",
          icon: <Wallet size={18} />,
          visible: hasPermission("safes"),
        },
        {
          id: "reports",
          labelAr: "التقارير و PDF",
          labelEn: "Reports & PDF",
          icon: <BarChart3 size={18} />,
          visible: hasPermission("reports"),
        },
      ],
    },
    {
      titleAr: "النظام والمستخدمون",
      titleEn: "System & Users",
      items: [
        {
          id: "users",
          labelAr: "إدارة المستخدمين",
          labelEn: "Users & Roles",
          icon: <UsersIcon size={18} />,
          visible: hasPermission("users"),
        },
        {
          id: "settings",
          labelAr: "إعدادات النظام",
          labelEn: "System Settings",
          icon: <Settings size={18} />,
          visible: hasPermission("settings"),
        },
        {
          id: "hybrid_desktop",
          labelAr: "النظام الهجين (سطح المكتب)",
          labelEn: "Hybrid Desktop System",
          icon: <Laptop size={18} />,
          accent: "emerald",
          visible: hasPermission("settings"),
        },
        {
          id: "my_settings",
          labelAr: "إعداداتي الخاصة",
          labelEn: "My Settings",
          icon: <Settings2 size={18} />,
          visible: true,
        },
      ],
    },
  ];

  const handleSelect = (viewId: string) => {
    onNavigate(viewId);
    onClose();
  };

  return (
    <div
      className="lg:hidden fixed inset-0 z-[120] flex"
      dir={isAr ? "rtl" : "ltr"}
    >
      {/* Backdrop */}
      <div
        onClick={onClose}
        className="fixed inset-0 bg-slate-950/55 backdrop-blur-xs transition-opacity"
      />

      {/* Slide-over Drawer Panel */}
      <aside className={`relative z-10 w-[86vw] max-w-[340px] h-[100dvh] bg-white shadow-2xl flex flex-col overflow-hidden animate-in ${isAr ? "slide-in-from-right" : "slide-in-from-left"} duration-200`}>
        {/* Drawer Header */}
        <div className="p-4 border-b border-slate-100 bg-slate-50/80 flex items-center justify-between gap-3 shrink-0">
          <div className="flex items-center gap-3 min-w-0">
            <div
              className={`w-11 h-11 rounded-2xl ${roleBadgeClass} text-white flex items-center justify-center font-black text-base shadow-sm shrink-0`}
            >
              {(userName || "U").charAt(0).toUpperCase()}
            </div>
            <div className="min-w-0">
              <div className="font-black text-slate-900 text-sm truncate">
                {companyName || "SAM ERP"}
              </div>
              <div className="text-xs font-bold text-slate-500 truncate">
                {userName} · {roleLabel}
              </div>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label={isAr ? "إغلاق القائمة" : "Close menu"}
            className="min-w-[44px] min-h-[44px] rounded-xl bg-white border border-slate-200 text-slate-500 hover:text-slate-900 flex items-center justify-center shrink-0 active:scale-95 transition-transform"
          >
            <X size={20} />
          </button>
        </div>

        {/* Scrollable Menu Groups */}
        <nav className="flex-1 min-h-0 overflow-y-auto pos-scrollbar p-3 space-y-5">
          {groups.map((group) => {
            const visibleItems = group.items.filter((it) => it.visible);
            if (visibleItems.length === 0) return null;
            return (
              <div key={group.titleEn} className="space-y-1">
                <div className="px-3 pb-1 text-[11px] font-black text-slate-400">
                  {isAr ? group.titleAr : group.titleEn}
                </div>
                {visibleItems.map((item) => {
                  const isActive = currentView === item.id;
                  return (
                    <button
                      key={item.id}
                      type="button"
                      onClick={() => handleSelect(item.id)}
                      className={`w-full min-h-[44px] px-3.5 py-2.5 rounded-xl flex items-center justify-between gap-3 text-sm font-bold transition-all active:scale-[0.98] ${
                        isActive
                          ? "bg-indigo-600 text-white shadow-md shadow-indigo-200"
                          : "text-slate-700 hover:bg-slate-100"
                      }`}
                    >
                      <span className="flex items-center gap-3 min-w-0">
                        <span
                          className={`shrink-0 ${
                            isActive
                              ? "text-white"
                              : item.accent === "emerald"
                                ? "text-emerald-600"
                                : item.accent === "amber"
                                  ? "text-amber-600"
                                  : "text-slate-400"
                          }`}
                        >
                          {item.icon}
                        </span>
                        <span className="truncate">
                          {isAr ? item.labelAr : item.labelEn}
                        </span>
                      </span>
                      {typeof item.badge === "number" && (
                        <span
                          className={`text-xs font-mono font-black shrink-0 ${
                            isActive ? "text-indigo-100" : "text-slate-400"
                          }`}
                        >
                          {item.badge}
                        </span>
                      )}
                    </button>
                  );
                })}
              </div>
            );
          })}
        </nav>

        {/* Drawer Footer: Install & Logout */}
        <div className="p-3 border-t border-slate-100 bg-slate-50/70 pb-safe shrink-0 space-y-2">
          <PWAInstallButton lang={lang} showDesktopFallback fullWidth />
          <button
            type="button"
            onClick={() => {
              onClose();
              onLogout();
            }}
            className="w-full min-h-[44px] px-4 py-2.5 rounded-xl bg-rose-50 hover:bg-rose-100 text-rose-700 text-sm font-black flex items-center justify-center gap-2 transition-colors"
          >
            <LogOut size={18} />
            {isAr ? "تسجيل الخروج" : "Logout"}
          </button>
        </div>
      </aside>
    </div>
  );
};
