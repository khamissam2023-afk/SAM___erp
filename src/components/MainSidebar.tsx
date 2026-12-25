import React from "react";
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
  Laptop,
  LogOut,
  PanelRightClose,
  PanelRightOpen,
  PanelLeftClose,
  PanelLeftOpen,
} from "lucide-react";

export interface MainSidebarProps {
  lang: "ar" | "en";
  currentView: string;
  onNavigate: (view: any) => void;
  hasPermission: (perm: string) => boolean;
  collapsed: boolean;
  onToggleCollapse: () => void;
  heldSalesCount: number;
  customersCount: number;
  suppliersCount: number;
  productsCount: number;
  onLogout: () => void;
}

interface SidebarNavItem {
  id: string;
  labelAr: string;
  labelEn: string;
  icon: React.ReactNode;
  iconColor: string;
  badge?: number;
  shortcut?: string;
  visible: boolean;
}

export const MainSidebar: React.FC<MainSidebarProps> = ({
  lang,
  currentView,
  onNavigate,
  hasPermission,
  collapsed,
  onToggleCollapse,
  heldSalesCount,
  customersCount,
  suppliersCount,
  productsCount,
  onLogout,
}) => {
  const isAr = lang === "ar";

  const groups: Array<{ titleAr: string; titleEn: string; items: SidebarNavItem[] }> = [
    {
      titleAr: "العمليات اليومية",
      titleEn: "Daily Operations",
      items: [
        {
          id: "overview",
          labelAr: "الرئيسية",
          labelEn: "Home Dashboard",
          icon: <LayoutDashboard size={18} />,
          iconColor: "text-teal-600",
          visible: true,
        },
        {
          id: "sales",
          labelAr: "المبيعات ونقطة البيع",
          labelEn: "Sales & POS",
          icon: <DollarSign size={18} />,
          iconColor: "text-emerald-600",
          shortcut: "F1",
          visible: hasPermission("pos") || hasPermission("sales"),
        },
        {
          id: "held_sales",
          labelAr: "حجوزات الفواتير",
          labelEn: "Held Invoices",
          icon: <Clock size={18} />,
          iconColor: "text-amber-600",
          badge: heldSalesCount > 0 ? heldSalesCount : undefined,
          shortcut: "F2",
          visible: hasPermission("pos") || hasPermission("sales"),
        },
        {
          id: "purchases",
          labelAr: "إدارة المشتريات",
          labelEn: "Purchases",
          icon: <ShoppingCart size={18} />,
          iconColor: "text-orange-600",
          shortcut: "F3",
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
          labelAr: "قسم العملاء",
          labelEn: "Customers",
          icon: <UsersIcon size={18} />,
          iconColor: "text-sky-600",
          badge: customersCount,
          shortcut: "F4",
          visible: hasPermission("customers"),
        },
        {
          id: "suppliers",
          labelAr: "قسم الموردين",
          labelEn: "Suppliers",
          icon: <Building2 size={18} />,
          iconColor: "text-amber-700",
          badge: suppliersCount,
          shortcut: "F8",
          visible: hasPermission("suppliers"),
        },
      ],
    },
    {
      titleAr: "المخازن والأصناف",
      titleEn: "Inventory & Stock",
      items: [
        {
          id: "inventory",
          labelAr: "المخزن والأصناف",
          labelEn: "Inventory & Items",
          icon: <Package size={18} />,
          iconColor: "text-cyan-700",
          badge: productsCount,
          visible: hasPermission("inventory"),
        },
        {
          id: "categories",
          labelAr: "الأقسام والتصنيفات",
          labelEn: "Categories",
          icon: <Tag size={18} />,
          iconColor: "text-violet-600",
          visible: hasPermission("categories"),
        },
        {
          id: "warehouses",
          labelAr: "المخازن والفروع",
          labelEn: "Warehouses",
          icon: <Warehouse size={18} />,
          iconColor: "text-cyan-600",
          visible: hasPermission("warehouses"),
        },
        {
          id: "transfers",
          labelAr: "تحويلات المخزون",
          labelEn: "Stock Transfers",
          icon: <ArrowLeftRight size={18} />,
          iconColor: "text-indigo-600",
          visible: hasPermission("transfers"),
        },
        {
          id: "adjustments",
          labelAr: "تسويات المخزون",
          labelEn: "Stock Adjustments",
          icon: <RefreshCcw size={18} />,
          iconColor: "text-slate-600",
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
          iconColor: "text-emerald-700",
          shortcut: "F6",
          visible: hasPermission("accounts"),
        },
        {
          id: "expenses",
          labelAr: "المصروفات",
          labelEn: "Expenses",
          icon: <Receipt size={18} />,
          iconColor: "text-rose-600",
          shortcut: "F9",
          visible: hasPermission("expenses"),
        },
        {
          id: "safes",
          labelAr: "إدارة الخزائن",
          labelEn: "Safes",
          icon: <Wallet size={18} />,
          iconColor: "text-teal-700",
          visible: hasPermission("safes"),
        },
        {
          id: "reports",
          labelAr: "التقارير و PDF",
          labelEn: "Reports & PDF",
          icon: <BarChart3 size={18} />,
          iconColor: "text-indigo-600",
          shortcut: "F7",
          visible: hasPermission("reports"),
        },
      ],
    },
    {
      titleAr: "النظام والإعدادات",
      titleEn: "System & Admin",
      items: [
        {
          id: "users",
          labelAr: "إدارة المستخدمين",
          labelEn: "Users & Roles",
          icon: <UsersIcon size={18} />,
          iconColor: "text-violet-600",
          visible: hasPermission("users"),
        },
        {
          id: "hybrid_desktop",
          labelAr: "سطح المكتب الهجين",
          labelEn: "Hybrid Desktop",
          icon: <Laptop size={18} />,
          iconColor: "text-slate-800",
          visible: hasPermission("settings"),
        },
        {
          id: "settings",
          labelAr: "إعدادات النظام",
          labelEn: "System Settings",
          icon: <Settings size={18} />,
          iconColor: "text-slate-700",
          visible: hasPermission("settings"),
        },
        {
          id: "my_settings",
          labelAr: "إعداداتي الخاصة",
          labelEn: "My Settings",
          icon: <Settings2 size={18} />,
          iconColor: "text-indigo-600",
          visible: true,
        },
      ],
    },
  ];

  const CollapseIcon = isAr
    ? collapsed
      ? PanelRightOpen
      : PanelRightClose
    : collapsed
      ? PanelLeftOpen
      : PanelLeftClose;

  return (
    <aside
      aria-label={isAr ? "القوائم الرئيسية" : "Main navigation sidebar"}
      className={`hidden lg:flex flex-col shrink-0 sticky top-[69px] xl:top-[73px] h-[calc(100dvh-69px)] xl:h-[calc(100dvh-73px)] bg-white/95 backdrop-blur-md ${
        isAr ? "border-l" : "border-r"
      } border-teal-100/90 shadow-[0_4px_24px_rgba(15,118,110,0.05)] transition-all duration-200 z-30 ${
        collapsed ? "w-[76px]" : "w-[232px] xl:w-[260px]"
      }`}
    >
      {/* Sidebar Header / Collapse Toggle */}
      <div
        className={`px-3 py-3 border-b border-teal-100/80 flex items-center ${
          collapsed ? "justify-center" : "justify-between"
        } gap-2 shrink-0`}
      >
        {!collapsed && (
          <span className="text-xs font-extrabold text-teal-900 truncate">
            {isAr ? "القوائم الرئيسية" : "Main Menus"}
          </span>
        )}
        <button
          type="button"
          onClick={onToggleCollapse}
          title={
            collapsed
              ? isAr
                ? "توسيع الشريط الجانبي"
                : "Expand sidebar"
              : isAr
                ? "تصغير الشريط الجانبي"
                : "Collapse sidebar"
          }
          aria-label={
            collapsed
              ? isAr
                ? "توسيع الشريط الجانبي"
                : "Expand sidebar"
              : isAr
                ? "تصغير الشريط الجانبي"
                : "Collapse sidebar"
          }
          className="w-9 h-9 rounded-xl bg-teal-50/80 hover:bg-teal-100 text-teal-800 flex items-center justify-center transition-colors shrink-0"
        >
          <CollapseIcon size={17} />
        </button>
      </div>

      {/* Scrollable Navigation Groups */}
      <nav className="flex-1 min-h-0 overflow-y-auto pos-scrollbar p-2.5 space-y-5">
        {groups.map((group) => {
          const visibleItems = group.items.filter((it) => it.visible);
          if (visibleItems.length === 0) return null;
          return (
            <div key={group.titleEn} className="space-y-1">
              {!collapsed && (
                <div className="px-2.5 pb-1 text-[11px] font-bold text-slate-400">
                  {isAr ? group.titleAr : group.titleEn}
                </div>
              )}
              {visibleItems.map((item) => {
                const isActive = currentView === item.id;
                const label = isAr ? item.labelAr : item.labelEn;
                return (
                  <button
                    key={item.id}
                    type="button"
                    onClick={() => onNavigate(item.id)}
                    title={collapsed ? `${label}${item.shortcut ? ` (${item.shortcut})` : ""}` : undefined}
                    className={`w-full min-h-[40px] ${
                      collapsed ? "px-0 justify-center" : "px-3 justify-between"
                    } py-2 rounded-xl flex items-center gap-2.5 text-[13px] font-bold transition-all active:scale-[0.98] whitespace-nowrap ${
                      isActive
                        ? "bg-[#0F766E] text-white shadow-sm"
                        : "text-slate-700 hover:bg-teal-50/80 hover:text-teal-950"
                    }`}
                  >
                    <span className={`flex items-center gap-2.5 min-w-0 ${collapsed ? "justify-center" : ""}`}>
                      <span
                        className={`shrink-0 ${
                          isActive ? "text-white" : item.iconColor
                        }`}
                      >
                        {item.icon}
                      </span>
                      {!collapsed && <span className="truncate">{label}</span>}
                    </span>

                    {!collapsed && (typeof item.badge === "number" || item.shortcut) && (
                      <span
                        className={`text-[11px] font-mono tabular-nums font-bold shrink-0 ${
                          isActive ? "text-teal-100" : "text-slate-400"
                        }`}
                      >
                        {typeof item.badge === "number" ? item.badge : item.shortcut}
                      </span>
                    )}
                  </button>
                );
              })}
            </div>
          );
        })}
      </nav>

      {/* Sidebar Footer: Quick Logout */}
      <div className="p-2.5 border-t border-teal-100/80 shrink-0">
        <button
          type="button"
          onClick={onLogout}
          title={collapsed ? (isAr ? "تسجيل الخروج" : "Logout") : undefined}
          className={`w-full min-h-[40px] ${
            collapsed ? "px-0 justify-center" : "px-3 justify-start"
          } py-2 rounded-xl bg-rose-50 hover:bg-rose-100 text-rose-700 text-[13px] font-extrabold flex items-center gap-2.5 transition-colors whitespace-nowrap`}
        >
          <LogOut size={17} className="shrink-0" />
          {!collapsed && <span>{isAr ? "تسجيل الخروج" : "Logout"}</span>}
        </button>
      </div>
    </aside>
  );
};
