import * as XLSX from "xlsx";
import { jsPDF } from "jspdf";
import 'jspdf-autotable';
import html2canvas from "html2canvas";
import Barcode from "react-barcode";
import { 
  LayoutDashboard, 
  FileText, 
  Users as UsersIcon, 
  Settings, 
  HelpCircle, 
  Bell, 
  Search, 
  PieChart,
  DollarSign,
  Wallet,
  Building2,
  ShoppingCart,
  PlusCircle,
  Save,
  LogOut,
  UserPlus,
  Box,
  Package,
  Layers,
  Image as ImageIcon,
  Download,
  Upload as UploadIcon,
  Trash2,
  MessageSquare,
  Repeat,
  Database,
  Warehouse,
  Tag,
  Settings2,
  Printer,
  ChevronLeft,
  ChevronRight,
  TrendingUp,
  BarChart3,
  Calendar,
  Zap,
  ArrowDown,
  Smartphone,
  CheckCircle2,
  AlertTriangle,
  History,
  FileDown,
  Edit2,
  RefreshCw,
  Plus,
  Minus,
  ArrowUp,
  Edit,
  X,
  Clock,
  Play,
  Wifi,
  Usb,
  Bluetooth,
  RefreshCcw,
  ChefHat,
  CreditCard,
  Filter,
  BookOpen,
  Percent,
  Check,
  Barcode as BarcodeIcon,
  MapPin,
  ArrowRight,
  ArrowLeft,
  ArrowLeftRight,
  Delete,
  Hash,
  XCircle,
  User as UserIcon,
  Eye,
  Send,
  Receipt,
  Lock,
  Unlock,
  Menu,
  Laptop,
  Command,
  Maximize2,
  Minimize2,
  Volume2,
  VolumeX
} from "lucide-react";
import { Card, CardContent } from "@/components/ui/card";
import { 
  BarChart, 
  Bar, 
  XAxis, 
  YAxis, 
  CartesianGrid, 
  Tooltip, 
  Legend, 
  ResponsiveContainer,
  LineChart,
  Line,
  Cell
} from "recharts";
import { motion, AnimatePresence } from "motion/react";
import React, { useState, useEffect, useMemo, useCallback, memo, useRef } from "react";
import { 
  collection, 
  addDoc, 
  getDocs, 
  updateDoc, 
  deleteDoc, 
  doc, 
  query, 
  orderBy, 
  onSnapshot,
  where,
  setDoc,
  getDoc,
  serverTimestamp,
  increment,
  runTransaction,
  writeBatch,
  limit
} from "firebase/firestore";
import { 
  signInWithPopup, 
  signOut,
  onAuthStateChanged,
  setPersistence,
  browserLocalPersistence,
  browserSessionPersistence
} from "firebase/auth";
import type { User } from "firebase/auth";
import { db, auth, googleProvider } from "./lib/firebase";
import {
  ROLE_DEFINITIONS,
  ACCENT_COLOR_HEX,
  getDefaultUserSettings,
  getRoleDefinition,
  getRoleLabel,
  normalizeRole,
  sanitizeUserSettings,
  type UserSettings,
} from "./lib/userSettings";
import { UserSettingsPanel } from "./components/UserSettingsPanel";
import { PartnersManager } from "./components/PartnersManager";
import { CompanyLogoModal, compressLogoFile, getLogoSrc } from "./components/CompanyLogoModal";
import {
  DocumentPreviewModal,
  type PreviewInvoiceData,
  type PrintPaperFormat,
} from "./components/DocumentPreviewModal";
import { ReportsCenter } from "./components/ReportsCenter";
import { CustomersExcelSheet } from "./components/CustomersExcelSheet";
import { HeldInvoicesSection } from "./components/HeldInvoicesSection";
import { ErpExcelSheet, type ExcelColumn, type ExcelSheetTab } from "./components/ErpExcelSheet";
import { FinancialAccountsSection } from "./components/FinancialAccountsSection";
import { MobileNavDrawer } from "./components/MobileNavDrawer";
import { MainSidebar } from "./components/MainSidebar";
import {
  HybridDesktopView,
  PWAInstallButton,
  OfflineIndicator,
  DesktopCommandPalette,
  type CommandPaletteItem,
} from "./components/HybridDesktopView";
import {
  applyHybridNetworkMode,
  forceCloudSyncNow,
  loadHybridPrefs,
  requestPersistentStorage,
  saveHybridPrefs,
  subscribeLocalFirstSyncStatus,
  type HybridPreferences,
  type LocalFirstSyncStatus,
} from "./lib/hybridEngine";
import {
  deleteSaleAndRestoreStock,
  buildPreviewInvoiceFromSale,
} from "./lib/invoiceActions";

enum OperationType {
  CREATE = 'create',
  UPDATE = 'update',
  DELETE = 'delete',
  LIST = 'list',
  GET = 'get',
  WRITE = 'write',
}

interface FirestoreErrorInfo {
  error: string;
  operationType: OperationType;
  path: string | null;
  authInfo: {
    userId?: string | null;
    email?: string | null;
    emailVerified?: boolean | null;
    isAnonymous?: boolean | null;
  }
}

function handleFirestoreError(error: unknown, operationType: OperationType, path: string | null) {
  const errInfo: FirestoreErrorInfo = {
    error: error instanceof Error ? error.message : String(error),
    authInfo: {
      userId: auth.currentUser?.uid,
      email: auth.currentUser?.email,
      emailVerified: auth.currentUser?.emailVerified,
      isAnonymous: auth.currentUser?.isAnonymous,
    },
    operationType,
    path
  }
  console.error('Firestore Error: ', JSON.stringify(errInfo));
  throw new Error(JSON.stringify(errInfo));
}

async function addSystemLog(action: string, details?: string, entity?: string, currentUser?: { uid?: string, id?: string, username?: string, displayName?: string, email?: string }) {
  try {
    const userId = currentUser?.uid || currentUser?.id;
    if (!userId && !auth.currentUser) return;
    
    await addDoc(collection(db, "system_logs"), {
      action,
      userId: userId || auth.currentUser?.uid,
      username: currentUser?.username || currentUser?.displayName || currentUser?.email || auth.currentUser?.displayName || auth.currentUser?.email || 'System Account',
      details: details || "",
      entity: entity || "general",
      timestamp: serverTimestamp()
    });
  } catch (err) {
    console.warn("Log record partial failure", err);
  }
}

const filterBoolean = (arr: any[]) => arr.filter(Boolean);

const translations = {
  ar: {
    title: "SAM___ERP",
    stats: [
      { title: "الإيرادات", value: "0" },
      { title: "المصروفات", value: "0" },
      { title: "العملاء", value: "0" },
      { title: "الفواتير المستحقة", value: "0" },
    ],
    nav: ["الإعدادات", "التقارير", "الموردين", "العملاء", "المصروفات", "المشتريات", "الميزانية", "النسخ الاحتياطي"],
    sidebar: ["حسابات", "الفواتير", "فاتورة جديدة", "إضافة عملية بيع", "إضافة عملية شراء", "حسابات البنك"],
    invoices: "الفواتير الأخيرة",
    invoiceTable: ["رقم الفاتورة", "التاريخ", "العميل", "الحالة", "المبلغ"],
    status: "مدفوعة",
    login: "تسجيل الدخول",
    logout: "تسجيل الخروج",
    username: "اسم المستخدم",
    password: "كلمة المرور",
    selectLang: "اختر اللغة",
    users: "إدارة المستخدمين",
    addUser: "إضافة مستخدم",
    role: "الصلاحية",
    actions: "الإجراءات",
    logo: "شعار النظام",
    uploadLogo: "اختر شعار جديد",
    save: "حفظ الشعار",
    saveProps: "حفظ خصائص النظام",
    settings: "إعدادات النظام",
    resetSystem: "مسح جميع بيانات النظام",
    resetWarning: "تحذير: هذا الإجراء سيقوم بحذف جميع المستخدمين، الفواتير، والشعار بشكل نهائي ولا يمكن التراجع عنه.",
    sales: "المبيعات",
    purchases: "المشتريات",
    accounts: "الحسابات المالية",
    home: "الرئيسية",
    systemProps: "خصائص النظام",
    addSales: "إضافة فاتورة مبيعات",
    addPurchase: "إضافة أمر شراء",
    customer: "العميل",
    supplier: "المورد",
    amount: "المبلغ",
    date: "التاريخ",
    invoiceNo: "رقم الفاتورة",
    orderNo: "رقم الأمر",
    newInvoice: "فاتورة جديدة",
    newOrder: "أمر شراء جديد",
    statusCompleted: "مكتملة",
    statusPending: "قيد الانتظار",
    warehouses: "إدارة المخازن",
    safes: "إدارة الخزائن (الخزن)",
    warehouseName: "اسم المخزن",
    safeName: "اسم الخزنة",
    location: "الموقع",
    balance: "الرصيد الافتتاحي",
    addWarehouse: "إضافة مخزن",
    addSafe: "إضافة خزنة",
    inventory: "تحميل الجرد",
    categories: "الأقسام / الأصناف",
    addCategory: "إضافة قسم جديد",
    categoryName: "اسم القسم",
    addItems: "إضافة صنف جديد",
    itemName: "اسم الصنف",
    purchasePrice: "سعر الشراء",
    sellingPrice: "سعر البيع",
    quantity: "الكمية",
    color: "اللون",
    size: "المقاس",
    description: "الوصف",
    itemCode: "كود الصنف",
    serialNo: "سريال الصنف",
    barcode: "باركود",
    uploadImage: "تحميل صورة الصنف",
    importExcel: "استيراد من إكسيل",
    exportExcel: "تصدير إلى إكسيل",
    selectCategory: "اختر القسم",
    selectWarehouse: "اختر المخزن",
    edit: "تعديل",
    delete: "حذف",
    fromDate: "من تاريخ",
    toDate: "إلى تاريخ",
    searchCustomer: "ابحث عن عميل...",
    rememberMe: "تسجيل الدخول تلقائياً",
    offers: "العروض والتخفيضات",
    offerPrice: "سعر العرض",
    offerExpiry: "نهاية العرض",
    returns: "المرتجعات",
    addReturn: "إضافة مرتجع مبيعات",
    originalInvoice: "رقم الفاتورة الأصلية",
    returnQty: "كمية المرتجع",
    reason: "سبب المرتجع",
    salesReports: "تقارير المبيعات",
    offerActive: "العرض ساري",
    offerExpired: "العرض منتهي",
    noReturns: "لا توجد مرتجعات مسجلة",
    noData: "لا توجد بيانات متاحة",
    backupTitle: "إدارة النسخ الاحتياطي",
    exportData: "تصدير البيانات",
    backupDesc: "يتم إدارة النسخ الاحتياطي في كلاود تلقائياً. يمكنك تصدير نسخة محلية (JSON) احترازية الآن.",
    exportReady: "تم تجهيز البيانات"
  },
  en: {
    title: "SAM___ERP",
    overview: "Overview",
    subtitle: "Welcome back, here is your financial summary for this month.",
    stats: [
      { title: "Revenue", value: "0" },
      { title: "Expenses", value: "0" },
      { title: "Customers", value: "0" },
      { title: "Due Invoices", value: "0" },
    ],
    nav: ["Settings", "Reports", "Suppliers", "Customers", "Expenses", "Purchases", "Budget", "Backup"],
    sidebar: ["Accounts", "Invoices", "New Invoice", "Add Sale", "Add Purchase", "Bank Accounts"],
    invoices: "Recent Invoices",
    invoiceTable: ["Invoice #", "Date", "Customer", "Status", "Amount"],
    status: "Paid",
    login: "Login",
    logout: "Logout",
    username: "Username",
    password: "Password",
    selectLang: "Select Language",
    users: "User Management",
    addUser: "Add User",
    role: "Role",
    actions: "Actions",
    logo: "System Logo",
    uploadLogo: "Choose New Logo",
    save: "Save Logo",
    saveProps: "Save System Properties",
    settings: "System Settings",
    resetSystem: "Reset All System Data",
    resetWarning: "Warning: This action will permanently delete all users, invoices, and logos. This cannot be undone.",
    sales: "Sales",
    purchases: "Purchases",
    accounts: "Financial Accounts",
    home: "Home",
    systemProps: "System Properties",
    addSales: "Add Sales Invoice",
    addPurchase: "Add Purchase Order",
    customer: "Customer",
    supplier: "Supplier",
    amount: "Amount",
    date: "Date",
    invoiceNo: "Invoice #",
    orderNo: "Order #",
    newInvoice: "New Invoice",
    newOrder: "New Order",
    statusCompleted: "Completed",
    statusPending: "Pending",
    warehouses: "Warehouse Management",
    safes: "Safe Management",
    warehouseName: "Warehouse Name",
    safeName: "Safe Name",
    location: "Location",
    balance: "Initial Balance",
    addWarehouse: "Add Warehouse",
    addSafe: "Add Safe",
    inventory: "Logistics / Inventory",
    categories: "Categories / Groups",
    addCategory: "Add New Category",
    categoryName: "Category Name",
    addItems: "Add New Item",
    itemName: "Item Name",
    purchasePrice: "Purchase Price",
    sellingPrice: "Selling Price",
    quantity: "Quantity",
    color: "Color",
    size: "Size",
    description: "Description",
    itemCode: "Item Code",
    serialNo: "Serial No",
    barcode: "Barcode",
    uploadImage: "Upload Item Image",
    importExcel: "Import from Excel",
    exportExcel: "Export to Excel",
    selectCategory: "Select Category",
    selectWarehouse: "Select Warehouse",
    edit: "Edit",
    delete: "Delete",
    noData: "No data available",
    fromDate: "From Date",
    toDate: "To Date",
    searchCustomer: "Search customer...",
    rememberMe: "Remember Me",
    offers: "Offers & Discounts",
    offerPrice: "Offer Price",
    offerExpiry: "Offer Expiry",
    returns: "Returns",
    addReturn: "New Sales Return",
    originalInvoice: "Original Invoice #",
    returnQty: "Return Qty",
    reason: "Reason",
    salesReports: "Sales Reports",
    offerActive: "Active Offer",
    offerExpired: "Expired Offer",
    noReturns: "No returns found",
    backupTitle: "Backup Management",
    exportData: "Export Data",
    backupDesc: "Cloud backups are managed automatically. You can export a local (JSON) backup now for safety.",
    exportReady: "Data Prepared"
  }
};

const WarehousesManager = memo(({ lang }: { lang: 'ar' | 'en' }) => {
  const t = translations[lang];
  const [warehouses, setWarehouses] = useState<any[]>([]);
  const [products, setProducts] = useState<any[]>([]);
  const [name, setName] = useState("");
  const [location, setLocation] = useState("");
  const [editingId, setEditingId] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);
  const [actionLoading, setActionLoading] = useState(false);
  const [searchTerm, setSearchTerm] = useState("");
  const [viewedWarehouseId, setViewedWarehouseId] = useState<string | null>(null);

  useEffect(() => { 
    setLoading(true);
    const qW = query(collection(db, "warehouses"), orderBy("name", "asc"));
    const unsubW = onSnapshot(qW, (snapshot) => {
      setWarehouses(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
      setLoading(false);
    }, (error) => handleFirestoreError(error, OperationType.GET, "warehouses"));

    const qP = query(collection(db, "products"));
    const unsubP = onSnapshot(qP, (snapshot) => {
      setProducts(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    }, (error) => handleFirestoreError(error, OperationType.GET, "products"));

    return () => { unsubW(); unsubP(); };
  }, []);

  const getWarehouseStats = (warehouseId: string) => {
    const whProducts = products.filter(p => p.warehouseId === warehouseId);
    const uniqueItems = whProducts.length;
    const totalQty = whProducts.reduce((sum, p) => sum + (p.quantity || 0), 0);
    const purchaseValue = whProducts.reduce((sum, p) => sum + ((p.purchasePrice || 0) * (p.quantity || 0)), 0);
    const sellingValue = whProducts.reduce((sum, p) => sum + ((p.sellingPrice || 0) * (p.quantity || 0)), 0);
    return { uniqueItems, totalQty, purchaseValue, sellingValue };
  };

  const handleAddOrUpdate = async (e?: React.FormEvent) => {
    if (e) { e.preventDefault(); }
    if (!name.trim()) return;
    
    setActionLoading(true);
    try {
      if (editingId) {
        const warehouseRef = doc(db, "warehouses", editingId);
        await updateDoc(warehouseRef, { 
          name: name.trim(), 
          location: location.trim(),
          updatedAt: serverTimestamp()
        });
        setEditingId(null);
      } else {
        await addDoc(collection(db, "warehouses"), { 
          name: name.trim(), 
          location: location.trim(),
          createdAt: serverTimestamp()
        });
      }
      setName(""); setLocation("");
      alert(lang === 'ar' ? "تم الحفظ بنجاح" : "Saved successfully");
    } catch (err: any) {
      handleFirestoreError(err, editingId ? OperationType.UPDATE : OperationType.CREATE, "warehouses");
    } finally {
      setActionLoading(false);
    }
  };

  const handleEdit = (w: any) => {
    setEditingId(w.id);
    setName(w.name);
    setLocation(w.location || "");
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const handleDelete = async (id: string) => {
    if (!window.confirm(lang === 'ar' ? 'هل أنت متأكد من الحذف؟ سيتم حذف جميع البيانات المرتبطة بهذا المخزن.' : 'Are you sure you want to delete this warehouse? All associated data might be affected.')) return;
    try {
      await deleteDoc(doc(db, "warehouses", id));
      alert(lang === 'ar' ? "تم الحذف بنجاح" : "Deleted successfully");
    } catch (err: any) {
      handleFirestoreError(err, OperationType.DELETE, "warehouses/" + id);
    }
  };

  const handleCancel = () => {
    setEditingId(null);
    setName("");
    setLocation("");
  };

  const exportToExcel = () => {
    const ws = XLSX.utils.json_to_sheet(warehouses.map(w => ({
      Name: w.name,
      Location: w.location,
      CreatedAt: w.createdAt?.toDate ? w.createdAt.toDate().toLocaleDateString() : ''
    })));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Warehouses");
    XLSX.writeFile(wb, "Warehouses.xlsx");
  };

  const exportToPDF = () => {
    const doc = new jsPDF();
    doc.text(lang === 'ar' ? 'تقرير المخازن' : 'Warehouses Report', 14, 15);
    (doc as any).autoTable({
      head: [[lang === 'ar' ? 'الاسم' : 'Name', lang === 'ar' ? 'الموقع' : 'Location']],
      body: warehouses.map(w => [w.name, w.location]),
    });
    doc.save("Warehouses.pdf");
  };

  const filteredWarehouses = warehouses.filter(w => 
    w.name?.toLowerCase().includes(searchTerm.toLowerCase()) || 
    w.location?.toLowerCase().includes(searchTerm.toLowerCase())
  );

  return (
    <div className="space-y-4">
      <Card className="p-6 overflow-hidden border-none shadow-[0_8px_30px_rgb(0,0,0,0.04)] rounded-[2rem]">
        <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 mb-8">
          <div>
            <h3 className="font-black text-2xl text-slate-800 tracking-tight flex items-center gap-3">
              <div className="p-2 bg-emerald-600 text-white rounded-xl shadow-lg shadow-emerald-100">
                <Warehouse size={24}/>
              </div>
              {t.warehouses}
            </h3>
            <p className="text-xs text-slate-400 font-bold uppercase tracking-widest mt-1 ml-11">
              {warehouses.length} {lang === 'ar' ? 'مخزن مسجل' : 'Registered Warehouses'}
            </p>
          </div>
          <div className="flex flex-wrap gap-2 w-full md:w-auto">
            <button onClick={exportToExcel} className="min-h-[40px] px-4 py-2 bg-emerald-600 text-white rounded-xl text-xs font-bold hover:bg-emerald-700 transition-all flex items-center gap-2 uppercase">
              Excel
            </button>
            <button onClick={exportToPDF} className="min-h-[40px] px-4 py-2 bg-red-600 text-white rounded-xl text-xs font-bold hover:bg-red-700 transition-all flex items-center gap-2 uppercase">
              PDF
            </button>
            <div className="relative flex-1 min-w-[160px] md:w-64 group">
              <Search className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400 group-focus-within:text-emerald-600 transition-colors" size={18}/>
              <input 
                value={searchTerm}
                onChange={e => setSearchTerm(e.target.value)}
                className="w-full pl-10 pr-4 py-2.5 bg-slate-50 border rounded-xl text-sm focus:ring-4 focus:ring-emerald-100 focus:bg-white focus:border-emerald-200 outline-none transition-all uppercase font-medium"
                placeholder={lang === 'ar' ? 'بحث عن مخزن...' : 'Search warehouse...'}
              />
            </div>
          </div>
        </div>

        <form onSubmit={handleAddOrUpdate} className="bg-slate-50/50 p-6 rounded-[2rem] border border-slate-100 mb-8 space-y-4">
          <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
            <div className="space-y-1">
              <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest ml-1">{t.warehouseName}</label>
              <input required value={name} onChange={e => setName(e.target.value)} className="w-full p-3 border-2 border-transparent bg-white rounded-xl text-sm font-bold focus:border-emerald-100 focus:ring-4 focus:ring-emerald-500/5 outline-none transition-all"/>
            </div>
            <div className="space-y-1">
              <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest ml-1">{t.location}</label>
              <input value={location} onChange={e => setLocation(e.target.value)} className="w-full p-3 border-2 border-transparent bg-white rounded-xl text-sm font-bold focus:border-emerald-100 focus:ring-4 focus:ring-emerald-500/5 outline-none transition-all"/>
            </div>
          </div>
          <div className="flex gap-2">
            <button disabled={actionLoading} type="submit" className={`flex-1 ${editingId ? 'bg-amber-500 shadow-amber-100' : 'bg-emerald-600 shadow-emerald-100'} text-white px-6 py-3 rounded-xl text-sm font-black shadow-lg hover:opacity-90 transition-all active:scale-[0.98] disabled:opacity-50 flex items-center justify-center gap-2 uppercase tracking-tight`}>
              {actionLoading ? <div className="w-4 h-4 border-2 border-white/30 border-t-white rounded-full animate-spin"/> : (editingId ? <Check size={18}/> : <Plus size={18}/>)}
              {editingId ? (lang === 'ar' ? 'تحديث البيانات' : 'Update Data') : t.addWarehouse}
            </button>
            {editingId && (
              <button onClick={handleCancel} type="button" className="px-6 py-3 bg-white text-slate-500 border rounded-xl text-sm font-black hover:bg-slate-50 transition-all uppercase tracking-tight">
                {lang === 'ar' ? 'إلغاء' : 'Cancel'}
              </button>
            )}
          </div>
        </form>

        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
          {filteredWarehouses.map(w => {
            const stats = getWarehouseStats(w.id);
            return (
              <div key={w.id} className="group flex flex-col p-5 bg-white rounded-[2rem] border border-slate-100 hover:border-emerald-100 transition-all hover:shadow-xl relative overflow-hidden">
                <div className="flex justify-between items-start mb-4 relative z-10">
                  <div className="flex items-center gap-3">
                    <div className="w-12 h-12 rounded-xl bg-emerald-50 flex items-center justify-center text-emerald-600 font-black text-xl shadow-inner group-hover:bg-emerald-600 group-hover:text-white transition-all duration-300">
                      {w.name.charAt(0)}
                    </div>
                    <div>
                      <p className="font-black text-lg text-slate-800 tracking-tight leading-none mb-1">{w.name}</p>
                      <p className="text-[10px] text-slate-400 font-bold uppercase tracking-wider flex items-center gap-1">
                        <MapPin size={10} className="text-emerald-300"/> {w.location || (lang === 'ar' ? 'بدون موقع' : 'No location')}
                      </p>
                    </div>
                  </div>
                  <div className="flex gap-1 opacity-100 lg:opacity-0 lg:group-hover:opacity-100 transition-opacity lg:translate-x-4 lg:group-hover:translate-x-0 duration-300">
                    <button onClick={() => handleEdit(w)} className="min-w-[38px] min-h-[38px] p-2 text-slate-500 hover:text-emerald-600 hover:bg-emerald-50 rounded-xl transition-all flex items-center justify-center" title={t.edit}>
                      <Edit size={18}/>
                    </button>
                    <button onClick={() => handleDelete(w.id)} className="min-w-[38px] min-h-[38px] p-2 text-slate-500 hover:text-red-500 hover:bg-red-50 rounded-xl transition-all flex items-center justify-center" title={t.delete}>
                      <Trash2 size={18}/>
                    </button>
                  </div>
                </div>

                <div className="grid grid-cols-2 gap-3 mt-auto relative z-10">
                  <div className="bg-slate-50 p-3 rounded-xl border border-slate-100 transition-colors group-hover:bg-emerald-50/50">
                    <p className="text-[8px] font-black text-slate-400 uppercase tracking-[0.15em] mb-1">{lang === 'ar' ? 'الأصناف' : 'Unique Items'}</p>
                    <p className="font-black text-slate-800 text-lg">{stats.uniqueItems}</p>
                  </div>
                  <div className="bg-slate-50 p-3 rounded-xl border border-slate-100 transition-colors group-hover:bg-emerald-50/50">
                    <p className="text-[8px] font-black text-slate-400 uppercase tracking-[0.15em] mb-1">{lang === 'ar' ? 'الكمية الإجمالية' : 'Total Units'}</p>
                    <p className="font-black text-slate-800 text-lg">{stats.totalQty}</p>
                  </div>
                </div>

                <div className="mt-4 pt-4 border-t border-slate-50 flex justify-between items-center relative z-10">
                   <div>
                     <p className="text-[8px] font-black text-emerald-400 uppercase tracking-widest leading-none">{lang === 'ar' ? 'القيمة الإجمالية (بيع)' : 'Stock Value (Selling)'}</p>
                     <p className="text-sm font-black text-indigo-600 mt-1">{stats.sellingValue.toLocaleString()} <span className="text-[10px] font-normal opacity-50">EGP</span></p>
                   </div>
                   <button 
                    onClick={() => setViewedWarehouseId(w.id === viewedWarehouseId ? null : w.id)}
                    className="p-2 bg-slate-50 text-slate-400 hover:bg-indigo-100 hover:text-indigo-600 rounded-xl transition-all"
                   >
                     {viewedWarehouseId === w.id ? <ArrowUp size={16}/> : <ArrowDown size={16}/>}
                   </button>
                </div>

                {/* Decorative background icon */}
                <Building2 className="absolute -right-4 -bottom-4 text-indigo-50 opacity-10 group-hover:opacity-20 group-hover:scale-110 transition-all duration-500" size={120}/>
              </div>
            );
          })}
        </div>

        {viewedWarehouseId && (
          <div className="mt-8 pt-8 border-t border-slate-100 animate-in slide-in-from-bottom-4 fade-in duration-500">
            <div className="flex justify-between items-center mb-6">
              <h4 className="font-black text-lg text-slate-800 flex items-center gap-2">
                <Box className="text-indigo-500" size={20}/>
                {lang === 'ar' ? 'أصناف المخزن:' : 'Warehouse Products:'} {warehouses.find(w => w.id === viewedWarehouseId)?.name}
              </h4>
              <button onClick={() => setViewedWarehouseId(null)} className="text-[10px] font-bold text-slate-400 hover:text-red-500 uppercase tracking-widest flex items-center gap-1">
                <X size={12}/> {lang === 'ar' ? 'إغلاق العرض' : 'Close View'}
              </button>
            </div>
            <div className="overflow-x-auto rounded-2xl border border-slate-100">
              <table className="w-full text-sm text-left rtl:text-right">
                <thead className="bg-slate-50 text-slate-500 uppercase text-[9px] font-black tracking-widest border-b">
                  <tr>
                    <th className="px-6 py-4">{lang === 'ar' ? 'الصنف' : 'Product'}</th>
                    <th className="px-6 py-4">{lang === 'ar' ? 'باركود' : 'Barcode'}</th>
                    <th className="px-6 py-4">{lang === 'ar' ? 'القيمة' : 'Value'}</th>
                    <th className="px-6 py-4">{lang === 'ar' ? 'الكمية' : 'Quantity'}</th>
                    <th className="px-6 py-4">{lang === 'ar' ? 'الحالة' : 'Status'}</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-50">
                  {products.filter(p => p.warehouseId === viewedWarehouseId).map(p => (
                    <tr key={p.id} className="hover:bg-indigo-50/10 transition-colors">
                      <td className="px-6 py-4 font-bold text-slate-700">{p.name}</td>
                      <td className="px-6 py-4 text-xs font-mono text-slate-400">{p.barcode || p.code}</td>
                      <td className="px-6 py-4">
                        <p className="text-xs font-bold text-emerald-600">{p.sellingPrice.toLocaleString()} EGP</p>
                        <p className="text-[10px] text-slate-300 italic">{p.purchasePrice.toLocaleString()} COST</p>
                      </td>
                      <td className="px-6 py-4 font-black">{p.quantity}</td>
                      <td className="px-6 py-4">
                        <span className={`px-2 py-1 rounded-lg text-[9px] font-black uppercase tracking-tight ${p.quantity < 5 ? 'bg-red-50 text-red-500' : 'bg-emerald-50 text-emerald-500'}`}>
                          {p.quantity <= 0 ? (lang === 'ar' ? 'نافذ' : 'Out') : p.quantity < 5 ? (lang === 'ar' ? 'منخفض' : 'Low') : (lang === 'ar' ? 'متوفر' : 'In Stock')}
                        </span>
                      </td>
                    </tr>
                  ))}
                  {products.filter(p => p.warehouseId === viewedWarehouseId).length === 0 && (
                    <tr>
                      <td colSpan={5} className="px-6 py-12 text-center text-slate-400 italic text-xs">
                        {lang === 'ar' ? 'لا توجد أصناف في هذا المخزن حالياً' : 'No products found in this warehouse'}
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {warehouses.length === 0 && !loading && (
          <div className="text-center py-20 bg-slate-50 rounded-3xl border-4 border-dashed border-white shadow-inner">
             <Building2 className="mx-auto text-indigo-100 mb-4" size={80}/>
             <p className="text-sm text-slate-400 font-black uppercase tracking-[0.2em]">{lang === 'ar' ? 'لا توجد مخازن مضافة' : 'No warehouses found'}</p>
             <p className="text-[10px] text-slate-300 font-bold uppercase mt-2">Add your first warehouse to start managing stock</p>
          </div>
        )}
        {loading && (
          <div className="flex flex-col items-center justify-center py-20 animate-pulse">
            <div className="w-12 h-12 border-4 border-indigo-100 border-t-indigo-600 rounded-full animate-spin mb-4"/>
            <p className="text-xs text-indigo-300 font-black uppercase tracking-widest">{lang === 'ar' ? 'جاري التحميل...' : 'Loading Data...'}</p>
          </div>
        )}
      </Card>
    </div>
  );
});

const SafesManager = memo(({ lang }: { lang: 'ar' | 'en' }) => {
  const t = translations[lang];
  const [safes, setSafes] = useState<any[]>([]);
  const [name, setName] = useState("");
  const [balance, setBalance] = useState("");
  const [currency, setCurrency] = useState("EGP");
  const [editingId, setEditingId] = useState<string | null>(null);
  const [actionLoading, setActionLoading] = useState(false);

  const fetchSafes = () => {
    const q = query(collection(db, "safes"), orderBy("name", "asc"));
    return onSnapshot(q, (snapshot) => {
      const data = snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() }));
      setSafes(data);
    }, (error) => {
      handleFirestoreError(error, OperationType.LIST, "safes");
    });
  };

  useEffect(() => { 
    const unsubscribe = fetchSafes(); 
    return () => unsubscribe();
  }, []);

  const handleAddOrUpdate = async (e?: React.FormEvent) => {
    if (e) { e.preventDefault(); }
    if (!name.trim()) return;
    setActionLoading(true);
    try {
      if (editingId) {
        await updateDoc(doc(db, "safes", editingId), { 
          name: name.trim(),
          updatedAt: serverTimestamp()
        });
        await addSystemLog("SAFE_UPDATED", `Updated safe: ${name.trim()}`, "safes");
        setEditingId(null);
      } else {
        await addDoc(collection(db, "safes"), { 
          name: name.trim(), 
          balance: parseFloat(balance) || 0, 
          currency: currency,
          createdAt: serverTimestamp()
        });
        await addSystemLog("SAFE_CREATED", `Created safe: ${name.trim()}`, "safes");
      }
      setName(""); setBalance(""); setCurrency("EGP");
    } catch (err) {
      handleFirestoreError(err, editingId ? OperationType.UPDATE : OperationType.CREATE, "safes");
    } finally {
      setActionLoading(false);
    }
  };

  const handleEdit = (s: any) => {
    setEditingId(s.id);
    setName(s.name);
  };

  const handleDelete = async (id: string) => {
    if (!window.confirm(lang === 'ar' ? 'هل أنت متأكد من الحذف؟' : 'Are you sure?')) return;
    try {
      await deleteDoc(doc(db, "safes", id));
      await addSystemLog("SAFE_DELETED", `Deleted safe ID: ${id}`, "safes");
    } catch (err: any) {
      handleFirestoreError(err, OperationType.DELETE, "safes/" + id);
    }
  };

  return (
    <Card className="p-6 border-none shadow-[0_8px_30px_rgb(0,0,0,0.04)] rounded-[2rem]">
      <h3 className="text-xl font-black mb-6 flex items-center gap-3 text-rose-700">
        <div className="w-2 h-8 bg-rose-600 rounded-full"></div>
        {t.safes}
      </h3>
      <form onSubmit={handleAddOrUpdate} className="flex flex-col gap-4 mb-8 bg-slate-50/50 p-6 rounded-[2rem] border border-slate-100">
        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
          <div className="flex flex-col gap-1.5 md:col-span-2 lg:col-span-1">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">{t.safeName}</label>
            <input required value={name} onChange={e => setName(e.target.value)} placeholder={t.safeName} className="w-full p-3.5 border border-slate-200 rounded-2xl text-sm bg-white focus:ring-4 focus:ring-rose-100 focus:border-rose-500 outline-none transition-all font-bold"/>
          </div>
          {!editingId && (
            <>
              <div className="flex flex-col gap-1.5">
                <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">{t.balance}</label>
                <input value={balance} onChange={e => setBalance(e.target.value)} type="number" placeholder={t.balance} className="w-full p-3.5 border border-slate-200 rounded-2xl text-sm bg-white focus:ring-4 focus:ring-rose-100 focus:border-rose-500 outline-none transition-all font-bold"/>
              </div>
              <div className="flex flex-col gap-1.5">
                <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">{lang === 'ar' ? 'العملة' : 'Currency'}</label>
                <select value={currency} onChange={e => setCurrency(e.target.value)} className="w-full p-3.5 border border-slate-200 rounded-2xl text-sm bg-white focus:ring-4 focus:ring-rose-100 focus:border-rose-500 outline-none transition-all font-bold">
                  <option value="EGP">EGP</option>
                  <option value="USD">USD</option>
                  <option value="SAR">SAR</option>
                </select>
              </div>
            </>
          )}
        </div>
        <div className="flex gap-3">
          <button disabled={actionLoading} type="submit" className={`flex-1 ${editingId ? 'bg-amber-500 shadow-amber-100' : 'bg-rose-600 shadow-rose-100'} text-white px-6 py-4 rounded-2xl text-sm font-black shadow-xl hover:scale-[1.02] active:scale-95 transition-all disabled:opacity-50 flex items-center justify-center gap-2`}>
            {actionLoading ? <RefreshCw className="animate-spin" size={18}/> : (editingId ? <Edit size={18}/> : <Plus size={18}/>)}
            {!actionLoading && (editingId ? (lang === 'ar' ? 'تحديث الخزنة' : 'Update Safe') : (lang === 'ar' ? 'إضافة خزنة جديدة' : 'Add New Safe'))}
          </button>
          {editingId && (
            <button onClick={() => setEditingId(null)} type="button" className="px-6 py-4 bg-slate-200 text-slate-700 rounded-2xl text-sm font-black hover:bg-slate-300 transition-all active:scale-95">
              {lang === 'ar' ? 'إلغاء' : 'Cancel'}
            </button>
          )}
        </div>
      </form>
      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4 max-h-[500px] overflow-y-auto pr-2 scrollbar-hide">
        {safes.map(s => (
          <div key={s.id} className="group flex flex-col p-6 bg-white rounded-[2rem] border border-slate-100 hover:border-rose-100 transition-all hover:shadow-xl relative overflow-hidden">
             <div className="flex justify-between items-start mb-4">
                <div className="flex items-center gap-3">
                  <div className="w-12 h-12 rounded-2xl bg-rose-50 flex items-center justify-center text-rose-600 group-hover:bg-rose-600 group-hover:text-white transition-all duration-300 shadow-inner">
                    <Wallet size={24}/>
                  </div>
                  <div>
                    <p className="font-black text-lg text-slate-800 tracking-tight leading-none mb-1">{s.name}</p>
                    <p className="text-[10px] text-slate-400 font-bold uppercase tracking-widest">{lang === 'ar' ? 'خزنة مالية' : 'Financial Safe'}</p>
                  </div>
                </div>
                <div className="flex gap-1 opacity-100 lg:opacity-0 lg:group-hover:opacity-100 transition-opacity">
                  <button onClick={() => handleEdit(s)} className="min-w-[38px] min-h-[38px] p-2 text-slate-500 hover:text-rose-600 hover:bg-rose-50 rounded-xl transition-all flex items-center justify-center"><Edit size={16}/></button>
                  <button onClick={() => handleDelete(s.id)} className="min-w-[38px] min-h-[38px] p-2 text-slate-500 hover:text-red-500 hover:bg-red-50 rounded-xl transition-all flex items-center justify-center"><Trash2 size={16}/></button>
                </div>
             </div>
             <div className="mt-auto pt-4 border-t border-slate-50 flex justify-between items-end">
                <div>
                   <p className="text-[8px] font-black text-slate-400 uppercase tracking-[0.2em] mb-1">{lang === 'ar' ? 'الرصيد الحالي' : 'Current Balance'}</p>
                   <p className="text-2xl font-black text-slate-900 tracking-tight">{(s.balance || 0).toLocaleString()} <span className="text-xs font-normal text-slate-300">{s.currency || 'EGP'}</span></p>
                </div>
                <div className={`px-2.5 py-1 rounded-full text-[9px] font-black uppercase tracking-widest ${s.balance > 0 ? 'bg-emerald-50 text-emerald-600' : 'bg-slate-50 text-slate-400'}`}>
                   {s.balance > 0 ? (lang === 'ar' ? 'نشط' : 'Active') : (lang === 'ar' ? 'فارغ' : 'Empty')}
                </div>
             </div>
          </div>
        ))}
      </div>
    </Card>
  );
});

const CategoriesManager = memo(({ lang }: { lang: 'ar' | 'en' }) => {
  const t = translations[lang];
  const [categories, setCategories] = useState<any[]>([]);
  const [name, setName] = useState("");
  const [warehouseId, setWarehouseId] = useState("");
  const [warehouses, setWarehouses] = useState<any[]>([]);
  const [imageFile, setImageFile] = useState<File | null>(null);
  const [editingId, setEditingId] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);
  const [actionLoading, setActionLoading] = useState(false);
  const [statusFeedback, setStatusFeedback] = useState<{ type: 'success' | 'error'; text: string } | null>(null);

  const fetchCategories = () => {
    console.log("Listening to categories...");
    setLoading(true);
    const q = query(collection(db, "categories"), orderBy("name", "asc"));
    return onSnapshot(q, (snapshot) => {
      const data = snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() }));
      setCategories(data);
      setLoading(false);
    }, (error) => {
      handleFirestoreError(error, OperationType.LIST, "categories");
      setLoading(false);
    });
  };

  useEffect(() => { 
    const unsubscribe = fetchCategories(); 
    const unsubWh = onSnapshot(collection(db, "warehouses"), (snap) => setWarehouses(snap.docs.map(d => ({id: d.id, ...d.data()}))));
    return () => { unsubscribe(); unsubWh(); };
  }, []);

  const handleAddOrUpdate = async (e?: React.FormEvent) => {
    if (e) { e.preventDefault(); }
    const cleanName = name.trim().slice(0, 100);
    if (!cleanName) return;
    setActionLoading(true);
    setStatusFeedback(null);

    let finalImagePath = editingId ? categories.find(c => c.id === editingId)?.imagePath || "" : "";

    if (imageFile) {
      try {
        finalImagePath = await compressLogoFile(imageFile);
      } catch (imgErr: any) {
        const code = imgErr?.message;
        const msg =
          code === "INVALID_TYPE"
            ? (lang === 'ar' ? "يرجى اختيار ملف صورة صالح (PNG, JPG, WebP)" : "Please choose a valid image file (PNG, JPG, WebP)")
            : (lang === 'ar' ? "حجم الصورة كبير جداً، يرجى اختيار صورة أصغر من 5 ميجابايت" : "Image is too large, please choose a file under 5MB");
        setStatusFeedback({ type: 'error', text: msg });
        setActionLoading(false);
        return;
      }
    }

    try {
      const payload: Record<string, any> = {
        name: cleanName,
        warehouseId: warehouseId || "",
      };
      if (finalImagePath) {
        payload.imagePath = finalImagePath;
      }

      if (editingId) {
        await updateDoc(doc(db, "categories", editingId), {
          ...payload,
          updatedAt: serverTimestamp()
        });
        setEditingId(null);
      } else {
        await addDoc(collection(db, "categories"), {
          ...payload,
          createdAt: serverTimestamp()
        });
      }
      setName("");
      setWarehouseId("");
      setImageFile(null);
      setStatusFeedback({ type: 'success', text: lang === 'ar' ? "تم الحفظ بنجاح (محلياً وسحابياً)" : "Saved successfully (local-first)" });
    } catch (err: any) {
      handleFirestoreError(err, editingId ? OperationType.UPDATE : OperationType.CREATE, "categories");
    } finally {
      setActionLoading(false);
    }
  };

  const handleEdit = (c: any) => {
    setEditingId(c.id);
    setName(c.name);
    setWarehouseId(c.warehouseId || "");
    setStatusFeedback(null);
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const handleDelete = async (id: string) => {
    if (!window.confirm(lang === 'ar' ? 'هل أنت متأكد من الحذف؟' : 'Are you sure?')) return;
    try {
      await deleteDoc(doc(db, "categories", id));
      setStatusFeedback({ type: 'success', text: lang === 'ar' ? "تم الحذف بنجاح" : "Deleted successfully" });
    } catch (err: any) {
      handleFirestoreError(err, OperationType.DELETE, "categories/" + id);
    }
  };

  const handleCancel = () => {
    setEditingId(null);
    setName("");
    setWarehouseId("");
    setImageFile(null);
    setStatusFeedback(null);
  };

  return (
    <Card className="p-6 border-none shadow-[0_8px_30px_rgb(0,0,0,0.04)] rounded-[2rem]">
      <h3 className="text-xl font-black mb-6 flex items-center gap-3 text-violet-700">
        <div className="w-2 h-8 bg-violet-600 rounded-full"></div>
        {t.categories}
      </h3>
      {statusFeedback && (
        <div className={`mb-5 px-4 py-3 rounded-2xl border text-xs font-black flex items-center justify-between gap-2 ${statusFeedback.type === 'success' ? 'bg-emerald-50 border-emerald-200 text-emerald-800' : 'bg-rose-50 border-rose-200 text-rose-800'}`}>
          <span>{statusFeedback.text}</span>
          <button type="button" onClick={() => setStatusFeedback(null)} className="px-2 py-0.5 rounded-lg hover:bg-black/5">✕</button>
        </div>
      )}
      <form onSubmit={handleAddOrUpdate} className="flex flex-col gap-4 mb-8 bg-slate-50/50 p-6 rounded-[2rem] border border-slate-100">
        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
          <div className="flex flex-col gap-1.5">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">{lang === 'ar' ? 'اسم القسم' : 'Category Name'}</label>
            <input required value={name} onChange={e => setName(e.target.value)} placeholder={t.categoryName} className="w-full p-3.5 border border-slate-200 rounded-2xl text-sm bg-white focus:ring-4 focus:ring-violet-100 focus:border-violet-500 outline-none transition-all font-bold"/>
          </div>
          <div className="flex flex-col gap-1.5">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">{lang === 'ar' ? 'المخزن' : 'Warehouse'}</label>
            <select value={warehouseId} onChange={e => setWarehouseId(e.target.value)} className="w-full p-3.5 border border-slate-200 rounded-2xl text-sm bg-white focus:ring-4 focus:ring-violet-100 focus:border-violet-500 outline-none transition-all font-bold">
               <option value="">{lang === 'ar' ? 'اختر مخزن (اختياري)' : 'Select Warehouse (Optional)'}</option>
               {warehouses.map(w => <option key={w.id} value={w.id}>{w.name}</option>)}
            </select>
          </div>
          <div className="flex flex-col gap-1.5">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">{lang === 'ar' ? 'صورة توضيحية' : 'Image'}</label>
            <label className="flex items-center justify-center p-3 border-2 border-dashed border-slate-200 rounded-2xl cursor-pointer hover:border-violet-400 hover:bg-violet-50 transition-all bg-white grow shadow-sm">
               {imageFile ? (
                 <div className="flex items-center gap-2">
                   <div className="w-6 h-6 rounded-full bg-emerald-500 text-white flex items-center justify-center shadow-lg shadow-emerald-100"><Check size={14}/></div>
                   <span className="text-xs font-black text-slate-600 truncate max-w-[120px]">{imageFile.name}</span>
                 </div>
               ) : (
                 <div className="flex items-center gap-2 text-slate-400">
                   <ImageIcon size={20}/>
                   <span className="text-xs font-black">{lang === 'ar' ? 'تحميل صورة' : 'Upload Image'}</span>
                 </div>
               )}
               <input 
                 type="file" 
                 accept="image/*" 
                 className="hidden" 
                 onChange={e => e.target.files?.[0] && setImageFile(e.target.files[0])}
               />
            </label>
          </div>
        </div>
        <div className="flex gap-3 pt-2">
          <button disabled={actionLoading} type="submit" className={`flex-1 ${editingId ? 'bg-amber-500 shadow-amber-100' : 'bg-violet-600 shadow-violet-100'} text-white px-6 py-4 rounded-2xl text-sm font-black shadow-xl hover:scale-[1.02] active:scale-95 transition-all disabled:opacity-50 flex items-center justify-center gap-2`}>
            {actionLoading ? <RefreshCw className="animate-spin" size={18}/> : (editingId ? (lang === 'ar' ? 'تحديث القسم' : 'Update') : <Plus size={18}/>)}
            {!actionLoading && (editingId ? (lang === 'ar' ? 'حفظ التعديلات' : 'Save Changes') : t.addCategory)}
          </button>
          {editingId && (
            <button onClick={handleCancel} type="button" className="px-6 py-4 bg-slate-200 text-slate-700 rounded-2xl text-sm font-black hover:bg-slate-300 transition-all active:scale-95">
              {lang === 'ar' ? 'إلغاء' : 'Cancel'}
            </button>
          )}
        </div>
      </form>
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-4 max-h-[600px] overflow-y-auto pr-2 scrollbar-hide">
        {categories.map(c => (
          <div key={c.id} className="flex flex-col bg-white rounded-[2rem] border border-slate-100 hover:border-violet-100 shadow-sm transition-all hover:shadow-xl hover:-translate-y-1 group overflow-hidden">
            <div className="h-32 bg-slate-100 relative">
               {c.imagePath ? (
                 <img src={getLogoSrc(c.imagePath)} className="w-full h-full object-cover" alt="" onError={(e) => { (e.currentTarget as HTMLImageElement).style.display = 'none'; }}/>
               ) : (
                 <div className="w-full h-full bg-gradient-to-br from-violet-50 to-indigo-50 flex items-center justify-center text-violet-200">
                    <Layers size={48} />
                 </div>
               )}
               <div className="absolute top-3 right-3 flex gap-1 opacity-100 lg:opacity-0 lg:group-hover:opacity-100 transition-opacity">
                 <button 
                   onClick={() => handleEdit(c)} 
                   className="min-w-[38px] min-h-[38px] p-2 bg-white/95 backdrop-blur-sm text-violet-600 hover:bg-violet-600 hover:text-white rounded-xl shadow-lg transition-all flex items-center justify-center"
                 >
                   <Edit size={16}/>
                 </button>
                 <button 
                   onClick={() => handleDelete(c.id)} 
                   className="min-w-[38px] min-h-[38px] p-2 bg-white/95 backdrop-blur-sm text-rose-500 hover:bg-rose-500 hover:text-white rounded-xl shadow-lg transition-all flex items-center justify-center"
                 >
                   <Trash2 size={16}/>
                 </button>
               </div>
            </div>
            <div className="p-5 flex flex-col items-center">
              <span className="text-sm font-black text-slate-800 text-center mb-1">{c.name}</span>
              <span className="text-[10px] font-bold text-slate-400 uppercase tracking-widest">{warehouses.find(w => w.id === c.warehouseId)?.name || (lang === 'ar' ? 'عام' : 'General')}</span>
            </div>
          </div>
        ))}
      </div>
      {categories.length === 0 && (
        <div className="text-center py-12 bg-slate-50 rounded-xl border-2 border-dashed border-slate-200">
          <Layers className="mx-auto text-slate-300 mb-2 opacity-20" size={48}/>
          <p className="text-xs text-slate-400 font-bold uppercase tracking-widest">{lang === 'ar' ? 'لا توجد أقسام مضافة' : 'No categories found'}</p>
        </div>
      )}
    </Card>
  );
});

const ProductsManager = memo(({ lang, onManageTab }: { lang: 'ar' | 'en', onManageTab?: (tab: 'warehouses' | 'categories') => void }) => {
  const t = translations[lang];
  const [products, setProducts] = useState<any[]>([]);
  const [categories, setCategories] = useState<any[]>([]);
  const [warehouses, setWarehouses] = useState<any[]>([]);
  const [showAdd, setShowAdd] = useState(false);
  const [loading, setLoading] = useState(false);
  
  // Form state
  const [name, setName] = useState("");
  const [purchasePrice, setPurchasePrice] = useState("");
  const [sellingPrice, setSellingPrice] = useState("");
  const [quantity, setQuantity] = useState("");
  const [color, setColor] = useState("");
  const [size, setSize] = useState("");
  const [barcode, setBarcode] = useState("");
  const [offerPrice, setOfferPrice] = useState("");
  const [offerExpiry, setOfferExpiry] = useState("");
  const [description, setDescription] = useState("");
  const [catId, setCatId] = useState("");
  const [whId, setWhId] = useState("");
  const [imageFile, setImageFile] = useState<File | null>(null);
  const [editingId, setEditingId] = useState<string | null>(null);
  const [searchTerm, setSearchTerm] = useState("");
  const [filterCatId, setFilterCatId] = useState("all");
  const [filterWhId, setFilterWhId] = useState("all");
  const [quickEditId, setQuickEditId] = useState<string | null>(null);
  const [isBulkEditing, setIsBulkEditing] = useState(false);
  const [bulkChanges, setBulkChanges] = useState<Record<string, any>>({});
  
  // Quick edit form state
  const [qeQuantity, setQeQuantity] = useState("");
  const [qeSellingPrice, setQeSellingPrice] = useState("");
  const [qePurchasePrice, setQePurchasePrice] = useState("");
  
  // Quick add states
  const [newCatName, setNewCatName] = useState("");
  const [newWhName, setNewWhName] = useState("");

  const handleBulkSave = async () => {
    const changedIds = Object.keys(bulkChanges);
    if (changedIds.length === 0) {
      setIsBulkEditing(false);
      return;
    }

    setLoading(true);
    try {
      const batch = writeBatch(db);
      changedIds.forEach(id => {
        const docRef = doc(db, "products", id);
        batch.update(docRef, {
          ...bulkChanges[id],
          updatedAt: serverTimestamp()
        });
      });
      await batch.commit();
      setIsBulkEditing(false);
      setBulkChanges({});
      alert(lang === 'ar' ? "تم حفظ جميع التعديلات بنجاح" : "All changes saved successfully");
    } catch (err: any) {
      handleFirestoreError(err, OperationType.UPDATE, "products/bulk");
    } finally {
      setLoading(false);
    }
  };

  const handleBulkChange = (id: string, field: string, value: string) => {
    const numVal = field === 'quantity' ? parseInt(value) : parseFloat(value);
    setBulkChanges(prev => ({
      ...prev,
      [id]: {
        ...(prev[id] || {}),
        [field]: isNaN(numVal) ? 0 : numVal
      }
    }));
  };
  const [showCatInput, setShowCatInput] = useState(false);
  const [showWhInput, setShowWhInput] = useState(false);
  const [quickAddLoading, setQuickAddLoading] = useState(false);
  const [importing, setImporting] = useState(false);

  const handleImportCSV = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setImporting(true);

    const reader = new FileReader();
    reader.onload = async (evt) => {
      try {
        const bstr = evt.target?.result;
        const wb = XLSX.read(bstr, { type: 'binary' });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        const items = XLSX.utils.sheet_to_json(ws);
        
        let count = 0;
        for (const item of items as any[]) {
          try {
            console.log("Importing item:", item);
            const nameVal = item.name || item['Name'] || item['الاسم'] || item['اسم الصنف'] || item['Product Name'];
            if (!nameVal) continue;

            const getVal = (keys: string[]) => {
              for (const key of keys) {
                if (item[key] !== undefined) return item[key];
                // Try trimmed keys
                const trimmedKey = Object.keys(item).find(k => k.trim() === key.trim());
                if (trimmedKey) return item[trimmedKey];
              }
              return undefined;
            };

            const data = {
                name: nameVal,
                purchasePrice: parseFloat(getVal(['purchasePrice', 'Purchase Price', 'سعر الشراء'])) || 0,
                sellingPrice: parseFloat(getVal(['sellingPrice', 'Selling Price', 'سعر البيع'])) || 0,
                quantity: parseInt(getVal(['quantity', 'Quantity', 'الكمية', 'المخزون'])) || 0,
                categoryName: getVal(['category', 'Category', 'القسم']) || "",
                warehouseName: getVal(['warehouse', 'Warehouse', 'المخزن']) || "",
                createdAt: serverTimestamp(),
                updatedAt: serverTimestamp(),
                code: item.code || item['Code'] || ("PRD-" + Math.random().toString(36).substring(2, 8).toUpperCase()),
                serialNo: item.serialNo || item['Serial'] || ("SN-" + Date.now().toString().substring(6)),
                imagePath: ""
            };
            await addDoc(collection(db, "products"), data);
            count++;
          } catch (err) {
            console.error("Failed to import item", item, err);
          }
        }
        setImporting(false);
        alert(lang === 'ar' ? `تم استيراد ${count} أصناف بنجاح` : `Imported ${count} items successfully`);
      } catch (err) {
        console.error("Reader error", err);
        setImporting(false);
        alert(lang === 'ar' ? "فشل قراءة الملف" : "Failed to read file");
      }
    };
    reader.onerror = () => {
      setImporting(false);
      alert(lang === 'ar' ? "فشل قراءة الملف" : "Failed to read file");
    };
    reader.readAsBinaryString(file);
  };

  const fetchAll = () => {
    setLoading(true);
    const unsubP = onSnapshot(query(collection(db, "products"), orderBy("createdAt", "desc")), (snapshot) => {
      setProducts(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
      setLoading(false);
    });
    const unsubC = onSnapshot(query(collection(db, "categories"), orderBy("name", "asc")), (snapshot) => {
      setCategories(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });
    const unsubW = onSnapshot(query(collection(db, "warehouses"), orderBy("name", "asc")), (snapshot) => {
      setWarehouses(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });

    return () => { unsubP(); unsubC(); unsubW(); };
  };

  useEffect(() => { 
    return fetchAll(); 
  }, []);

  const handleAddOrUpdate = async (e: React.FormEvent) => {
    e.preventDefault();
    setQuickAddLoading(true);
    try {
      const category = categories.find(c => c.id === catId);
      const warehouse = warehouses.find(w => w.id === whId);

      let finalImagePath = editingId ? products.find(p => p.id === editingId)?.imagePath || "" : "";
      
      if (imageFile) {
        try {
          finalImagePath = await compressLogoFile(imageFile);
        } catch {
          setQuickAddLoading(false);
          return;
        }
      }

      const data = {
        name,
        purchasePrice: parseFloat(purchasePrice) || 0,
        sellingPrice: parseFloat(sellingPrice) || 0,
        quantity: parseInt(quantity) || 0,
        barcode: barcode,
        color,
        size,
        description,
        categoryId: catId,
        categoryName: category?.name || "",
        warehouseId: whId,
        warehouseName: warehouse?.name || "",
        imagePath: finalImagePath,
        offerPrice: parseFloat(offerPrice) || null,
        offerExpiry: offerExpiry || null,
        updatedAt: serverTimestamp()
      };

      if (editingId) {
        await updateDoc(doc(db, "products", editingId), data);
        setEditingId(null);
      } else {
        const code = "PRD-" + Math.random().toString(36).substring(2, 8).toUpperCase();
        const serial_no = "SN-" + Date.now().toString().substring(6);
        await addDoc(collection(db, "products"), {
          ...data,
          code,
          serialNo: serial_no,
          createdAt: serverTimestamp()
        });
      }

      setShowAdd(false);
      setName(""); setPurchasePrice(""); setSellingPrice(""); setQuantity("");
      setColor(""); setSize(""); setDescription(""); setCatId(""); setWhId("");
      setOfferPrice(""); setOfferExpiry("");
      setImageFile(null);
      alert(lang === 'ar' ? "تم الحفظ بنجاح" : "Saved successfully");
    } catch (err: any) { 
      handleFirestoreError(err, editingId ? OperationType.UPDATE : OperationType.CREATE, "products");
    } finally {
      setQuickAddLoading(false);
    }
  };

  const handleDelete = async (id: string) => {
    if (!window.confirm(lang === 'ar' ? 'هل أنت متأكد من حذف هذا الصنف؟' : 'Are you sure you want to delete this item?')) return;
    try {
      await deleteDoc(doc(db, "products", id));
      alert(lang === 'ar' ? "تم الحذف بنجاح" : "Deleted successfully");
    } catch (err: any) {
      handleFirestoreError(err, OperationType.DELETE, "products/" + id);
    }
  };

  const handleEdit = (p: any) => {
    setEditingId(p.id);
    setName(p.name);
    setPurchasePrice(p.purchasePrice.toString());
    setSellingPrice(p.sellingPrice.toString());
    setQuantity(p.quantity.toString());
    setColor(p.color || "");
    setSize(p.size || "");
    setBarcode(p.barcode || "");
    setOfferPrice(p.offerPrice?.toString() || "");
    setOfferExpiry(p.offerExpiry || "");
    setDescription(p.description || "");
    setCatId(p.categoryId || "");
    setWhId(p.warehouseId || "");
    setShowAdd(true);
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const handleQuickSave = async (id: string) => {
    setLoading(true);
    try {
      await updateDoc(doc(db, "products", id), {
        quantity: parseInt(qeQuantity) || 0,
        sellingPrice: parseFloat(qeSellingPrice) || 0,
        purchasePrice: parseFloat(qePurchasePrice) || 0,
        updatedAt: serverTimestamp()
      });
      setQuickEditId(null);
    } catch (err: any) {
      handleFirestoreError(err, OperationType.UPDATE, "products/" + id);
    } finally {
      setLoading(false);
    }
  };

  const filteredProducts = products.filter(p => {
    const matchesSearch = p.name?.toLowerCase().includes(searchTerm.toLowerCase()) || 
                          p.code?.toLowerCase().includes(searchTerm.toLowerCase()) ||
                          p.barcode?.toLowerCase().includes(searchTerm.toLowerCase());
    const matchesCat = filterCatId === "all" || p.categoryId === filterCatId;
    const matchesWh = filterWhId === "all" || p.warehouseId === filterWhId;
    return matchesSearch && matchesCat && matchesWh;
  });

  const exportToCSV = () => {
    if (products.length === 0) return;
    const headers = ["Code", "Serial", "Barcode", "Name", "Purchase Price", "Selling Price", "Quantity", "Color", "Size", "Category", "Warehouse"];
    const rows = products.map(p => [
      p.code, p.serialNo, p.barcode, p.name, p.purchasePrice, p.sellingPrice, p.quantity, p.color, p.size, p.categoryName, p.warehouseName
    ]);
    const csvContent = [headers, ...rows].map(e => e.join(",")).join("\n");
    const blob = new Blob(["\ufeff" + csvContent], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.setAttribute("href", url);
    link.setAttribute("download", "products.csv");
    link.style.visibility = 'hidden';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };



  return (
    <div className="space-y-4">
      <div className="flex flex-col md:flex-row justify-between items-center bg-white p-4 rounded-xl shadow-sm border gap-4">
        <h2 className="font-black text-indigo-900 flex items-center gap-2">
          <Package size={22}/> {t.inventory}
        </h2>
        <div className="flex flex-wrap gap-2 w-full md:w-auto">
          <button 
            onClick={() => { setShowAdd(!showAdd); setEditingId(null); }} 
            className="flex-1 sm:flex-none min-h-[40px] bg-indigo-600 text-white px-4 py-2 rounded-lg text-sm font-black flex items-center justify-center gap-2 hover:bg-indigo-700 transition-all shadow-md active:scale-95 whitespace-nowrap"
          >
            <PlusCircle size={18}/> {showAdd ? (lang === 'ar' ? 'إغلاق' : 'Close') : t.addItems}
          </button>
          
          <button onClick={exportToCSV} className="flex-1 sm:flex-none min-h-[40px] bg-white text-slate-700 px-4 py-2 rounded-lg text-sm font-bold flex items-center justify-center gap-2 hover:bg-slate-50 border-2 border-slate-100 transition-all shadow-sm whitespace-nowrap">
            <Download size={18}/> {t.exportExcel}
          </button>

          <div className="relative flex-1 sm:flex-none">
            <input 
              type="file" 
              accept=".csv, application/vnd.openxmlformats-officedocument.spreadsheetml.sheet, application/vnd.ms-excel" 
              onChange={handleImportCSV} 
              disabled={importing}
              className="absolute inset-0 opacity-0 cursor-pointer w-full h-full z-10"
            />
            <button 
              disabled={importing}
              className="w-full min-h-[40px] bg-white text-slate-700 px-4 py-2 rounded-lg text-sm font-bold flex items-center justify-center gap-2 hover:bg-slate-50 border-2 border-slate-100 transition-all shadow-sm disabled:opacity-50 whitespace-nowrap"
            >
              {importing ? (
                <div className="w-4 h-4 border-2 border-indigo-600 border-t-transparent rounded-full animate-spin"></div>
              ) : (
                <UploadIcon size={18}/>
              )}
              {t.importExcel}
            </button>
          </div>
        </div>
      </div>

      {showAdd && (
        <Card className="p-6 border-2 border-indigo-100 animate-in fade-in slide-in-from-top-4 duration-300">
          <form onSubmit={handleAddOrUpdate} className="grid grid-cols-1 md:grid-cols-3 gap-6">
            <div className="md:col-span-2 grid grid-cols-1 sm:grid-cols-2 gap-4">
              <div className="space-y-1">
                <label className="text-xs font-bold text-slate-500 uppercase">{t.itemName}</label>
                <input required value={name} onChange={e => setName(e.target.value)} className="w-full p-2.5 border rounded-lg focus:ring-2 focus:ring-indigo-500 bg-slate-50"/>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-bold text-slate-500 uppercase">{t.quantity}</label>
                <input required type="number" value={quantity} onChange={e => setQuantity(e.target.value)} className="w-full p-2.5 border rounded-lg focus:ring-2 focus:ring-indigo-500 bg-slate-50"/>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-bold text-slate-500 uppercase">{t.purchasePrice}</label>
                <input required type="number" step="0.01" value={purchasePrice} onChange={e => setPurchasePrice(e.target.value)} className="w-full p-2.5 border rounded-lg focus:ring-2 focus:ring-indigo-500 bg-slate-50"/>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-bold text-slate-500 uppercase">{t.sellingPrice}</label>
                <input required type="number" step="0.01" value={sellingPrice} onChange={e => setSellingPrice(e.target.value)} className="w-full p-2.5 border rounded-lg focus:ring-2 focus:ring-indigo-500 bg-slate-50"/>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-bold text-slate-500 uppercase">{t.barcode}</label>
                <input value={barcode} onChange={e => setBarcode(e.target.value)} className="w-full p-2.5 border rounded-lg focus:ring-2 focus:ring-indigo-500 bg-slate-50"/>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-bold text-slate-500 uppercase">{t.offerPrice}</label>
                <input type="number" step="0.01" value={offerPrice} onChange={e => setOfferPrice(e.target.value)} className="w-full p-2.5 border rounded-lg border-indigo-200 focus:ring-2 focus:ring-indigo-500 bg-white"/>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-bold text-slate-500 uppercase">{t.offerExpiry}</label>
                <input type="date" value={offerExpiry} onChange={e => setOfferExpiry(e.target.value)} className="w-full p-2.5 border rounded-lg border-indigo-200 focus:ring-2 focus:ring-indigo-500 bg-white"/>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-bold text-slate-500 uppercase">{t.color}</label>
                <input value={color} onChange={e => setColor(e.target.value)} className="w-full p-2.5 border rounded-lg focus:ring-2 focus:ring-indigo-500 bg-slate-50"/>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-bold text-slate-500 uppercase">{t.size}</label>
                <input value={size} onChange={e => setSize(e.target.value)} className="w-full p-2.5 border rounded-lg focus:ring-2 focus:ring-indigo-500 bg-slate-50"/>
              </div>
              <div className="space-y-1">
                <div className="flex justify-between items-center">
                  <label className="text-xs font-bold text-slate-500 uppercase">{t.selectCategory}</label>
                  <button type="button" onClick={() => onManageTab?.('categories')} className="text-[10px] text-indigo-500 font-bold hover:underline">
                    {lang === 'ar' ? 'إدارة الأقسام' : 'Manage Categories'}
                  </button>
                </div>
                <div className="flex flex-col gap-1">
                  <div className="flex gap-1">
                    <select id="select-category" value={catId} onChange={e => setCatId(e.target.value)} className="flex-1 p-2.5 border rounded-lg focus:ring-2 focus:ring-indigo-500 bg-slate-50">
                      <option value="">---</option>
                      {categories.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
                    </select>
                    <button 
                      id="btn-quick-add-cat"
                      type="button"
                      onClick={() => {
                        setShowCatInput(!showCatInput);
                        if (!showCatInput) {
                          setTimeout(() => document.getElementById('input-new-cat')?.focus(), 100);
                        }
                      }}
                      className={`p-2.5 rounded-lg border transition-all ${showCatInput ? 'bg-red-100 text-red-600 border-red-200' : 'bg-purple-100 text-purple-600 border-purple-200 hover:bg-purple-200 hover:scale-105'}`}
                      title={lang === 'ar' ? "إضافة قسم سريع" : "Quick Add Category"}
                    >
                      <PlusCircle size={20}/>
                    </button>
                  </div>
                  {showCatInput && (
                    <div className="flex gap-1 animate-in slide-in-from-top-1 duration-200 bg-purple-50 p-1.5 rounded-lg border border-purple-100">
                      <input 
                        id="input-new-cat"
                        value={newCatName} 
                        onChange={e => setNewCatName(e.target.value)} 
                        autoFocus
                        onKeyDown={(e) => {
                          if (e.key === 'Enter') {
                            e.preventDefault();
                            e.stopPropagation();
                            document.getElementById('btn-save-new-cat')?.click();
                          }
                        }}
                        placeholder={t.categoryName}
                        className="flex-1 p-2 border rounded text-xs bg-white"
                      />
                      <button 
                        id="btn-save-new-cat"
                        type="button"
                        disabled={quickAddLoading}
                        onClick={async (e) => {
                          e.preventDefault();
                          e.stopPropagation();
                          const trimmed = newCatName.trim().slice(0, 100);
                          if (!trimmed) return;
                            setQuickAddLoading(true);
                            try {
                              const docRef = await addDoc(collection(db, "categories"), { 
                                name: trimmed,
                                createdAt: serverTimestamp()
                              });
                              setNewCatName("");
                              setShowCatInput(false);
                              setCatId(docRef.id);
                              alert(lang === 'ar' ? "تمت إضافة القسم بنجاح" : "Category added successfully");
                            } catch (err: any) {
                              handleFirestoreError(err, OperationType.CREATE, "categories");
                            } finally {
                              setQuickAddLoading(false);
                            }
                        }}
                        className="bg-purple-600 text-white px-4 py-1 rounded text-[10px] font-bold hover:bg-purple-700 transition-colors disabled:opacity-50"
                      >
                        {quickAddLoading ? '...' : (lang === 'ar' ? 'حفظ' : 'Save')}
                      </button>
                    </div>
                  )}
                </div>
              </div>
              <div className="space-y-1">
                <div className="flex justify-between items-center">
                  <label className="text-xs font-bold text-slate-500 uppercase">{t.selectWarehouse}</label>
                  <button type="button" onClick={() => { onManageTab?.('warehouses'); window.scrollTo({top:0, behavior:'smooth'}); }} className="text-[10px] text-indigo-500 font-bold hover:underline">
                    {lang === 'ar' ? 'إدارة المخازن' : 'Manage Warehouses'}
                  </button>
                </div>
                <div className="flex flex-col gap-1">
                  <div className="flex gap-1">
                    <select id="select-warehouse" value={whId} onChange={e => setWhId(e.target.value)} className="flex-1 p-2.5 border rounded-lg focus:ring-2 focus:ring-indigo-500 bg-slate-50">
                      <option value="">---</option>
                      {warehouses.map(w => <option key={w.id} value={w.id}>{w.name}</option>)}
                    </select>
                    <button 
                      id="btn-quick-add-wh"
                      type="button"
                      onClick={() => {
                        setShowWhInput(!showWhInput);
                        if (!showWhInput) {
                          setTimeout(() => document.getElementById('input-new-wh')?.focus(), 100);
                        }
                      }}
                      className={`p-2.5 rounded-lg border transition-all ${showWhInput ? 'bg-red-100 text-red-600 border-red-200' : 'bg-indigo-100 text-indigo-600 border-indigo-200 hover:bg-indigo-200 hover:scale-105'}`}
                      title={lang === 'ar' ? "إضافة مخزن سريع" : "Quick Add Warehouse"}
                    >
                      <PlusCircle size={20}/>
                    </button>
                  </div>
                  {showWhInput && (
                    <div className="flex gap-1 animate-in slide-in-from-top-1 duration-200 bg-indigo-50 p-1.5 rounded-lg border border-indigo-100">
                      <input 
                        id="input-new-wh"
                        value={newWhName} 
                        onChange={e => setNewWhName(e.target.value)} 
                        autoFocus
                        onKeyDown={(e) => {
                          if (e.key === 'Enter') {
                            e.preventDefault();
                            e.stopPropagation();
                            document.getElementById('btn-save-new-wh')?.click();
                          }
                        }}
                        placeholder={t.warehouseName}
                        className="flex-1 p-2 border rounded text-xs bg-white"
                      />
                      <button 
                        id="btn-save-new-wh"
                        type="button"
                        disabled={quickAddLoading}
                        onClick={async (e) => {
                          e.preventDefault();
                          e.stopPropagation();
                          const trimmed = newWhName.trim();
                          if (!trimmed) return;
                            setQuickAddLoading(true);
                            try {
                              const docRef = await addDoc(collection(db, "warehouses"), { 
                                name: trimmed, 
                                location: "",
                                createdAt: serverTimestamp()
                              });
                              setNewWhName("");
                              setShowWhInput(false);
                              setWhId(docRef.id);
                              alert(lang === 'ar' ? "تمت إضافة المخزن بنجاح" : "Warehouse added successfully");
                            } catch (err: any) {
                              handleFirestoreError(err, OperationType.CREATE, "warehouses");
                            } finally {
                              setQuickAddLoading(false);
                            }
                        }}
                        className="bg-indigo-600 text-white px-4 py-1 rounded text-[10px] font-bold hover:bg-indigo-700 transition-colors disabled:opacity-50"
                      >
                        {quickAddLoading ? '...' : (lang === 'ar' ? 'حفظ' : 'Save')}
                      </button>
                    </div>
                  )}
                </div>
              </div>
              <div className="sm:col-span-2 space-y-1">
                <label className="text-xs font-bold text-slate-500 uppercase">{t.description}</label>
                <textarea value={description} onChange={e => setDescription(e.target.value)} className="w-full p-2.5 border rounded-lg focus:ring-2 focus:ring-indigo-500 bg-slate-50 h-20"/>
              </div>
            </div>
            <div className="space-y-4">
              <div className="space-y-1">
                <label className="text-xs font-bold text-slate-500 uppercase">{t.uploadImage}</label>
                <div className="border-2 border-dashed rounded-xl p-4 flex flex-col items-center justify-center bg-slate-50 h-48 cursor-pointer hover:border-indigo-300 transition-colors relative overflow-hidden group">
                  <input type="file" accept="image/*" onChange={e => setImageFile(e.target.files?.[0] || null)} className="absolute inset-0 opacity-0 cursor-pointer z-10"/>
                  {imageFile ? (
                    <img src={URL.createObjectURL(imageFile)} alt="Preview" className="absolute inset-0 w-full h-full object-contain p-2"/>
                  ) : (
                    <>
                      <ImageIcon size={40} className="text-slate-300 group-hover:text-indigo-400 transition-colors"/>
                      <span className="text-[10px] text-slate-400 mt-2 font-bold">{lang === 'ar' ? 'اضغط لرفع صورة' : 'Click to Upload'}</span>
                    </>
                  )}
                </div>
              </div>
              <div className="pt-4">
                <button type="submit" className={`w-full ${editingId ? 'bg-amber-600' : 'bg-indigo-600'} text-white font-black py-4 rounded-xl shadow-lg hover:opacity-90 transition-all hover:translate-y-[-2px] active:translate-y-0`}>
                  {editingId ? (lang === 'ar' ? 'تعديل الصنف' : 'Update Item') : t.addItems}
                </button>
                <button type="button" onClick={() => { setShowAdd(false); setEditingId(null); }} className="w-full mt-2 text-slate-500 text-xs font-bold hover:underline">
                  {lang === 'ar' ? 'إلغاء' : 'Cancel'}
                </button>
              </div>
            </div>
          </form>
        </Card>
      )}

      <div className="flex flex-col md:flex-row gap-4 bg-white p-4 rounded-xl shadow-sm border items-center">
        <div className="flex-1 relative group w-full">
          <Search className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400 group-focus-within:text-indigo-500 transition-colors" size={18}/>
          <input 
            value={searchTerm}
            onChange={e => setSearchTerm(e.target.value)}
            className="w-full pl-10 pr-4 py-2.5 bg-slate-50 border rounded-lg text-sm focus:ring-2 focus:ring-indigo-500 outline-none transition-all"
            placeholder={lang === 'ar' ? 'البحث بالاسم، الكود، أو الباركود...' : 'Search by name, code, or barcode...'}
          />
        </div>
        <div className="flex flex-wrap gap-2 w-full md:w-auto">
          <select 
            value={filterCatId}
            onChange={e => setFilterCatId(e.target.value)}
            className="flex-1 min-w-[140px] md:w-40 p-2.5 bg-slate-50 border rounded-lg text-sm focus:ring-2 focus:ring-indigo-500 outline-none"
          >
            <option value="all">{lang === 'ar' ? 'جميع الأقسام' : 'All Categories'}</option>
            {categories.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
          </select>
          <select 
            value={filterWhId}
            onChange={e => setFilterWhId(e.target.value)}
            className="flex-1 min-w-[140px] md:w-40 p-2.5 bg-slate-50 border rounded-lg text-sm focus:ring-2 focus:ring-indigo-500 outline-none"
          >
            <option value="all">{lang === 'ar' ? 'جميع المخازن' : 'All Warehouses'}</option>
            {warehouses.map(w => <option key={w.id} value={w.id}>{w.name}</option>)}
          </select>
        </div>
        <div className="flex flex-wrap gap-2 w-full md:w-auto">
          {!isBulkEditing ? (
            <button 
              onClick={() => {
                setIsBulkEditing(true);
                setBulkChanges({});
              }}
              className="flex-1 md:flex-none flex items-center justify-center gap-2 px-4 py-2.5 bg-amber-50 text-amber-600 border border-amber-200 rounded-lg text-xs font-black hover:bg-amber-100 transition-all uppercase tracking-tight"
            >
              <Zap size={16}/>
              {lang === 'ar' ? 'تعديل شامل' : 'Bulk Edit'}
            </button>
          ) : (
            <>
              <button 
                onClick={handleBulkSave}
                className="flex-1 md:flex-none flex items-center justify-center gap-2 px-6 py-2.5 bg-emerald-600 text-white rounded-lg text-xs font-black shadow-lg shadow-emerald-100 hover:bg-emerald-700 transition-all"
              >
                <Check size={16}/>
                {lang === 'ar' ? 'حفظ الكل' : 'Save All'}
              </button>
              <button 
                onClick={() => {
                  setIsBulkEditing(false);
                  setBulkChanges({});
                }}
                className="flex-1 md:flex-none flex items-center justify-center gap-2 px-4 py-2.5 bg-slate-100 text-slate-500 rounded-lg text-xs font-bold hover:bg-slate-200 transition-all"
              >
                <X size={16}/>
                {lang === 'ar' ? 'إلغاء' : 'Cancel'}
              </button>
            </>
          )}
        </div>
      </div>

      <div className="overflow-x-auto bg-white rounded-xl shadow-sm border mt-4">
        <table className="w-full text-sm text-left rtl:text-right">
          <thead className="bg-slate-50 text-slate-500 uppercase text-[10px] font-bold">
            <tr>
              <th className="px-4 py-4">{t.itemName}</th>
              <th className="px-4 py-4">{lang === 'ar' ? 'القسم' : 'Category'}</th>
              <th className="px-4 py-4">{lang === 'ar' ? 'المخزن' : 'Warehouse'}</th>
              <th className="px-4 py-4">{t.purchasePrice}</th>
              <th className="px-4 py-4">{t.sellingPrice}</th>
              <th className="px-4 py-4">{t.offers}</th>
              <th className="px-4 py-4">{t.quantity}</th>
              <th className="px-4 py-4 text-center">{t.actions}</th>
            </tr>
          </thead>
          <tbody className="divide-y">
            {filteredProducts.map(p => {
              const isQuickEditing = quickEditId === p.id;
              const isBulkRow = isBulkEditing;
              
              const currentValues = {
                purchasePrice: (isBulkRow ? bulkChanges[p.id]?.purchasePrice ?? p.purchasePrice : p.purchasePrice) || 0,
                sellingPrice: (isBulkRow ? bulkChanges[p.id]?.sellingPrice ?? p.sellingPrice : p.sellingPrice) || 0,
                quantity: (isBulkRow ? bulkChanges[p.id]?.quantity ?? p.quantity : p.quantity) || 0,
              };

              return (
                <tr key={p.id} className={`${isQuickEditing || isBulkRow ? 'bg-amber-50/50' : 'hover:bg-slate-50'} transition-all`}>
                  <td className="px-4 py-4">
                    <div className="flex items-center gap-3">
                      {p.imagePath ? <img src={p.imagePath} className="w-10 h-10 rounded-lg object-cover border-2 border-white shadow-sm" alt=""/> : <div className="w-10 h-10 bg-slate-100 rounded-lg flex items-center justify-center text-slate-300"><Box size={20}/></div>}
                      <div className="flex flex-col">
                        <span className="font-bold text-slate-800 text-sm leading-tight">{p.name}</span>
                        <div className="flex items-center gap-1 mt-1 opacity-60">
                          <BarcodeIcon size={10} className="text-indigo-400" />
                          <span className="text-[10px] font-mono tracking-tighter">{p.barcode || p.code}</span>
                        </div>
                      </div>
                    </div>
                  </td>
                  <td className="px-4 py-4">
                    <span className="bg-purple-50 text-purple-700 px-2.5 py-1 rounded-full text-[10px] font-black uppercase tracking-tight border border-purple-100">{p.categoryName || "---"}</span>
                  </td>
                  <td className="px-4 py-4">
                    <span className="bg-indigo-50 text-indigo-700 px-2.5 py-1 rounded-full text-[10px] font-black uppercase tracking-tight border border-indigo-100">{p.warehouseName || "---"}</span>
                  </td>
                  <td className="px-4 py-4 font-mono text-center">
                    {isQuickEditing ? (
                      <input 
                        type="number"
                        value={qePurchasePrice}
                        onChange={e => setQePurchasePrice(e.target.value)}
                        className="w-20 p-1.5 border rounded-lg bg-white font-bold text-xs outline-none focus:ring-2 focus:ring-amber-500"
                        autoFocus
                      />
                    ) : isBulkRow ? (
                      <input 
                        type="number"
                        value={currentValues.purchasePrice}
                        onChange={e => handleBulkChange(p.id, 'purchasePrice', e.target.value)}
                        className="w-20 p-1.5 border rounded-lg bg-white font-bold text-xs outline-none focus:ring-2 focus:ring-indigo-500"
                      />
                    ) : (
                      <span className="text-slate-500">{p.purchasePrice?.toLocaleString()}</span>
                    )}
                  </td>
                  <td className="px-4 py-4 font-mono text-center">
                    {isQuickEditing ? (
                      <input 
                        type="number"
                        value={qeSellingPrice}
                        onChange={e => setQeSellingPrice(e.target.value)}
                        className="w-20 p-1.5 border rounded-lg bg-white font-bold text-xs text-emerald-600 outline-none focus:ring-2 focus:ring-amber-500"
                      />
                    ) : isBulkRow ? (
                      <input 
                        type="number"
                        value={currentValues.sellingPrice}
                        onChange={e => handleBulkChange(p.id, 'sellingPrice', e.target.value)}
                        className="w-20 p-1.5 border rounded-lg bg-white font-bold text-xs text-emerald-600 outline-none focus:ring-2 focus:ring-indigo-500"
                      />
                    ) : (
                      <span className="text-emerald-600 font-bold">{p.sellingPrice?.toLocaleString()}</span>
                    )}
                  </td>
                  <td className="px-4 py-4 text-center">
                    {p.offerPrice ? (
                       <div className="flex flex-col gap-0.5">
                         <span className="text-amber-600 font-bold text-xs">{p.offerPrice.toLocaleString()}</span>
                         <span className={`text-[9px] font-bold px-1 rounded ${new Date(p.offerExpiry).getTime() >= new Date().setHours(0,0,0,0) ? 'text-amber-500 bg-amber-50' : 'text-slate-300 line-through'}`}>
                           {p.offerExpiry}
                         </span>
                       </div>
                    ) : (
                      <span className="text-slate-200">---</span>
                    )}
                  </td>
                  <td className="px-4 py-4 text-center">
                    {isQuickEditing ? (
                      <input 
                        type="number"
                        value={qeQuantity}
                        onChange={e => setQeQuantity(e.target.value)}
                        className="w-20 p-1.5 border rounded-lg bg-white font-bold text-xs outline-none focus:ring-2 focus:ring-amber-500"
                      />
                    ) : isBulkRow ? (
                      <input 
                        type="number"
                        value={currentValues.quantity}
                        onChange={e => handleBulkChange(p.id, 'quantity', e.target.value)}
                        className="w-20 p-1.5 border rounded-lg bg-white font-bold text-xs outline-none focus:ring-2 focus:ring-indigo-500"
                      />
                    ) : (
                      <span className={`inline-block px-2.5 py-1 rounded-lg text-xs font-black min-w-[3rem] text-center ${p.quantity < 5 ? 'bg-red-100 text-red-600' : 'bg-emerald-100 text-emerald-600'}`}>
                        {p.quantity}
                      </span>
                    )}
                  </td>
                  <td className="px-4 py-4">
                    <div className="flex justify-center gap-1">
                      {isQuickEditing ? (
                        <>
                          <button 
                            onClick={() => handleQuickSave(p.id)}
                            className="p-2 bg-emerald-500 text-white rounded-lg hover:bg-emerald-600 transition-all shadow-md shadow-emerald-100"
                            title={lang === 'ar' ? "حفظ" : "Save"}
                          >
                            <Check size={16}/>
                          </button>
                          <button 
                            onClick={() => setQuickEditId(null)}
                            className="p-2 bg-slate-100 text-slate-500 rounded-lg hover:bg-slate-200 transition-all"
                            title={lang === 'ar' ? "إلغاء" : "Cancel"}
                          >
                            <X size={16}/>
                          </button>
                        </>
                      ) : isBulkEditing ? (
                        <div className="w-8 h-8 rounded-full bg-indigo-50 text-indigo-400 flex items-center justify-center">
                          <Check size={14} className={bulkChanges[p.id] ? "text-indigo-600 opacity-100" : "opacity-20"} />
                        </div>
                      ) : (
                        <>
                          <button 
                            onClick={() => {
                              setQuickEditId(p.id);
                              setQeQuantity(p.quantity.toString());
                              setQeSellingPrice(p.sellingPrice.toString());
                              setQePurchasePrice(p.purchasePrice.toString());
                            }}
                            className="p-2 text-amber-600 hover:bg-amber-50 rounded-lg transition-colors"
                            title={lang === 'ar' ? "تعديل سريع" : "Quick Edit"}
                          >
                            <Zap size={16}/>
                          </button>
                          <button onClick={() => handleEdit(p)} className="p-2 text-indigo-600 hover:bg-indigo-50 rounded-lg transition-colors" title={t.edit}>
                            <Settings size={16}/>
                          </button>
                          <button onClick={() => handleDelete(p.id)} className="p-2 text-red-400 hover:bg-red-50 rounded-lg transition-colors" title={t.delete}>
                            <Trash2 size={16}/>
                          </button>
                        </>
                      )}
                    </div>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
        {filteredProducts.length === 0 && (
          <div className="py-20 text-center flex flex-col items-center justify-center opacity-50 bg-slate-50/50">
            <Package size={64} className="text-slate-200 mb-4"/>
            <p className="text-slate-400 font-bold uppercase tracking-widest text-xs">{lang === 'ar' ? 'لا توجد نتائج مطابقة لبحثك' : 'No matching results'}</p>
          </div>
        )}
      </div>
    </div>
  );
});

interface SystemUser {
  id: string;
  username: string;
  password?: string;
  fullName?: string;
  phone?: string;
  mobile?: string;
  address?: string;
  role: string;
  permissions?: string[];
  warehouseId?: string;
  safeId?: string;
}

const UserManagement = memo(({ lang, currentUser }: { lang: 'ar' | 'en', currentUser: SystemUser | null }) => {
  const t = translations[lang];
  const [users, setUsers] = useState<SystemUser[]>([]);
  const [warehouses, setWarehouses] = useState<any[]>([]);
  const [safes, setSafes] = useState<any[]>([]);
  const [newUsername, setNewUsername] = useState("");
  const [newPassword, setNewPassword] = useState("");
  const [newFullName, setNewFullName] = useState("");
  const [newPhone, setNewPhone] = useState("");
  const [newMobile, setNewMobile] = useState("");
  const [newAddress, setNewAddress] = useState("");
  const [newRole, setNewRole] = useState("cashier");
  const [newPermissions, setNewPermissions] = useState<string[]>(ROLE_DEFINITIONS.cashier.permissions);
  const [newWarehouseId, setNewWarehouseId] = useState("");
  const [newSafeId, setNewSafeId] = useState("");
  const [editingUser, setEditingUser] = useState<SystemUser | null>(null);
  const [settingsUser, setSettingsUser] = useState<SystemUser | null>(null);
  const [searchQuery, setSearchQuery] = useState("");

  const filteredUsers = users.filter(u => 
    u.username?.toLowerCase().includes(searchQuery.toLowerCase()) || 
    u.fullName?.toLowerCase().includes(searchQuery.toLowerCase())
  );

  const availablePermissions = [
    { id: 'pos', name: lang === 'ar' ? 'نقطة البيع' : 'Point of Sale' },
    { id: 'sales', name: lang === 'ar' ? 'المبيعات' : 'Sales History' },
    { id: 'purchases', name: lang === 'ar' ? 'المشتريات' : 'Purchases' },
    { id: 'inventory', name: lang === 'ar' ? 'المخزون' : 'Inventory' },
    { id: 'categories', name: lang === 'ar' ? 'الأقسام والأصناف' : 'Categories' },
    { id: 'warehouses', name: lang === 'ar' ? 'إدارة المخازن' : 'Warehouses' },
    { id: 'safes', name: lang === 'ar' ? 'إدارة الخزن' : 'Safes' },
    { id: 'transfers', name: lang === 'ar' ? 'التحويلات المخزنية' : 'Stock Transfers' },
    { id: 'accounts', name: lang === 'ar' ? 'الحسابات المالية' : 'Financial Accounts' },
    { id: 'expenses', name: lang === 'ar' ? 'المصاريف' : 'Expenses' },
    { id: 'suppliers', name: lang === 'ar' ? 'الموردين' : 'Suppliers' },
    { id: 'customers', name: lang === 'ar' ? 'العملاء' : 'Customers' },
    { id: 'reports', name: lang === 'ar' ? 'التقارير المتقدمة' : 'Advanced Reports' },
    { id: 'users', name: lang === 'ar' ? 'المستخدمين والصلاحيات' : 'Users & Permissions' },
    { id: 'settings', name: lang === 'ar' ? 'الإعدادات والشركة' : 'Settings & Company' },
  ];

  useEffect(() => {
    const qUsers = query(collection(db, "users"), orderBy("username", "asc"));
    const unsubUsers = onSnapshot(qUsers, (snapshot) => {
      setUsers(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() } as SystemUser)));
    });
    
    const unsubWarehouses = onSnapshot(collection(db, "warehouses"), (snapshot) => {
      setWarehouses(snapshot.docs.map(doc => ({ id: doc.id, name: doc.data().name })));
    });
    
    const unsubSafes = onSnapshot(collection(db, "safes"), (snapshot) => {
      setSafes(snapshot.docs.map(doc => ({ id: doc.id, name: doc.data().name })));
    });

    return () => { unsubUsers(); unsubWarehouses(); unsubSafes(); };
  }, []);

  const handleAddUser = async () => {
    if (!newUsername || !newPassword) {
      alert(lang === 'ar' ? "يرجى إدخال اسم المستخدم وكلمة المرور" : "Please enter username and password");
      return;
    }
    try {
      const userDocRef = await addDoc(collection(db, "users"), { 
        username: newUsername, 
        password: newPassword, // Note: In production use secure auth
        fullName: newFullName,
        phone: newPhone,
        mobile: newMobile,
        address: newAddress,
        role: newRole, 
        permissions: newPermissions,
        warehouseId: newWarehouseId || null,
        safeId: newSafeId || null,
        createdAt: serverTimestamp() 
      });
      // Seed role-specific default system settings for the new user
      const initialSettings = getDefaultUserSettings({
        id: userDocRef.id,
        username: newUsername,
        role: newRole,
        warehouseId: newWarehouseId || null,
        safeId: newSafeId || null,
      });
      await setDoc(doc(db, "user_settings", userDocRef.id), {
        ...initialSettings,
        updatedAt: serverTimestamp(),
      });
      await addSystemLog("USER_CREATED", `Created user: ${newUsername} (${newRole})`, "users", currentUser || undefined);
      setNewUsername("");
      setNewPassword("");
      setNewFullName("");
      setNewPhone("");
      setNewMobile("");
      setNewAddress("");
      setNewRole("cashier");
      setNewPermissions(ROLE_DEFINITIONS.cashier.permissions);
      setNewWarehouseId("");
      setNewSafeId("");
    } catch (err) {
      handleFirestoreError(err, OperationType.CREATE, "users");
    }
  };

  const handleUpdateUser = async () => {
    if (!editingUser) return;
    try {
      await updateDoc(doc(db, "users", editingUser.id), { 
        username: editingUser.username,
        password: editingUser.password,
        fullName: editingUser.fullName,
        phone: editingUser.phone,
        mobile: editingUser.mobile,
        address: editingUser.address,
        role: editingUser.role,
        permissions: editingUser.permissions,
        warehouseId: editingUser.warehouseId || null,
        safeId: editingUser.safeId || null,
        updatedAt: serverTimestamp() 
      });
      // Keep role, warehouseId, safeId synced in user_settings
      const settingsSnap = await getDoc(doc(db, "user_settings", editingUser.id));
      const baseSettings = getDefaultUserSettings(editingUser);
      const merged = sanitizeUserSettings(
        {
          ...(settingsSnap.exists() ? (settingsSnap.data() as Partial<UserSettings>) : {}),
          userId: editingUser.id,
          username: editingUser.username,
          role: normalizeRole(editingUser.role),
          defaultWarehouseId: editingUser.warehouseId || "",
          defaultSafeId: editingUser.safeId || "",
        },
        baseSettings
      );
      await setDoc(doc(db, "user_settings", editingUser.id), { ...merged, updatedAt: serverTimestamp() }, { merge: true });
      await addSystemLog("USER_UPDATED", `Updated user: ${editingUser.username}`, "users", currentUser || undefined);
      setEditingUser(null);
    } catch (err) {
      handleFirestoreError(err, OperationType.UPDATE, "users/" + editingUser.id);
    }
  };

  const handleDeleteUser = async (id: string) => {
    if (!confirm(lang === 'ar' ? "هل أنت متأكد من حذف هذا المستخدم؟" : "Are you sure you want to delete this user?")) return;
    try {
      await deleteDoc(doc(db, "users", id));
      await addSystemLog("USER_DELETED", `Deleted user ID: ${id}`, "users", currentUser || undefined);
    } catch (err) {
      handleFirestoreError(err, OperationType.DELETE, "users/" + id);
    }
  };

  const togglePermission = (permId: string, isEditing: boolean) => {
    if (isEditing && editingUser) {
      const perms = editingUser.permissions || [];
      const newPerms = perms.includes(permId) 
        ? perms.filter(p => p !== permId) 
        : [...perms, permId];
      setEditingUser({ ...editingUser, permissions: newPerms });
    } else {
      setNewPermissions(prev => 
        prev.includes(permId) ? prev.filter(p => p !== permId) : [...prev, permId]
      );
    }
  };

  return (
    <div className="space-y-4">
      <Card className="p-4 border-2 border-indigo-50">
        <h3 className="font-black text-indigo-800 mb-4 flex items-center gap-2">
          <UserPlus size={20} />
          {editingUser ? (lang === 'ar' ? "تعديل مستخدم" : "Edit User") : t.addUser}
        </h3>
        
        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
          <div className="space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{t.username}</label>
            <input 
              value={editingUser ? editingUser.username : newUsername}
              onChange={e => editingUser ? setEditingUser({...editingUser, username: e.target.value}) : setNewUsername(e.target.value)}
              className="w-full p-2 border rounded-lg text-sm focus:ring-2 focus:ring-indigo-100 outline-none"
              placeholder="e.g. admin"
            />
          </div>
          <div className="space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'كلمة المرور' : 'Password'}</label>
            <input 
              type="password"
              value={editingUser ? editingUser.password : newPassword}
              onChange={e => editingUser ? setEditingUser({...editingUser, password: e.target.value}) : setNewPassword(e.target.value)}
              className="w-full p-2 border rounded-lg text-sm focus:ring-2 focus:ring-indigo-100 outline-none"
              placeholder="********"
            />
          </div>
          <div className="space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'الاسم بالكامل' : 'Full Name'}</label>
            <input 
              value={editingUser ? editingUser.fullName : newFullName}
              onChange={e => editingUser ? setEditingUser({...editingUser, fullName: e.target.value}) : setNewFullName(e.target.value)}
              className="w-full p-2 border rounded-lg text-sm focus:ring-2 focus:ring-indigo-100 outline-none"
            />
          </div>
          <div className="space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'الهاتف' : 'Phone'}</label>
            <input 
              value={editingUser ? editingUser.phone : newPhone}
              onChange={e => editingUser ? setEditingUser({...editingUser, phone: e.target.value}) : setNewPhone(e.target.value)}
              className="w-full p-2 border rounded-lg text-sm focus:ring-2 focus:ring-indigo-100 outline-none"
            />
          </div>
          <div className="space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'الموبايل' : 'Mobile'}</label>
            <input 
              value={editingUser ? editingUser.mobile : newMobile}
              onChange={e => editingUser ? setEditingUser({...editingUser, mobile: e.target.value}) : setNewMobile(e.target.value)}
              className="w-full p-2 border rounded-lg text-sm focus:ring-2 focus:ring-indigo-100 outline-none"
            />
          </div>
          <div className="space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'العنوان' : 'Address'}</label>
            <input 
              value={editingUser ? editingUser.address : newAddress}
              onChange={e => editingUser ? setEditingUser({...editingUser, address: e.target.value}) : setNewAddress(e.target.value)}
              className="w-full p-2 border rounded-lg text-sm focus:ring-2 focus:ring-indigo-100 outline-none"
            />
          </div>
          <div className="space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'المخزن الافتراضي' : 'Default Warehouse'}</label>
            <select
              value={editingUser ? (editingUser.warehouseId || "") : newWarehouseId}
              onChange={e => editingUser ? setEditingUser({ ...editingUser, warehouseId: e.target.value }) : setNewWarehouseId(e.target.value)}
              className="w-full p-2 border rounded-lg text-sm bg-white focus:ring-2 focus:ring-indigo-100 outline-none"
            >
              <option value="">{lang === 'ar' ? '-- اختر المخزن --' : '-- Select Warehouse --'}</option>
              {warehouses.map(w => (
                <option key={w.id} value={w.id}>{w.name}</option>
              ))}
            </select>
          </div>
          <div className="space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'الخزنة الافتراضية' : 'Default Safe'}</label>
            <select
              value={editingUser ? (editingUser.safeId || "") : newSafeId}
              onChange={e => editingUser ? setEditingUser({ ...editingUser, safeId: e.target.value }) : setNewSafeId(e.target.value)}
              className="w-full p-2 border rounded-lg text-sm bg-white focus:ring-2 focus:ring-indigo-100 outline-none"
            >
              <option value="">{lang === 'ar' ? '-- اختر الخزنة --' : '-- Select Safe --'}</option>
              {safes.map(s => (
                <option key={s.id} value={s.id}>{s.name}</option>
              ))}
            </select>
          </div>
          <div className="space-y-1 md:col-span-2 lg:col-span-3">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-2">{t.role}</label>
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 p-1.5 bg-slate-50 rounded-xl">
              {Object.entries(ROLE_DEFINITIONS).map(([id, def]) => {
                const isSelected = editingUser
                  ? normalizeRole(editingUser.role) === id
                  : normalizeRole(newRole) === id;
                return (
                  <button 
                    key={id}
                    type="button"
                    onClick={() => {
                      if (editingUser) {
                        setEditingUser({...editingUser, role: id, permissions: def.permissions});
                      } else {
                        setNewRole(id);
                        setNewPermissions(def.permissions);
                      }
                    }}
                    className={`py-2 px-3 rounded-lg text-xs font-black transition-all ${isSelected ? 'bg-indigo-600 text-white shadow-md' : 'text-slate-500 hover:bg-white'}`}
                  >
                    {lang === 'ar' ? def.nameAr : def.name}
                  </button>
                );
              })}
            </div>
          </div>
        </div>

        <div className="mt-4">
          <div className="flex flex-wrap items-center justify-between gap-2 mb-2">
            <div>
              <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest block">
                {lang === 'ar' ? 'الصلاحيات المتاحة للمستخدم' : 'User Permissions'}
                <span className="ms-2 px-2 py-0.5 rounded-full bg-indigo-50 text-indigo-700 font-mono text-[10px]">
                  {(editingUser ? (editingUser.permissions || []) : newPermissions).length}/{availablePermissions.length}
                </span>
              </label>
              <p className="text-[11px] font-semibold text-slate-500 mt-0.5">
                {lang === 'ar'
                  ? 'لن تظهر لأي مستخدم في الصفحة الرئيسية أو القوائم إلا الأقسام المحددة له هنا.'
                  : 'Users will only see menus on the home page and sidebars for the permissions selected here.'}
              </p>
            </div>
            <div className="flex items-center gap-1.5">
              <button
                type="button"
                onClick={() => {
                  const allIds = availablePermissions.map(p => p.id);
                  if (editingUser) setEditingUser({ ...editingUser, permissions: allIds });
                  else setNewPermissions(allIds);
                }}
                className="px-2.5 py-1 rounded-lg bg-emerald-50 hover:bg-emerald-100 text-emerald-700 border border-emerald-200 text-[10px] font-black transition-colors whitespace-nowrap"
              >
                {lang === 'ar' ? 'تحديد الكل' : 'Select All'}
              </button>
              <button
                type="button"
                onClick={() => {
                  if (editingUser) setEditingUser({ ...editingUser, permissions: [] });
                  else setNewPermissions([]);
                }}
                className="px-2.5 py-1 rounded-lg bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 text-[10px] font-black transition-colors whitespace-nowrap"
              >
                {lang === 'ar' ? 'إلغاء الكل' : 'Clear All'}
              </button>
            </div>
          </div>
          <div className="flex flex-wrap gap-2">
            {availablePermissions.map(perm => {
              const isActive = editingUser 
                ? (editingUser.permissions || []).includes(perm.id)
                : newPermissions.includes(perm.id);
              return (
                <button
                  type="button"
                  key={perm.id}
                  onClick={() => togglePermission(perm.id, !!editingUser)}
                  className={`px-3 py-1.5 rounded-xl text-[10px] font-black uppercase transition-all flex items-center gap-1.5 border-2 ${isActive ? 'bg-indigo-600 border-indigo-600 text-white shadow-lg shadow-indigo-100' : 'bg-white border-slate-100 text-slate-500 hover:border-slate-300'}`}
                >
                  <div className={`w-1.5 h-1.5 rounded-full ${isActive ? 'bg-white animate-pulse' : 'bg-slate-300'}`}></div>
                  {perm.name}
                </button>
              );
            })}
          </div>
        </div>

        <div className="mt-6 flex gap-2">
          {editingUser ? (
            <>
              <button 
                onClick={handleUpdateUser}
                className="bg-indigo-600 text-white px-6 py-2 rounded-xl text-sm font-black hover:bg-indigo-700 transition-all active:scale-95 shadow-lg"
              >
                {lang === 'ar' ? 'تحديث البيانات' : 'Update User'}
              </button>
              <button 
                onClick={() => setEditingUser(null)}
                className="bg-slate-200 text-slate-600 px-6 py-2 rounded-xl text-sm font-black hover:bg-slate-300 transition-all active:scale-95"
              >
                {lang === 'ar' ? 'إلغاء' : 'Cancel'}
              </button>
            </>
          ) : (
            <button 
              onClick={handleAddUser}
              className="bg-indigo-600 text-white px-6 py-2 rounded-xl text-sm font-black hover:bg-indigo-700 transition-all active:scale-95 shadow-lg flex items-center gap-2"
            >
              <UserPlus size={18} />
              {t.addUser}
            </button>
          )}
        </div>
      </Card>

      <Card className="p-6 border-2 border-slate-50 bg-white">
        <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 mb-6">
          <h3 className="font-black text-slate-800 uppercase tracking-widest text-sm flex items-center gap-2">
            <UsersIcon size={18} className="text-indigo-500" />
            {t.users}
          </h3>
          <div className="relative w-full md:w-64">
             <Search size={14} className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" />
             <input 
               value={searchQuery}
               onChange={e => setSearchQuery(e.target.value)}
               placeholder={lang === 'ar' ? 'بحث عن مستخدم...' : 'Search users...'}
               className="w-full pl-9 p-2.5 bg-slate-50 border-none rounded-xl text-xs font-bold outline-none ring-2 ring-transparent focus:ring-indigo-100 transition-all font-sans"
             />
          </div>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
          {filteredUsers.map(user => {
            const rDef = getRoleDefinition(user.role);
            return (
              <div key={user.id} className="p-4 rounded-2xl border-2 border-slate-50 hover:border-indigo-100 transition-all group bg-white relative overflow-hidden">
                 <div className="flex items-center gap-3 mb-4">
                    <div className={`w-10 h-10 rounded-xl flex items-center justify-center text-white font-black shadow-lg ${rDef.badgeClass}`}>
                      {user.username?.charAt(0).toUpperCase()}
                    </div>
                    <div>
                      <h4 className="font-black text-slate-800 text-sm">{user.fullName || user.username}</h4>
                      <span className={`inline-block mt-0.5 px-2 py-0.5 rounded-full text-[10px] font-black border ${rDef.pillClass}`}>
                        {getRoleLabel(user.role, lang)}
                      </span>
                    </div>
                 </div>
                 
                 <div className="space-y-2.5 mb-4">
                   <div className="flex items-center gap-2 text-[10px] font-bold text-slate-500">
                      <Smartphone size={12} /> {user.mobile || user.phone || '---'}
                   </div>
                   {(user.warehouseId || user.safeId) && (
                     <div className="flex flex-wrap gap-1.5 text-[10px] font-bold text-slate-500">
                       {user.warehouseId && (
                         <span className="px-2 py-0.5 bg-indigo-50 text-indigo-700 rounded-md flex items-center gap-1">
                           <Warehouse size={10} /> {warehouses.find(w => w.id === user.warehouseId)?.name || user.warehouseId}
                         </span>
                       )}
                       {user.safeId && (
                         <span className="px-2 py-0.5 bg-emerald-50 text-emerald-700 rounded-md flex items-center gap-1">
                           <Wallet size={10} /> {safes.find(s => s.id === user.safeId)?.name || user.safeId}
                         </span>
                       )}
                     </div>
                   )}
                   <div className="flex flex-wrap gap-1">
                      {(user.permissions || []).slice(0, 4).map(p => (
                        <span key={p} className="px-2 py-0.5 bg-slate-50 text-slate-400 text-[8px] font-black rounded uppercase">{p}</span>
                      ))}
                      {(user.permissions || []).length > 4 && (
                        <span className="px-2 py-0.5 bg-slate-50 text-slate-400 text-[8px] font-black rounded uppercase">+{(user.permissions || []).length - 4}</span>
                      )}
                   </div>
                 </div>

                 <div className="flex gap-2 pt-4 border-t border-slate-50">
                    <button 
                      onClick={() => {
                          setEditingUser(user);
                          window.scrollTo({ top: 0, behavior: 'smooth' });
                      }}
                      className="flex-1 p-2 bg-indigo-50 text-indigo-600 rounded-lg text-[10px] font-black uppercase tracking-tight hover:bg-indigo-100 transition-all"
                    >
                      {lang === 'ar' ? 'تعديل الصلاحيات' : 'Edit Rights'}
                    </button>
                    <button 
                      onClick={() => setSettingsUser(user)}
                      className="flex-1 p-2 bg-emerald-50 text-emerald-700 rounded-lg text-[10px] font-black uppercase tracking-tight hover:bg-emerald-100 transition-all flex items-center justify-center gap-1"
                      title={lang === 'ar' ? 'تخصيص إعدادات النظام لهذا المستخدم' : 'Customize system settings for this user'}
                    >
                      <Settings2 size={12} />
                      {lang === 'ar' ? 'إعدادات المستخدم' : 'User Settings'}
                    </button>
                    <button 
                      onClick={() => handleDeleteUser(user.id)}
                      className="p-2 bg-rose-50 text-rose-500 rounded-lg hover:bg-rose-100 transition-all"
                    >
                      <Trash2 size={14} />
                    </button>
                 </div>
                 
                 {user.username === currentUser?.username && (
                    <div className="absolute top-2 right-2 px-2 py-0.5 bg-indigo-600 text-white text-[8px] font-black rounded-full uppercase">YOU</div>
                 )}
              </div>
            );
          })}
        </div>
      </Card>

      {settingsUser && (
        <div className="fixed inset-0 z-[100] bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-3 sm:p-4 overflow-y-auto">
          <div className="bg-slate-50 rounded-3xl sm:rounded-[2rem] w-full max-w-5xl max-h-[92dvh] overflow-y-auto p-4 sm:p-6 relative shadow-2xl">
            <div className="sticky top-0 z-10 flex justify-end mb-2">
              <button
                onClick={() => setSettingsUser(null)}
                className="min-w-[40px] min-h-[40px] p-2 bg-white hover:bg-rose-50 text-slate-500 hover:text-rose-600 rounded-xl shadow-md transition-all flex items-center justify-center"
                aria-label="Close"
              >
                <X size={20} />
              </button>
            </div>
            <UserSettingsPanel
              lang={lang}
              currentUser={currentUser}
              targetUser={settingsUser}
              onError={(err, op, path) =>
                handleFirestoreError(err, op === "write" ? OperationType.WRITE : OperationType.GET, path)
              }
            />
          </div>
        </div>
      )}
    </div>
  );
});

const InterfaceSettingsManager = memo(({ lang, currentAccent, onAccentChange }: { lang: 'ar' | 'en', currentAccent: string, onAccentChange: (color: string) => void }) => {
  const [showCharts, setShowCharts] = useState(true);
  const [showAI, setShowAI] = useState(true);
  const [background, setBackground] = useState('default');
  const [backgroundImage, setBackgroundImage] = useState<string | null>(null);

  const accentColors = [
    { id: 'indigo', name: lang === 'ar' ? 'نيلي عصري' : 'Modern Indigo', class: 'bg-indigo-500', hex: '#6366f1' },
    { id: 'emerald', name: lang === 'ar' ? 'زمردي مريح' : 'Mint Emerald', class: 'bg-emerald-500', hex: '#10b981' },
    { id: 'rose', name: lang === 'ar' ? 'وردي هادئ' : 'Soft Rose', class: 'bg-rose-500', hex: '#f43f5e' },
    { id: 'amber', name: lang === 'ar' ? 'كهرماني ذهبي' : 'Golden Amber', class: 'bg-amber-500', hex: '#f59e0b' },
    { id: 'slate', name: lang === 'ar' ? 'رمادي احترافي' : 'Pro Slate', class: 'bg-slate-600', hex: '#475569' },
    { id: 'violet', name: lang === 'ar' ? 'بنفسجي أنيق' : 'Elegant Violet', class: 'bg-violet-500', hex: '#8b5cf6' },
  ];

  useEffect(() => {
    const fetchSettings = async () => {
      try {
        const docRef = doc(db, "settings", "interface");
        const docSnap = await getDoc(docRef);
        if (docSnap.exists()) {
          const data = docSnap.data();
          setShowCharts(data.showCharts ?? true);
          setShowAI(data.showAI ?? true);
          setBackground(data.background ?? 'default');
          setBackgroundImage(data.backgroundImage ?? null);
          if (data.accentColor) onAccentChange(data.accentColor);
        }
      } catch (error) {
        console.error('Error fetching interface settings:', error);
      }
    };
    fetchSettings();
  }, [onAccentChange]);

  const handleImageUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      const reader = new FileReader();
      reader.onloadend = () => {
        setBackgroundImage(reader.result as string);
      };
      reader.readAsDataURL(file);
    }
  };

  const handleRemoveImage = () => {
    setBackgroundImage(null);
  };

  return (
    <Card className="p-8 border-none shadow-xl bg-white rounded-[2rem] max-w-4xl mx-auto space-y-8">
      <h3 className="text-2xl font-black text-slate-800 flex items-center gap-3">
         <LayoutDashboard size={28} className="text-indigo-500"/>
         {lang === 'ar' ? 'التحكم فى واجهة النظام' : 'Interface Settings'}
      </h3>
      <div className="space-y-4">
        <label className="flex items-center gap-3 font-bold">
          <input type="checkbox" checked={showCharts} onChange={e => setShowCharts(e.target.checked)} />
          {lang === 'ar' ? 'إظهار الرسوم البيانية' : 'Show Charts/Graphs'}
        </label>
        
        <label className="flex items-center gap-3 font-bold">
         <input type="checkbox" checked={showAI} onChange={e => setShowAI(e.target.checked)} />
         {lang === 'ar' ? 'تفعيل مساعد الذكاء الاصطناعي' : 'Enable AI Assistant'}
        </label>
        
        <select className="p-3 bg-slate-50 border-none rounded-xl font-bold w-full" value={background} onChange={e => setBackground(e.target.value)}>
          <option value="default">{lang === 'ar' ? 'الخلفية الافتراضية' : 'Default Wallpaper'}</option>
          <option value="minimal">{lang === 'ar' ? 'خلفية بسيطة' : 'Minimal Wallpaper'}</option>
          <option value="dark">{lang === 'ar' ? 'خلفية داكنة' : 'Dark Mode'}</option>
        </select>

        <div className="space-y-2">
            <label className="block text-sm font-black">{lang === 'ar' ? 'صورة الواجهة' : 'Interface Wallpaper'}</label>
            <div className="flex gap-2">
                <input type="file" accept="image/*" onChange={handleImageUpload} className="hidden" id="bg-upload"/>
                <label htmlFor="bg-upload" className="flex-1 p-3 bg-indigo-600 text-white rounded-xl font-bold text-center cursor-pointer">{lang === 'ar' ? 'تحميل صورة' : 'Upload Image'}</label>
                {backgroundImage && (
                    <button onClick={handleRemoveImage} className="p-3 bg-red-100 text-red-600 rounded-xl font-bold">{lang === 'ar' ? 'إزالة' : 'Remove'}</button>
                )}
            </div>
            {backgroundImage && (
                <img src={backgroundImage} alt="Interface background" className="mt-4 rounded-xl w-full h-32 object-cover border-2 border-indigo-100"/>
            )}
        </div>
        <div className="space-y-4">
          <label className="block text-sm font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'اللون المميز للمنظومة' : 'System Accent Color'}</label>
          <div className="grid grid-cols-3 sm:grid-cols-6 gap-2">
            {accentColors.map(color => (
              <button
                key={color.id}
                onClick={() => onAccentChange(color.id)}
                className={`h-10 rounded-lg border-2 transition-all ${currentAccent === color.id ? 'border-slate-800 scale-110 shadow-lg' : 'border-transparent hover:scale-105'}`}
              >
                <div className={`w-full h-full rounded-md ${color.class}`}></div>
              </button>
            ))}
          </div>
        </div>

        <button 
          className="w-full mt-4 p-4 bg-slate-800 text-white rounded-xl font-black uppercase tracking-widest"
          onClick={async () => {
            try {
              await setDoc(doc(db, "settings", "interface"), {
                showCharts,
                showAI,
                background,
                backgroundImage,
                accentColor: currentAccent,
                updatedAt: serverTimestamp()
              }, { merge: true });
              alert(lang === 'ar' ? 'تم حفظ إعدادات الواجهة بنجاح' : 'Interface settings saved successfully');
            } catch (error) {
              console.error('Error saving interface settings:', error);
              alert(lang === 'ar' ? 'حدث خطأ أثناء حفظ الإعدادات' : 'Error saving interface settings');
            }
          }}
        >
          {lang === 'ar' ? 'حفظ الإعدادات' : 'Save Settings'}
        </button>
      </div>
    </Card>
  );
});

const BackupSettingsManager = memo(({ lang }: { lang: 'ar' | 'en' }) => {
  const t = translations[lang];
  const [loading, setLoading] = useState(false);

  const exportBackup = async () => {
    setLoading(true);
    try {
      const collectionsToExport = ["products", "customers", "suppliers", "sales", "purchases", "users", "categories", "safes"];
      const backupData: any = {};
      
      for (const colName of collectionsToExport) {
        const snapshot = await getDocs(collection(db, colName));
        backupData[colName] = snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() }));
      }
      
      const blob = new Blob([JSON.stringify(backupData, null, 2)], { type: "application/json" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `backup_${new Date().toISOString()}.json`;
      a.click();
      URL.revokeObjectURL(url);
      alert(lang === 'ar' ? 'تم تصدير النسخة الاحتياطية' : 'Backup exported successfully');
    } catch (err) {
      console.error(err);
      alert(lang === 'ar' ? 'خطأ في تصدير البيانات' : 'Error exporting data');
    } finally {
      setLoading(false);
    }
  };

  const importBackup = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    
    if (!confirm(lang === 'ar' ? 'هل أنت متأكد؟ سيتم استبدال البيانات الحالية!' : 'Are you sure? Current data will be replaced/merged!')) return;

    setLoading(true);
    const fileReader = new FileReader();
    fileReader.readAsText(file, "UTF-8");
    fileReader.onload = async (e) => {
      try {
        const backupData = JSON.parse(e.target!.result as string);
        if (!backupData || typeof backupData !== 'object') {
          throw new Error('Invalid backup format');
        }
        
        for (const colName in backupData) {
          const rows = backupData[colName];
          if (!Array.isArray(rows)) continue;
          const colRef = collection(db, colName);
          for (const item of rows) {
            if (!item || typeof item !== 'object' || !item.id) continue;
            const { id, ...data } = item;
            await setDoc(doc(colRef, String(id)), data, { merge: true });
          }
        }
        
        alert(lang === 'ar' ? 'تم استرجاع البيانات بنجاح' : 'Data restored successfully');
      } catch (err) {
        console.error(err);
        alert(lang === 'ar' ? 'خطأ في استرجاع البيانات' : 'Error restoring data');
      } finally {
        setLoading(false);
      }
    };
  };

  return (
    <Card className="p-8 border-none shadow-xl bg-white rounded-[2rem] max-w-4xl mx-auto space-y-8">
      <h3 className="text-2xl font-black text-slate-800 flex items-center gap-3">
         <Save size={28} className="text-indigo-500"/>
         {lang === 'ar' ? 'نظام النسخ الاحتياطي وإدارة البيانات' : 'Backup & Data Management'}
      </h3>
      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
        <button 
          className="p-6 bg-indigo-600 text-white rounded-2xl font-black flex flex-col items-center gap-3 hover:bg-indigo-700 transition-all text-sm"
          onClick={exportBackup}
          disabled={loading}
        >
          <Save size={32}/>
          {loading ? (lang === 'ar' ? 'جاري التصدير...' : 'Exporting...') : (lang === 'ar' ? 'تصدير نسخة احتياطية' : 'Export Backup')}
        </button>
        <label className="p-6 bg-slate-100 text-slate-800 rounded-2xl font-black flex flex-col items-center gap-3 hover:bg-slate-200 transition-all cursor-pointer text-sm">
          <input type="file" className="hidden" accept=".json" onChange={importBackup} disabled={loading} />
          <Save size={32}/>
          {loading ? (lang === 'ar' ? 'جاري الاسترجاع...' : 'Restoring...') : (lang === 'ar' ? 'استرجاع نسخة احتياطية' : 'Restore Backup')}
        </label>
      </div>
    </Card>
);
});

const SettingsView = memo(({ lang, onLogoUpdate, currentLogo, onSettingsUpdate, systemUser, accentColor, setAccentColor, onUserSettingsSaved }: { lang: 'ar' | 'en', onLogoUpdate: (path: string) => void, onSettingsUpdate: (name: string, currency: string) => void, currentLogo: string, systemUser: SystemUser | null, accentColor: string, setAccentColor: (c: string) => void, onUserSettingsSaved?: (settings: UserSettings) => void }) => {
  const t = translations[lang];
  const [uploading, setUploading] = useState(false);
  const [selectedFile, setSelectedFile] = useState<File | null>(null);
  const [previewUrl, setPreviewUrl] = useState<string | null>(null);
  const [companyName, setCompanyName] = useState("");
  const [slogan, setSlogan] = useState("");
  const [governorate, setGovernorate] = useState("");
  const [address, setAddress] = useState("");
  const [phone, setPhone] = useState("");
  const [whatsapp, setWhatsapp] = useState("");
  const [currency, setCurrency] = useState("EGP");
  const [printers, setPrinters] = useState<any[]>([]);
  const [savingSettings, setSavingSettings] = useState(false);
  const [resetting, setResetting] = useState(false);
  const [imgTimestamp, setImgTimestamp] = useState(Date.now());
  const [settingsTab, setSettingsTab] = useState<'my_settings' | 'partners' | 'general' | 'ident' | 'printers' | 'logs' | 'fiscal' | 'accounts' | 'tax' | 'invoice' | 'backup' | 'interface'>('my_settings');

  const accentColors = [
    { id: 'indigo', name: 'Indigo', class: 'bg-indigo-600' },
    { id: 'emerald', name: 'Emerald', class: 'bg-emerald-600' },
    { id: 'rose', name: 'Rose', class: 'bg-rose-600' },
    { id: 'amber', name: 'Amber', class: 'bg-amber-600' },
    { id: 'slate', name: 'Slate', class: 'bg-slate-800' },
    { id: 'violet', name: 'Violet', class: 'bg-violet-600' },
  ];

  useEffect(() => {
    const fetchUI = async () => {
      try {
        const docRef = doc(db, "settings", "interface");
        const docSnap = await getDoc(docRef);
        if (docSnap.exists() && docSnap.data().accentColor) {
          setAccentColor(docSnap.data().accentColor);
        }
      } catch (err) {
        console.error("UI fetch fail:", err);
      }
    };
    fetchUI();
  }, []);

  useEffect(() => {
    localStorage.setItem('accent_color', accentColor);
    const colors: Record<string, string> = {
      indigo: '#6366f1',
      emerald: '#10b981',
      rose: '#f43f5e',
      amber: '#f59e0b',
      slate: '#475569',
      violet: '#8b5cf6'
    };
    document.documentElement.style.setProperty('--primary', colors[accentColor] || colors.indigo);
  }, [accentColor]);
  const [systemLogs, setSystemLogs] = useState<any[]>([]);
  const [invoiceSettings, setInvoiceSettings] = useState<any>({ sequences: { sales: 1, purchases: 1, receipts: 1, payments: 1 }, termsAndConditions: '', invoiceLayout: { showHeader: true, footerText: '' } });
  
  useEffect(() => {
    const unsub = onSnapshot(doc(db, "settings", "config"), (doc) => {
      if (doc.exists()) {
        const data = doc.data();
        setCompanyName(data.companyName || "");
        setSlogan(data.slogan || "");
        setGovernorate(data.governorate || "");
        setAddress(data.address || "");
        setPhone(data.phone || "");
        setWhatsapp(data.whatsapp || "");
        setCurrency(data.currency || "EGP");
        setImgTimestamp(Date.now());
      }
    });

    const unsubInvoice = onSnapshot(doc(db, "invoice_settings", "config"), snap => {
       if (snap.exists()) setInvoiceSettings(snap.data());
    });

    const unsubLogs = (systemUser?.role === 'admin') ? onSnapshot(query(collection(db, "system_logs"), orderBy("timestamp", "desc")), (snapshot) => {
        setSystemLogs(snapshot.docs.map(d => ({ id: d.id, ...d.data() })));
    }, (error) => {
        console.warn("Logs fetch restricted:", error.message);
    }) : () => {};
    
    return () => { 
      unsub(); 
      unsubInvoice(); 
      if (typeof unsubLogs === 'function') unsubLogs(); 
    };
  }, [systemUser?.role]);

  const handleSaveInvoiceSettings = async () => {
     setSavingSettings(true);
     try {
       await setDoc(doc(db, "invoice_settings", "config"), invoiceSettings, { merge: true });
       await addSystemLog("INVOICE_SETTINGS", "Updated invoice settings", "settings");
       alert(lang === 'ar' ? "تم الحفظ" : "Saved");
     } catch (err) {
       handleFirestoreError(err, OperationType.WRITE, "invoice_settings/config");
     } finally {
       setSavingSettings(false);
     }
  }

  // --- No more redundant useEffects ---

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      setSelectedFile(file);
      const url = URL.createObjectURL(file);
      setPreviewUrl(url);
    }
  };

  const handleSaveLogo = async () => {
    if (!selectedFile) return;
    setUploading(true);
    try {
      const logoPath = await compressLogoFile(selectedFile);

      // Persist compressed logo directly in Firestore settings/config
      await setDoc(doc(db, "settings", "config"), {
        logoPath,
        updatedAt: serverTimestamp()
      }, { merge: true });

      onLogoUpdate(logoPath);
      setSelectedFile(null);
      setPreviewUrl(null);
      setImgTimestamp(Date.now());
      alert(lang === 'ar' ? "تم تحديث الشعار بنجاح" : "Logo updated successfully");
    } catch (err: any) {
      console.error("Logo upload error:", err);
      alert(lang === 'ar' ? `فشل رفع الشعار: ${err.message}` : `Logo upload failed: ${err.message}`);
    } finally {
      setUploading(false);
    }
  };

  const handleAddPrinter = () => {
    const newPrinter = {
      id: Date.now().toString(),
      name: lang === 'ar' ? 'طابعة جديدة' : 'New Printer',
      systemName: '', // OS Printer Name
      platform: 'windows', // windows, android, linux, ios
      type: '80mm',
      connection: 'usb', // usb, lan, bluetooth
      purpose: 'receipt', // receipt, invoice, report, kitchen, other
      showLogo: true,
      headerText: companyName
    };
    setPrinters([...printers, newPrinter]);
  };

  const handleUpdatePrinter = (id: string, field: string, value: any) => {
    setPrinters(printers.map(p => p.id === id ? { ...p, [field]: value } : p));
  };

  const handleRemovePrinter = (id: string) => {
    setPrinters(printers.filter(p => p.id !== id));
  };

  const handleSaveSettings = async () => {
    setSavingSettings(true);
    try {
      await setDoc(doc(db, "settings", "config"), { 
        companyName, 
        slogan,
        governorate,
        address,
        phone,
        whatsapp,
        currency,
        printers,
        updatedAt: serverTimestamp()
      }, { merge: true });
      onSettingsUpdate(companyName, currency);
      alert(lang === 'ar' ? "تم حفظ خصائص النظام" : "System properties saved");
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, "settings/config");
    } finally {
      setSavingSettings(false);
    }
  };

  const handleSystemReset = async () => {
    if (!window.confirm(t.resetWarning)) return;
    const confirmText = lang === 'ar' ? "اكتب 'مسح' للتأكيد النهائي" : "Type 'WIPE' to confirm final reset";
    const input = prompt(confirmText);
    if (input !== (lang === 'ar' ? "مسح" : "WIPE")) return;

    setResetting(true);
    try {
      const collections = ["users", "warehouses", "categories", "products", "safes", "sales", "purchases", "invoices", "transactions", "system_logs", "stock_transfers", "stock_movements", "sales_returns", "supplierPayments", "customerPayments", "returns", "fin_accounts", "fin_transactions", "held_sales", "customers", "suppliers", "expenses", "partners", "partner_transactions"];
      
      for (const coll of collections) {
        try {
          console.log(`Checking collection ${coll}...`);
          const q = await getDocs(collection(db, coll));
          console.log(`Found ${q.docs.length} docs in ${coll}. Deleting...`);
          const deletePromises = q.docs.map(d => deleteDoc(doc(db, coll, d.id)));
          await Promise.all(deletePromises);
          console.log(`Successfully cleared ${coll}.`);
        } catch (e) {
          console.warn(`Failed to clear collection ${coll}:`, e);
        }
      }
      
      alert(lang === 'ar' ? "تم مسح النظام بالكامل بنجاح" : "System fully reset successfully");
      window.location.reload();
    } catch (err) {
      console.error("System reset failed:", err);
      alert(lang === 'ar' ? "حدث خطأ أثناء مسح البيانات" : "Error resetting system");
    } finally {
      setResetting(false);
    }
  };

  const settingsNavGroups: {
    title: string;
    items: { id: typeof settingsTab; name: string; icon: React.ReactNode }[];
  }[] = [
    {
      title: lang === 'ar' ? 'الإدارة والشركاء' : 'Management',
      items: [
        { id: 'my_settings', name: lang === 'ar' ? 'إعدادات المستخدمين' : 'User Settings', icon: <UserIcon size={16} /> },
        { id: 'partners', name: lang === 'ar' ? 'إدارة الشركاء' : 'Partners', icon: <UsersIcon size={16} /> },
        { id: 'logs', name: lang === 'ar' ? 'سجل العمليات' : 'System Logs', icon: <History size={16} /> },
      ],
    },
    {
      title: lang === 'ar' ? 'النظام والهوية' : 'System & Branding',
      items: [
        { id: 'general', name: lang === 'ar' ? 'الإعدادات العامة' : 'General', icon: <Settings2 size={16} /> },
        { id: 'ident', name: lang === 'ar' ? 'هوية الشركة' : 'Identity', icon: <ImageIcon size={16} /> },
        { id: 'interface', name: lang === 'ar' ? 'واجهة النظام' : 'Interface', icon: <LayoutDashboard size={16} /> },
        { id: 'printers', name: lang === 'ar' ? 'الطابعات' : 'Printers', icon: <Printer size={16} /> },
      ],
    },
    {
      title: lang === 'ar' ? 'المحاسبة والمالية' : 'Accounting',
      items: [
        { id: 'fiscal', name: lang === 'ar' ? 'السنة المالية' : 'Fiscal Year', icon: <Calendar size={16} /> },
        { id: 'accounts', name: lang === 'ar' ? 'دليل الحسابات' : 'Chart of Accounts', icon: <BookOpen size={16} /> },
        { id: 'tax', name: lang === 'ar' ? 'إعدادات الضريبة' : 'VAT/Tax', icon: <Percent size={16} /> },
        { id: 'invoice', name: lang === 'ar' ? 'إعدادات الفواتير' : 'Invoice Settings', icon: <FileText size={16} /> },
      ],
    },
    {
      title: lang === 'ar' ? 'البيانات' : 'Data',
      items: [
        { id: 'backup', name: lang === 'ar' ? 'النسخ الاحتياطي' : 'Backup', icon: <Save size={16} /> },
      ],
    },
  ];
  const allSettingsTabs = settingsNavGroups.flatMap(g => g.items);

  return (
    <div className="flex flex-col lg:flex-row gap-4 lg:gap-6 items-start">
      {/* Mobile / Small Screen Horizontal Settings Nav */}
      <div className="lg:hidden flex items-center gap-1.5 p-1.5 bg-slate-100 rounded-2xl w-full overflow-x-auto scrollbar-hide border border-slate-200">
        {allSettingsTabs.map(tab => (
          <button
            key={tab.id}
            type="button"
            onClick={() => setSettingsTab(tab.id)}
            className={`px-3.5 py-2.5 rounded-xl text-xs font-bold whitespace-nowrap shrink-0 flex items-center gap-2 transition-colors ${
              settingsTab === tab.id
                ? 'bg-white text-indigo-700 shadow-sm'
                : 'text-slate-600 hover:bg-white/60'
            }`}
          >
            {tab.icon}
            <span>{tab.name}</span>
          </button>
        ))}
      </div>

      {/* Desktop & Tablet Sticky Vertical Settings Sidebar */}
      <aside className="hidden lg:flex flex-col w-64 xl:w-72 shrink-0 bg-white border border-slate-200 rounded-2xl p-3 lg:sticky lg:top-[85px] max-h-[calc(100dvh-105px)] overflow-y-auto pos-scrollbar">
        <div className="px-3 py-2.5 mb-2 border-b border-slate-100 flex items-center gap-2.5">
          <div className="w-8 h-8 rounded-xl bg-slate-900 text-white flex items-center justify-center shrink-0">
            <Settings size={16} />
          </div>
          <div className="min-w-0">
            <h2 className="text-sm font-bold text-slate-900 truncate">
              {lang === 'ar' ? 'الإعدادات' : 'Settings'}
            </h2>
            <p className="text-[11px] text-slate-500 truncate">
              {lang === 'ar' ? 'إدارة النظام والشركاء' : 'System & Partners'}
            </p>
          </div>
        </div>

        <nav className="space-y-4">
          {settingsNavGroups.map((group) => (
            <div key={group.title} className="space-y-1">
              <div className="px-3 text-[11px] font-bold text-slate-400">
                {group.title}
              </div>
              {group.items.map((tab) => {
                const active = settingsTab === tab.id;
                return (
                  <button
                    key={tab.id}
                    type="button"
                    onClick={() => setSettingsTab(tab.id)}
                    className={`w-full px-3 py-2.5 rounded-xl text-sm font-bold flex items-center gap-2.5 text-start transition-colors whitespace-nowrap ${
                      active
                        ? 'bg-slate-900 text-white'
                        : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900'
                    }`}
                  >
                    <span className={active ? 'text-white' : 'text-slate-400'}>
                      {tab.icon}
                    </span>
                    <span className="truncate flex-1">{tab.name}</span>
                  </button>
                );
              })}
            </div>
          ))}
        </nav>
      </aside>

      {/* Main Active Settings Content Pane */}
      <div className="flex-1 min-w-0 w-full space-y-6">

      {settingsTab === 'my_settings' && (
        <UserSettingsPanel
          lang={lang}
          currentUser={systemUser}
          allowUserSwitching={systemUser?.role === 'admin'}
          onSettingsSaved={onUserSettingsSaved}
          onError={(err, op, path) =>
            handleFirestoreError(err, op === "write" ? OperationType.WRITE : OperationType.GET, path)
          }
        />
      )}
      {settingsTab === 'partners' && (
        <PartnersManager
          lang={lang}
          currency={currency}
          company={{
            name: companyName || "SAM ERP",
            logo: currentLogo,
            logoTimestamp: imgTimestamp,
            phone,
            whatsapp,
            address,
            governorate,
            slogan,
          }}
          onLog={(action, details, entity) => addSystemLog(action, details, entity, systemUser || undefined)}
          onError={(err, op, path) =>
            handleFirestoreError(
              err,
              op === "write" ? OperationType.WRITE : op === "delete" ? OperationType.DELETE : OperationType.GET,
              path
            )
          }
        />
      )}
      {settingsTab === 'backup' && <BackupSettingsManager lang={lang}/>}
      {settingsTab === 'interface' && (
        <InterfaceSettingsManager 
          lang={lang} 
          currentAccent={accentColor} 
          onAccentChange={setAccentColor} 
        />
      )}

      {settingsTab === 'general' ? (
        <div className="space-y-4">
          <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
            <Card className="p-4">
              <h3 className="font-bold mb-4 flex items-center gap-2"><MapPin size={18}/> {lang === 'ar' ? "بيانات التواصل" : "Contact Details"}</h3>
              <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                <div className="space-y-1">
                  <label className="text-[10px] font-bold text-slate-500 uppercase">{lang === 'ar' ? "المحافظة" : "Governorate"}</label>
                  <input value={governorate} onChange={e => setGovernorate(e.target.value)} className="w-full p-3 border rounded-lg text-sm bg-slate-50 focus:bg-white transition-all font-bold" />
                </div>
                <div className="space-y-1">
                  <label className="text-[10px] font-bold text-slate-500 uppercase">{lang === 'ar' ? "العنوان" : "Address"}</label>
                  <input value={address} onChange={e => setAddress(e.target.value)} className="w-full p-3 border rounded-lg text-sm bg-slate-50 focus:bg-white transition-all font-bold" />
                </div>
                <div className="space-y-1">
                  <label className="text-[10px] font-bold text-slate-500 uppercase">{lang === 'ar' ? "رقم الهاتف" : "Phone"}</label>
                  <input value={phone} onChange={e => setPhone(e.target.value)} className="w-full p-3 border rounded-lg text-sm bg-slate-50 focus:bg-white transition-all font-bold" />
                </div>
                <div className="space-y-1">
                  <label className="text-[10px] font-bold text-slate-500 uppercase">{lang === 'ar' ? "واتس اب" : "WhatsApp"}</label>
                  <input value={whatsapp} onChange={e => setWhatsapp(e.target.value)} className="w-full p-3 border rounded-lg text-sm bg-slate-50 focus:bg-white transition-all font-bold" />
                </div>
              </div>
            </Card>

            <Card className="p-4">
              <div className="flex justify-between items-center mb-4">
                <h3 className="font-bold flex items-center gap-2"><DollarSign size={18}/> {lang === 'ar' ? "خصائص مالية" : "Finance Settings"}</h3>
              </div>
              <div className="space-y-4">
                <div className="space-y-1">
                  <label className="text-[10px] font-bold text-slate-500 uppercase">{lang === 'ar' ? "العملة الافتراضية" : "Default Currency"}</label>
                  <select value={currency} onChange={e => setCurrency(e.target.value)} className="w-full p-3 border rounded-lg text-sm bg-slate-50 font-black">
                    <option value="EGP">EGP</option>
                    <option value="USD">USD</option>
                    <option value="SAR">SAR</option>
                    <option value="AED">AED</option>
                  </select>
                </div>
                <button 
                  onClick={handleSaveSettings}
                  disabled={savingSettings}
                  className="w-full bg-indigo-600 text-white p-3 rounded-lg text-sm font-black shadow-md hover:bg-safe transition-all disabled:opacity-50 flex items-center justify-center gap-2"
                >
                  {savingSettings ? <div className="w-3 h-3 border-2 border-white border-t-transparent rounded-full animate-spin"></div> : <Save size={16}/>}
                  {t.save}
                </button>
              </div>
            </Card>
          </div>

          <div className="grid grid-cols-1 gap-4">
            <SafesManager lang={lang} />
          </div>

          <Card className="p-4 border-2 border-red-200 bg-red-50/30">
            <h3 className="font-bold mb-2 text-red-600 flex items-center gap-2">
              <HelpCircle size={18} />
              {t.resetSystem}
            </h3>
            <p className="text-sm text-red-500 mb-4">{t.resetWarning}</p>
            <button 
              onClick={handleSystemReset}
              disabled={resetting}
              className={`px-6 py-2 rounded-lg font-black text-white transition-all ${resetting ? 'bg-slate-400' : 'bg-red-600 hover:bg-red-700 shadow-lg'}`}
            >
              {resetting ? (lang === 'ar' ? "جاري المسح..." : "Wiping...") : t.resetSystem}
            </button>
          </Card>
        </div>
      ) : settingsTab === 'ident' ? (
        <Card className="p-6 border-none shadow-xl bg-white rounded-[2rem] max-w-2xl mx-auto">
             <h3 className="text-2xl font-black text-slate-800 mb-8 flex items-center gap-3">
               <ImageIcon size={28} className="text-indigo-500"/>
               {lang === 'ar' ? 'هوية الشركة والشعار' : 'Company Branding'}
             </h3>
             <div className="space-y-8">
                <div className="flex flex-col md:flex-row gap-10 items-center">
                   <div className="relative group">
                      <div className="w-48 h-48 rounded-[2rem] border-4 border-slate-50 bg-slate-50 flex items-center justify-center overflow-hidden shadow-inner group-hover:border-indigo-100 transition-all">
                        {previewUrl ? (
                           <img src={previewUrl} className="w-full h-full object-contain p-4 bg-white" />
                        ) : currentLogo ? (
                           <img src={getLogoSrc(currentLogo, imgTimestamp)} className="w-full h-full object-contain p-4 bg-white" />
                        ) : (
                           <Building2 size={64} className="text-slate-200" />
                        )}
                      </div>
                      <label className="absolute -bottom-4 left-1/2 -translate-x-1/2 p-4 bg-indigo-600 text-white rounded-2xl shadow-xl cursor-pointer hover:bg-indigo-700 transition-all hover:scale-110">
                         <UploadIcon size={20}/>
                         <input type="file" className="hidden" accept="image/*" onChange={handleFileChange} />
                      </label>
                   </div>
                   <div className="flex-1 space-y-6 w-full">
                      <div className="space-y-2">
                        <label className="text-[10px] font-black uppercase text-slate-400 tracking-widest px-2">{lang === 'ar' ? 'اسم المنشأة' : 'Company Name'}</label>
                        <input value={companyName} onChange={e => setCompanyName(e.target.value)} className="w-full p-4 bg-slate-50 border-none rounded-2xl focus:ring-2 focus:ring-indigo-100 outline-none transition-all font-black text-xl" />
                      </div>
                      <div className="space-y-2">
                        <label className="text-[10px] font-black uppercase text-slate-400 tracking-widest px-2">{lang === 'ar' ? 'شعار النظام (Slogan)' : 'System Slogan'}</label>
                        <input value={slogan} onChange={e => setSlogan(e.target.value)} className="w-full p-4 bg-slate-50 border-none rounded-2xl focus:ring-2 focus:ring-indigo-100 outline-none transition-all font-bold" placeholder={lang === 'ar' ? "مثال: حلول ذكية لنمو أسرع" : "Ex: Smart solutions for faster growth"} />
                      </div>
                      <button 
                        onClick={handleSaveSettings}
                        disabled={savingSettings}
                        className="w-full p-5 bg-indigo-600 text-white rounded-2xl font-black shadow-xl hover:bg-indigo-700 transition-all flex items-center justify-center gap-2 uppercase disabled:opacity-50"
                      >
                        {savingSettings ? <div className="w-4 h-4 border-2 border-white border-t-transparent rounded-full animate-spin"></div> : <Save size={18}/>}
                        {lang === 'ar' ? 'حفظ إعدادات الهوية' : 'Save Identity Settings'}
                      </button>

                      {selectedFile && (
                        <button 
                          onClick={handleSaveLogo}
                          disabled={uploading}
                          className="w-full p-4 bg-emerald-500 text-white rounded-2xl font-black shadow-lg hover:bg-emerald-600 transition-all flex items-center justify-center gap-2 uppercase disabled:opacity-50 mt-2"
                        >
                          {uploading ? <div className="w-4 h-4 border-2 border-white border-t-transparent rounded-full animate-spin"></div> : <UploadIcon size={18}/>}
                          {lang === 'ar' ? 'رفع الشعار الجديد' : 'Upload New Logo'}
                        </button>
                      )}
                   </div>
                </div>
             </div>
        </Card>
      ) : settingsTab === 'printers' ? (
        <div className="space-y-6">
           <div className="flex justify-between items-center mb-4">
              <h3 className="font-black text-slate-800 uppercase tracking-widest text-xs flex items-center gap-2">
                <Printer size={16} className="text-indigo-500"/>
                {lang === 'ar' ? 'أجهزة الطباعة' : 'Manage Printers'}
              </h3>
              <button 
                onClick={handleAddPrinter}
                className="px-5 py-2.5 bg-indigo-600 text-white rounded-2xl text-[10px] font-black uppercase hover:bg-indigo-700 transition-all flex items-center gap-2 shadow-lg shadow-indigo-100"
              >
                <Plus size={16}/> {lang === 'ar' ? 'إضافة طابعة' : 'Add Printer'}
              </button>
           </div>
           <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
              {printers.map(printer => (
                 <Card key={printer.id} className="p-6 border-2 border-slate-50 shadow-sm rounded-3xl group relative hover:border-indigo-100 transition-all">
                    <div className="flex justify-between items-start mb-6">
                       <div className="p-3 bg-slate-50 rounded-2xl text-slate-400 group-hover:bg-indigo-50 group-hover:text-indigo-600 transition-all shadow-sm">
                          <Printer size={28}/>
                       </div>
                       <button onClick={() => handleRemovePrinter(printer.id)} className="p-2 text-rose-500 hover:bg-rose-50 rounded-xl transition-all">
                          <Trash2 size={16}/>
                       </button>
                    </div>
                    <div className="space-y-4">
                       <input value={printer.name} onChange={e => handleUpdatePrinter(printer.id, 'name', e.target.value)} className="w-full text-base font-black text-slate-800 bg-transparent border-none outline-none focus:text-indigo-600 transition-all" placeholder="Alias"/>
                       <div className="grid grid-cols-2 gap-3">
                          <select value={printer.type} onChange={e => handleUpdatePrinter(printer.id, 'type', e.target.value)} className="p-2 bg-slate-100 border-none rounded-xl text-[9px] font-black uppercase text-slate-600 outline-none">
                            <option value="80mm">80mm</option>
                            <option value="58mm">58mm</option>
                            <option value="A4">A4</option>
                          </select>
                          <select value={printer.connection} onChange={e => handleUpdatePrinter(printer.id, 'connection', e.target.value)} className="p-2 bg-slate-100 border-none rounded-xl text-[9px] font-black uppercase text-slate-600 outline-none">
                            <option value="usb">USB</option>
                            <option value="lan">LAN</option>
                            <option value="bluetooth">BT</option>
                          </select>
                       </div>
                    </div>
                 </Card>
              ))}
              {printers.length === 0 && (
                <div className="col-span-full py-16 flex flex-col items-center justify-center bg-slate-50/50 border-2 border-dashed border-slate-200 rounded-[2rem] text-slate-400">
                    <Printer size={64} className="mb-4 opacity-10"/>
                    <p className="text-xs font-black uppercase tracking-[0.2em]">{lang === 'ar' ? 'بانتظار إضافة طابعة' : 'No printers'}</p>
                </div>
              )}
           </div>
           {printers.length > 0 && (
             <div className="flex justify-end pt-6">
                 <button onClick={handleSaveSettings} className="px-10 py-4 bg-emerald-600 text-white rounded-2xl font-black shadow-xl shadow-emerald-50 hover:bg-emerald-700 transition-all uppercase text-xs flex items-center gap-2">
                    <Check size={18}/> {lang === 'ar' ? 'حفظ الإعدادات' : 'Save Config'}
                 </button>
             </div>
           )}
        </div>
      ) : settingsTab === 'logs' ? (
        <Card className="p-0 border-none shadow-xl rounded-[2rem] overflow-hidden bg-white">
             <div className="p-8 border-b flex justify-between items-center bg-white sticky top-0 z-10">
                <div>
                  <h3 className="font-black text-slate-800 uppercase tracking-widest text-xs flex items-center gap-2 mb-1">
                    <History size={16} className="text-indigo-500"/>
                    {lang === 'ar' ? 'سجل العمليات والتحركات' : 'Security Audit Log'}
                  </h3>
                  <p className="text-[10px] font-bold text-slate-400 uppercase">{lang === 'ar' ? 'آخر 100 عملية مسجلة' : 'Displaying last 100 system events'}</p>
                </div>
             </div>
             
             <div className="max-h-[600px] overflow-x-auto overflow-y-auto pos-scrollbar">
                <table className="w-full text-sm text-left rtl:text-right border-collapse">
                   <thead className="bg-slate-50 text-slate-400 font-black uppercase text-[10px] tracking-widest sticky top-0 z-10 shadow-sm border-b">
                      <tr>
                         <th className="p-4 sm:p-6">{lang === 'ar' ? 'الوقت' : 'Time'}</th>
                         <th className="p-4 sm:p-6">{lang === 'ar' ? 'المستخدم' : 'Operator'}</th>
                         <th className="p-4 sm:p-6">{lang === 'ar' ? 'الإجراء' : 'Event'}</th>
                         <th className="p-4 sm:p-6">{lang === 'ar' ? 'التفاصيل' : 'Context'}</th>
                      </tr>
                   </thead>
                   <tbody className="divide-y divide-slate-100">
                      {systemLogs.slice(0, 100).map(log => (
                        <tr key={log.id} className="hover:bg-indigo-50/30 transition-all text-slate-600 group">
                           <td className="p-4 sm:p-6 font-mono text-[9px] text-slate-400 group-hover:text-indigo-600 whitespace-nowrap">
                              {log.timestamp?.seconds ? new Date(log.timestamp.seconds * 1000).toLocaleString() : '...'}
                           </td>
                           <td className="p-4 sm:p-6">
                              <div className="flex items-center gap-2">
                                 <div className="w-7 h-7 rounded-lg bg-slate-100 text-slate-500 group-hover:bg-indigo-100 group-hover:text-indigo-600 flex items-center justify-center text-[10px] font-black transition-all shadow-sm shrink-0">
                                    {log.username?.charAt(0).toUpperCase()}
                                 </div>
                                 <span className="font-black text-xs text-slate-700 tracking-tight">{log.username}</span>
                              </div>
                           </td>
                           <td className="p-4 sm:p-6">
                              <span className="px-3 py-1 bg-slate-100 text-slate-400 group-hover:bg-white group-hover:text-indigo-600 group-hover:shadow-sm rounded-lg text-[9px] font-black uppercase tracking-widest transition-all whitespace-nowrap">
                                 {log.action}
                              </span>
                           </td>
                           <td className="p-4 sm:p-6 text-xs font-semibold text-slate-400 group-hover:text-slate-600 transition-all">
                              {log.details || '---'}
                           </td>
                        </tr>
                      ))}
                      {systemLogs.length === 0 && (
                        <tr>
                           <td colSpan={4} className="p-20 text-center text-slate-300 font-black uppercase text-[10px] tracking-[0.3em]">
                              <Box size={48} className="mx-auto mb-4 opacity-10"/>
                              {lang === 'ar' ? 'السجل فارغ حالياً' : 'No logs found'}
                           </td>
                        </tr>
                      )}
                   </tbody>
                </table>
             </div>
        </Card>
      ) : (
        <Card className="p-12 text-center text-slate-400 rounded-[2rem] border-2 border-dashed">
           <p className="text-xs font-black uppercase tracking-widest">{lang === 'ar' ? 'اختر تبويب للمتابعة' : 'Select a tab to continue'}</p>
        </Card>
      )}
      {settingsTab === 'fiscal' && (
        <Card className="p-5 sm:p-8 border-none shadow-xl bg-white rounded-[2rem] max-w-4xl mx-auto space-y-6 sm:space-y-8">
          <h3 className="text-xl sm:text-2xl font-black text-slate-800 flex items-center gap-3">
             <Calendar size={24} className="text-indigo-500 shrink-0"/>
             {lang === 'ar' ? 'إعدادات السنة المالية' : 'Fiscal Year Settings'}
          </h3>
          <form onSubmit={e => { e.preventDefault(); alert("To be implemented: Fiscal Year Management"); }} className="grid grid-cols-1 md:grid-cols-2 gap-4">
            <input type="text" placeholder={lang === 'ar' ? 'اسم السنة المالية' : 'Fiscal Year Name'} className="p-3 bg-slate-50 border-none rounded-xl font-bold"/>
            <input type="date" className="p-3 bg-slate-50 border-none rounded-xl font-bold"/>
            <input type="date" className="p-3 bg-slate-50 border-none rounded-xl font-bold"/>
            <button type="submit" className="md:col-span-2 p-4 bg-indigo-600 text-white rounded-xl font-black uppercase tracking-widest">{lang === 'ar' ? 'حفظ إعدادات السنة المالية' : 'Save Fiscal Year'}</button>
          </form>
        </Card>
      )}
      {settingsTab === 'accounts' && (
        <Card className="p-5 sm:p-8 border-none shadow-xl bg-white rounded-[2rem] max-w-4xl mx-auto space-y-6 sm:space-y-8">
          <h3 className="text-xl sm:text-2xl font-black text-slate-800 flex items-center gap-3">
             <BookOpen size={24} className="text-indigo-500 shrink-0"/>
             {lang === 'ar' ? 'دليل الحسابات' : 'Chart of Accounts'}
          </h3>
          <form onSubmit={async (e) => {
            e.preventDefault();
            // TODO: Implement accounting structure management
            alert("To be implemented: Account Management");
          }} className="grid grid-cols-1 md:grid-cols-2 gap-4">
             <input type="text" placeholder={lang === 'ar' ? 'كود الحساب' : 'Account Code'} className="p-3 bg-slate-50 border-none rounded-xl font-bold"/>
             <input type="text" placeholder={lang === 'ar' ? 'اسم الحساب' : 'Account Name'} className="p-3 bg-slate-50 border-none rounded-xl font-bold"/>
             <select className="p-3 bg-slate-50 border-none rounded-xl font-bold md:col-span-2">
               <option value="assets">{lang === 'ar' ? 'أصول' : 'Assets'}</option>
               <option value="liabilities">{lang === 'ar' ? 'خصوم' : 'Liabilities'}</option>
               <option value="revenue">{lang === 'ar' ? 'إيرادات' : 'Revenue'}</option>
               <option value="expenses">{lang === 'ar' ? 'مصروفات' : 'Expenses'}</option>
             </select>
             <button type="submit" className="md:col-span-2 p-4 bg-indigo-600 text-white rounded-xl font-black uppercase tracking-widest">{lang === 'ar' ? 'إضافة حساب' : 'Add Account'}</button>
          </form>
        </Card>
      )}
      {settingsTab === 'tax' && (
        <Card className="p-5 sm:p-8 border-none shadow-xl bg-white rounded-[2rem] max-w-4xl mx-auto space-y-6 sm:space-y-8">
          <h3 className="text-xl sm:text-2xl font-black text-slate-800 flex items-center gap-3">
             <Percent size={24} className="text-indigo-500 shrink-0"/>
             {lang === 'ar' ? 'إعدادات الضريبة' : 'Tax Settings'}
          </h3>
          <form onSubmit={e => { e.preventDefault(); alert("To be implemented: Tax Management"); }} className="grid grid-cols-1 md:grid-cols-2 gap-4">
            <label className="flex items-center gap-3 font-bold"><input type="checkbox"/> {lang === 'ar' ? 'تفعيل الضريبة' : 'Enable Tax'}</label>
            <input type="number" placeholder={lang === 'ar' ? 'نسبة الضريبه (%)' : 'Tax Rate (%)'} className="p-3 bg-slate-50 border-none rounded-xl font-bold"/>
            <button type="submit" className="md:col-span-2 p-4 bg-indigo-600 text-white rounded-xl font-black uppercase tracking-widest">{lang === 'ar' ? 'حفظ إعدادات الضريبة' : 'Save Tax Settings'}</button>
          </form>
        </Card>
      )}
      {settingsTab === 'invoice' && (
        <Card className="p-8 border-none shadow-xl bg-white rounded-[2rem] max-w-4xl mx-auto space-y-8">
           <h3 className="text-2xl font-black text-slate-800 flex items-center gap-3">
             <FileText size={28} className="text-indigo-500"/>
             {lang === 'ar' ? 'إعدادات الفواتير والمستندات' : 'Invoice & Document Settings'}
           </h3>
           
           <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
              <div className="space-y-4">
                 <h4 className="text-sm font-black text-slate-500 uppercase tracking-widest">{lang === 'ar' ? 'تسلسل المستندات' : 'Document Numbering'}</h4>
                 <div className="grid grid-cols-2 gap-4">
                    {['sales', 'purchases', 'receipts', 'payments'].map(type => (
                      <div key={type} className="space-y-1">
                        <label className="text-[10px] font-black uppercase text-slate-400">{lang === 'ar' ? type === 'sales' ? 'مبيعات' : type === 'purchases' ? 'مشتريات' : type === 'receipts' ? 'قبض' : 'صرف' : type}</label>
                        <input type="number" 
                          value={invoiceSettings.sequences?.[type] || 1} 
                          onChange={e => setInvoiceSettings((prev: any) => ({...prev, sequences: {...prev.sequences, [type]: parseInt(e.target.value) || 1}}))}
                          className="w-full p-3 bg-slate-50 border-none rounded-xl font-bold"
                        />
                      </div>
                    ))}
                 </div>
              </div>

              <div className="space-y-4">
                 <h4 className="text-sm font-black text-slate-500 uppercase tracking-widest">{lang === 'ar' ? 'البنود والشروط' : 'Terms & Conditions'}</h4>
                 <textarea 
                    value={invoiceSettings.termsAndConditions || ''}
                    onChange={e => setInvoiceSettings((prev: any) => ({...prev, termsAndConditions: e.target.value}))}
                    className="w-full p-4 bg-slate-50 border-none rounded-xl h-32 font-medium text-sm"
                    placeholder={lang === 'ar' ? 'أضف البنود والشروط...' : 'Add terms and conditions...'}
                 />
              </div>
           </div>
           
           <button 
              onClick={handleSaveInvoiceSettings}
              disabled={savingSettings}
              className="w-full p-5 bg-indigo-600 text-white rounded-2xl font-black shadow-xl hover:bg-black transition-all uppercase disabled:opacity-50"
           >
             {savingSettings ? (lang === 'ar' ? "جاري الحفظ..." : "Saving...") : (lang === 'ar' ? 'حفظ إعدادات الفواتير' : 'Save Invoice Settings')}
           </button>
        </Card>
      )}
      </div>
    </div>
  );
});

const InventoryView = memo(({ lang, onManageTab }: { lang: 'ar' | 'en', onManageTab?: (tab: string) => void }) => {
  const [tab, setTab] = useState<'products' | 'warehouses' | 'categories' | 'transfers' | 'adjustments' | 'movements'>('products');
  const [products, setProducts] = useState<any[]>([]);

  useEffect(() => {
    const unsub = onSnapshot(collection(db, "products"), snap => {
      setProducts(snap.docs.map(d => ({id: d.id, ...d.data()})));
    });
    return () => unsub();
  }, []);

  const totalPurchaseValue = products.reduce((sum, p) => sum + ((p.purchasePrice || 0) * (p.quantity || 0)), 0);
  const totalSellingValue = products.reduce((sum, p) => sum + ((p.sellingPrice || 0) * (p.quantity || 0)), 0);
  const lowStockItems = products.filter(p => p.quantity < 5).length;

  return (
    <div className="space-y-6 animate-in fade-in duration-500">
      {/* GLOBAL STATS BOX */}
      <div className="grid grid-cols-2 md:grid-cols-4 gap-3 sm:gap-4">
        <div className="bg-white p-3.5 sm:p-4 rounded-2xl border-2 border-indigo-50 shadow-sm flex items-center gap-3 sm:gap-4 min-w-0">
           <div className="p-2.5 sm:p-3 bg-indigo-50 text-indigo-600 rounded-xl shrink-0">
             <Package size={22}/>
           </div>
           <div className="min-w-0">
             <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest leading-none truncate">{lang === 'ar' ? 'إجمالي الأصناف' : 'Total SKUs'}</p>
             <p className="text-lg sm:text-xl font-black font-mono tabular-nums text-slate-800 mt-1">{products.length}</p>
           </div>
        </div>
        <div className="bg-white p-3.5 sm:p-4 rounded-2xl border-2 border-rose-50 shadow-sm flex items-center gap-3 sm:gap-4 min-w-0">
           <div className={`p-2.5 sm:p-3 rounded-xl shrink-0 ${lowStockItems > 0 ? 'bg-rose-50 text-rose-600 animate-pulse' : 'bg-slate-50 text-slate-400'}`}>
             <Bell size={22}/>
           </div>
           <div className="min-w-0">
             <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest leading-none truncate">{lang === 'ar' ? 'نواقص (أقل من ٥)' : 'Low Stock Alert'}</p>
             <p className={`text-lg sm:text-xl font-black font-mono tabular-nums mt-1 ${lowStockItems > 0 ? 'text-rose-600' : 'text-slate-800'}`}>{lowStockItems}</p>
           </div>
        </div>
        <div className="bg-white p-3.5 sm:p-4 rounded-2xl border-2 border-emerald-50 shadow-sm flex items-center gap-3 sm:gap-4 min-w-0">
           <div className="p-2.5 sm:p-3 bg-emerald-50 text-emerald-600 rounded-xl shrink-0">
             <DollarSign size={22}/>
           </div>
           <div className="min-w-0">
             <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest leading-none truncate">{lang === 'ar' ? 'قيمة المخزون (بيع)' : 'Stock Value (Retail)'}</p>
             <p className="text-lg sm:text-xl font-black font-mono tabular-nums text-emerald-600 mt-1 truncate">{totalSellingValue.toLocaleString()}</p>
           </div>
        </div>
        <div className="bg-white p-3.5 sm:p-4 rounded-2xl border-2 border-slate-50 shadow-sm flex items-center gap-3 sm:gap-4 min-w-0">
           <div className="p-2.5 sm:p-3 bg-slate-50 text-slate-600 rounded-xl shrink-0">
             <TrendingUp size={22}/>
           </div>
           <div className="min-w-0">
             <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest leading-none truncate">{lang === 'ar' ? 'القيمة المتوقعة (ربح)' : 'Expected Profit'}</p>
             <p className="text-lg sm:text-xl font-black font-mono tabular-nums text-slate-800 mt-1 truncate">{(totalSellingValue - totalPurchaseValue).toLocaleString()}</p>
           </div>
        </div>
      </div>

      <div className="flex bg-white p-1 rounded-xl shadow-md border-2 border-indigo-50 gap-1 w-full lg:w-fit overflow-x-auto pos-scrollbar">
        <button 
          id="tab-products"
          onClick={() => { console.log("Tab: products"); setTab('products'); }}
          className={`px-4 sm:px-6 py-2.5 rounded-lg text-xs font-black transition-all uppercase tracking-tight whitespace-nowrap ${tab === 'products' ? 'bg-indigo-600 text-white shadow-lg' : 'text-slate-600 hover:bg-slate-50'}`}
        >
          {lang === 'ar' ? 'الأصناف' : 'Products'}
        </button>
        <button 
          id="tab-warehouses"
          onClick={() => { console.log("Tab: warehouses"); setTab('warehouses'); }}
          className={`px-4 sm:px-6 py-2.5 rounded-lg text-xs font-black transition-all uppercase tracking-tight whitespace-nowrap ${tab === 'warehouses' ? 'bg-indigo-600 text-white shadow-lg' : 'text-slate-600 hover:bg-slate-50'}`}
        >
          {lang === 'ar' ? 'المخازن' : 'Warehouses'}
        </button>
        <button 
          id="tab-categories"
          onClick={() => { console.log("Tab: categories"); setTab('categories'); }}
          className={`px-4 sm:px-6 py-2.5 rounded-lg text-xs font-black transition-all uppercase tracking-tight whitespace-nowrap ${tab === 'categories' ? 'bg-indigo-600 text-white shadow-lg' : 'text-slate-600 hover:bg-slate-50'}`}
        >
          {lang === 'ar' ? 'الأقسام' : 'Categories'}
        </button>
        <button 
          id="tab-transfers"
          onClick={() => { console.log("Tab: transfers"); setTab('transfers'); }}
          className={`px-4 sm:px-6 py-2.5 rounded-lg text-xs font-black transition-all uppercase tracking-tight whitespace-nowrap ${tab === 'transfers' ? 'bg-indigo-600 text-white shadow-lg' : 'text-slate-600 hover:bg-slate-50'}`}
        >
          {lang === 'ar' ? 'تحويلات مخزنية' : 'Stock Transfers'}
        </button>
        <button 
          id="tab-adjustments"
          onClick={() => { console.log("Tab: adjustments"); setTab('adjustments'); }}
          className={`px-4 sm:px-6 py-2.5 rounded-lg text-xs font-black transition-all uppercase tracking-tight whitespace-nowrap ${tab === 'adjustments' ? 'bg-indigo-600 text-white shadow-lg' : 'text-slate-600 hover:bg-slate-50'}`}
        >
          {lang === 'ar' ? 'تعديل أرصدة' : 'Stock Adjustment'}
        </button>
        <button 
          id="tab-movements"
          onClick={() => { console.log("Tab: movements"); setTab('movements'); }}
          className={`px-4 sm:px-6 py-2.5 rounded-lg text-xs font-black transition-all uppercase tracking-tight whitespace-nowrap ${tab === 'movements' ? 'bg-indigo-600 text-white shadow-lg' : 'text-slate-600 hover:bg-slate-50'}`}
        >
          {lang === 'ar' ? 'سجل الحركات' : 'Movement Log'}
        </button>
      </div>

      {tab === 'products' && <ProductsManager lang={lang} onManageTab={(t) => setTab(t as any)} />}
      {tab === 'warehouses' && <WarehousesManager lang={lang} />}
      {tab === 'categories' && <CategoriesManager lang={lang} />}
      {tab === 'transfers' && <StockTransferManager lang={lang} />}
      {tab === 'adjustments' && <StockAdjustmentManager lang={lang} />}
      {tab === 'movements' && <StockMovementLog lang={lang} />}
    </div>
  );
});

const StockTransferManager = memo(({ lang }: { lang: 'ar' | 'en' }) => {
  const [products, setProducts] = useState<any[]>([]);
  const [warehouses, setWarehouses] = useState<any[]>([]);
  const [transfers, setTransfers] = useState<any[]>([]);
  
  const [fromWh, setFromWh] = useState("");
  const [toWh, setToWh] = useState("");
  const [selectedProdId, setSelectedProdId] = useState("");
  const [qty, setQty] = useState("");
  const [loading, setLoading] = useState(false);

  useEffect(() => {
    const unsubP = onSnapshot(collection(db, "products"), snap => setProducts(snap.docs.map(d => ({id: d.id, ...d.data()}))));
    const unsubW = onSnapshot(collection(db, "warehouses"), snap => setWarehouses(snap.docs.map(d => ({id: d.id, ...d.data()}))));
    const unsubT = onSnapshot(query(collection(db, "stock_transfers"), orderBy("createdAt", "desc")), snap => setTransfers(snap.docs.map(d => ({id: d.id, ...d.data()}))));
    return () => { unsubP(); unsubW(); unsubT(); };
  }, []);

  const handleTransfer = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!fromWh || !toWh || !selectedProdId || !qty) return;
    if (fromWh === toWh) {
      alert(lang === 'ar' ? "لا يمكن التحويل لنفس المخزن" : "Cannot transfer to the same warehouse");
      return;
    }

    const sourceProd = products.find(p => p.id === selectedProdId);
    if (!sourceProd) return;
    
    const qtyVal = parseInt(qty);
    if (qtyVal > sourceProd.quantity) {
      alert(lang === 'ar' ? "الكمية المطلوبة أكبر من المتاحة" : "Insufficient stock in source warehouse");
      return;
    }

    setLoading(true);
    try {
      // 1. Decrease source
      await updateDoc(doc(db, "products", selectedProdId), {
        quantity: sourceProd.quantity - qtyVal,
        updatedAt: serverTimestamp()
      });

      // 2. Increase or Create Target
      const targetWh = warehouses.find(w => w.id === toWh);
      const existingInTarget = products.find(p => p.warehouseId === toWh && p.name === sourceProd.name && (p.barcode === sourceProd.barcode || p.code === sourceProd.code));
      
      if (existingInTarget) {
        await updateDoc(doc(db, "products", existingInTarget.id), {
          quantity: existingInTarget.quantity + qtyVal,
          updatedAt: serverTimestamp()
        });
      } else {
        await addDoc(collection(db, "products"), {
          ...sourceProd,
          id: undefined, // remove old id
          quantity: qtyVal,
          warehouseId: toWh,
          warehouseName: targetWh?.name || "",
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp()
        });
      }

      // 3. Record transfer
      const transferData = {
        productName: sourceProd.name,
        productId: selectedProdId,
        fromWhId: fromWh,
        fromWhName: warehouses.find(w => w.id === fromWh)?.name || "",
        toWhId: toWh,
        toWhName: targetWh?.name || "",
        quantity: qtyVal,
        createdAt: serverTimestamp()
      };
      await addDoc(collection(db, "stock_transfers"), transferData);

      // Unified Movement Log
      await addDoc(collection(db, "stock_movements"), {
        productId: selectedProdId,
        productName: sourceProd.name,
        fromWarehouseId: fromWh,
        fromWarehouseName: transferData.fromWhName,
        toWarehouseId: toWh,
        toWarehouseName: transferData.toWhName,
        quantity: qtyVal,
        type: 'transfer',
        createdAt: serverTimestamp()
      });

      setQty("");
      setSelectedProdId("");
      alert(lang === 'ar' ? "تم التحويل بنجاح" : "Transfer completed successfully");
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, "stock_transfers");
    } finally {
      setLoading(false);
    }
  };

  const whProducts = products.filter(p => p.warehouseId === fromWh);

  return (
    <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
      <Card className="p-5 sm:p-6 lg:col-span-1 border-2 border-indigo-50 rounded-2xl shadow-lg">
        <h3 className="font-black text-xl text-indigo-800 mb-6 flex items-center gap-2">
          <RefreshCcw size={24}/> {lang === 'ar' ? 'تحويل مخزني جديد' : 'New Stock Transfer'}
        </h3>
        <form onSubmit={handleTransfer} className="space-y-4">
          <div className="space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'من مخزن' : 'From Warehouse'}</label>
            <select value={fromWh} onChange={e => setFromWh(e.target.value)} className="w-full p-3 border rounded-xl bg-slate-50 text-sm font-bold focus:ring-4 focus:ring-indigo-100 outline-none transition-all">
              <option value="">-- {lang === 'ar' ? 'اختر المخزن' : 'Select'} --</option>
              {warehouses.map(w => <option key={w.id} value={w.id}>{w.name}</option>)}
            </select>
          </div>
          <div className="space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'الصنف' : 'Product'}</label>
            <select disabled={!fromWh} value={selectedProdId} onChange={e => setSelectedProdId(e.target.value)} className="w-full p-3 border rounded-xl bg-slate-50 text-sm font-bold focus:ring-4 focus:ring-indigo-100 outline-none transition-all disabled:opacity-50">
              <option value="">-- {lang === 'ar' ? 'اختر الصنف' : 'Select Product'} --</option>
              {whProducts.map(p => <option key={p.id} value={p.id}>{p.name} ({p.quantity})</option>)}
            </select>
          </div>
          <div className="space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'إلى مخزن' : 'To Warehouse'}</label>
            <select value={toWh} onChange={e => setToWh(e.target.value)} className="w-full p-3 border rounded-xl bg-slate-50 text-sm font-bold focus:ring-4 focus:ring-indigo-100 outline-none transition-all">
              <option value="">-- {lang === 'ar' ? 'اختر المخزن' : 'Select'} --</option>
              {warehouses.filter(w => w.id !== fromWh).map(w => <option key={w.id} value={w.id}>{w.name}</option>)}
            </select>
          </div>
          <div className="space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'الكمية المحولة' : 'Transfer Quantity'}</label>
            <input 
              type="number" 
              required 
              min="1" 
              value={qty} 
              onChange={e => setQty(e.target.value)} 
              className="w-full p-3 border rounded-xl bg-slate-50 text-sm font-black focus:ring-4 focus:ring-indigo-100 outline-none transition-all"
            />
          </div>
          <button 
            disabled={loading} 
            type="submit" 
            className="w-full bg-indigo-600 text-white p-4 rounded-xl text-sm font-black shadow-lg shadow-indigo-100 uppercase tracking-tight hover:bg-indigo-700 transition-all active:scale-[0.98] disabled:opacity-50 flex items-center justify-center gap-2"
          >
            {loading ? <RefreshCcw className="animate-spin" size={18}/> : <Check size={18}/>}
            {lang === 'ar' ? 'تأكيد التحويل' : 'Confirm Transfer'}
          </button>
        </form>
      </Card>

      <Card className="p-5 sm:p-6 lg:col-span-2 border-2 border-slate-50 rounded-2xl shadow-lg">
        <h3 className="font-black text-xl text-slate-800 mb-6 flex items-center gap-2">
          <FileText size={24} className="text-slate-400"/> {lang === 'ar' ? 'تاريخ التحويلات' : 'Transfer History'}
        </h3>
        <div className="overflow-x-auto">
          <table className="w-full text-sm text-left rtl:text-right">
            <thead className="bg-slate-50 text-slate-400 uppercase text-[9px] font-black tracking-widest border-b">
              <tr>
                <th className="px-4 py-4">{lang === 'ar' ? 'التاريخ' : 'Date'}</th>
                <th className="px-4 py-4">{lang === 'ar' ? 'الصنف' : 'Product'}</th>
                <th className="px-4 py-4">{lang === 'ar' ? 'من' : 'From'}</th>
                <th className="px-4 py-4">{lang === 'ar' ? 'إلى' : 'To'}</th>
                <th className="px-4 py-4">{lang === 'ar' ? 'الكمية' : 'Qty'}</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-50">
              {transfers.map(t => (
                <tr key={t.id} className="hover:bg-slate-50/50 transition-colors">
                  <td className="px-4 py-4 text-slate-400 font-mono text-[10px]">
                    {t.createdAt?.seconds ? new Date(t.createdAt.seconds * 1000).toLocaleDateString() : '...'}
                  </td>
                  <td className="px-4 py-4 font-bold text-slate-800">{t.productName}</td>
                  <td className="px-4 py-4"><span className="bg-rose-50 text-rose-600 px-2 py-0.5 rounded-lg text-[10px] font-black uppercase">{t.fromWhName}</span></td>
                  <td className="px-4 py-4"><span className="bg-emerald-50 text-emerald-600 px-2 py-0.5 rounded-lg text-[10px] font-black uppercase">{t.toWhName}</span></td>
                  <td className="px-4 py-4 font-black">{t.quantity}</td>
                </tr>
              ))}
              {transfers.length === 0 && (
                <tr>
                  <td colSpan={5} className="py-20 text-center text-slate-300 italic text-xs uppercase tracking-widest">
                    {lang === 'ar' ? 'لا يوجد سجل تحويلات' : 'No transfers recorded'}
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </Card>
    </div>
  );
});

const StockAdjustmentManager = memo(({ lang }: { lang: 'ar' | 'en' }) => {
  const [products, setProducts] = useState<any[]>([]);
  const [warehouses, setWarehouses] = useState<any[]>([]);
  const [adjustments, setAdjustments] = useState<any[]>([]);
  
  const [selectedWhId, setSelectedWhId] = useState("");
  const [selectedProdId, setSelectedProdId] = useState("");
  const [adjustmentType, setAdjustmentType] = useState<'add' | 'subtract'>('add');
  const [qty, setQty] = useState("");
  const [reason, setReason] = useState("");
  const [loading, setLoading] = useState(false);

  useEffect(() => {
    const unsubP = onSnapshot(collection(db, "products"), snap => setProducts(snap.docs.map(d => ({id: d.id, ...d.data()}))));
    const unsubW = onSnapshot(collection(db, "warehouses"), snap => setWarehouses(snap.docs.map(d => ({id: d.id, ...d.data()}))));
    const unsubA = onSnapshot(query(collection(db, "stock_movements"), where("type", "==", "adjustment"), orderBy("createdAt", "desc")), snap => setAdjustments(snap.docs.map(d => ({id: d.id, ...d.data()}))));
    return () => { unsubP(); unsubW(); unsubA(); };
  }, []);

  const handleAdjust = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!selectedWhId || !selectedProdId || !qty || !reason) return;

    const currentProd = products.find(p => p.id === selectedProdId);
    if (!currentProd) return;
    
    const qtyVal = parseInt(qty);
    const newQty = adjustmentType === 'add' ? currentProd.quantity + qtyVal : currentProd.quantity - qtyVal;
    
    if (newQty < 0) {
      alert(lang === 'ar' ? "الكمية لا يمكن أن تكون أقل من صفر" : "Quantity cannot be less than zero");
      return;
    }

    setLoading(true);
    try {
      await updateDoc(doc(db, "products", selectedProdId), {
        quantity: newQty,
        updatedAt: serverTimestamp()
      });

      await addDoc(collection(db, "stock_movements"), {
        productId: selectedProdId,
        productName: currentProd.name,
        warehouseId: selectedWhId,
        warehouseName: warehouses.find(w => w.id === selectedWhId)?.name || "",
        quantity: qtyVal,
        type: 'adjustment',
        direction: adjustmentType,
        reason,
        createdAt: serverTimestamp()
      });

      setQty("");
      setReason("");
      alert(lang === 'ar' ? "تم تعديل الرصيد بنجاح" : "Stock adjusted successfully");
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, "stock_movements");
    } finally {
      setLoading(false);
    }
  };

  const whProducts = products.filter(p => p.warehouseId === selectedWhId);

  return (
    <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
      <Card className="p-5 sm:p-6 lg:col-span-1 border-2 border-amber-50 rounded-2xl shadow-lg">
        <h3 className="font-black text-xl text-amber-800 mb-6 flex items-center gap-2">
          <Settings2 size={24}/> {lang === 'ar' ? 'تعديل رصيد يدوي' : 'Manual Adjustment'}
        </h3>
        <form onSubmit={handleAdjust} className="space-y-4">
          <div className="space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'المخزن' : 'Warehouse'}</label>
            <select value={selectedWhId} onChange={e => setSelectedWhId(e.target.value)} className="w-full p-3 border rounded-xl bg-slate-50 text-sm font-bold outline-none focus:ring-4 focus:ring-amber-100">
              <option value="">-- {lang === 'ar' ? 'اختر المخزن' : 'Select'} --</option>
              {warehouses.map(w => <option key={w.id} value={w.id}>{w.name}</option>)}
            </select>
          </div>
          <div className="space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'الصنف' : 'Product'}</label>
            <select disabled={!selectedWhId} value={selectedProdId} onChange={e => setSelectedProdId(e.target.value)} className="w-full p-3 border rounded-xl bg-slate-50 text-sm font-bold outline-none focus:ring-4 focus:ring-amber-100 disabled:opacity-50">
              <option value="">-- {lang === 'ar' ? 'اختر الصنف' : 'Select Product'} --</option>
              {whProducts.map(p => <option key={p.id} value={p.id}>{p.name} ({p.quantity})</option>)}
            </select>
          </div>
          <div className="flex gap-2">
             <button type="button" onClick={() => setAdjustmentType('add')} className={`flex-1 p-3 rounded-xl text-xs font-black transition-all flex items-center justify-center gap-1 border-2 ${adjustmentType === 'add' ? 'bg-emerald-600 text-white border-emerald-600 shadow-lg shadow-emerald-100' : 'bg-white text-emerald-600 border-emerald-50'}`}>
               <PlusCircle size={14}/> {lang === 'ar' ? 'إضافة' : 'Add'}
             </button>
             <button type="button" onClick={() => setAdjustmentType('subtract')} className={`flex-1 p-3 rounded-xl text-xs font-black transition-all flex items-center justify-center gap-1 border-2 ${adjustmentType === 'subtract' ? 'bg-rose-600 text-white border-rose-600 shadow-lg shadow-rose-100' : 'bg-white text-rose-600 border-rose-50'}`}>
               <Minus size={14}/> {lang === 'ar' ? 'خصم' : 'Subtract'}
             </button>
          </div>
          <div className="space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'الكمية' : 'Quantity'}</label>
            <input type="number" required min="1" value={qty} onChange={e => setQty(e.target.value)} className="w-full p-3 border rounded-xl bg-slate-50 text-sm font-black outline-none focus:ring-4 focus:ring-amber-100"/>
          </div>
          <div className="space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'السبب' : 'Reason / Note'}</label>
            <input required value={reason} onChange={e => setReason(e.target.value)} placeholder={lang === 'ar' ? 'مثال: تالف، جرد، خطأ إدخال' : 'e.g. Damaged, Audit, Mistake'} className="w-full p-3 border rounded-xl bg-slate-50 text-sm font-bold outline-none focus:ring-4 focus:ring-amber-100"/>
          </div>
          <button disabled={loading} type="submit" className="w-full bg-amber-600 text-white p-4 rounded-xl text-sm font-black shadow-lg shadow-amber-100 uppercase tracking-tight hover:bg-amber-700 transition-all flex items-center justify-center gap-2">
            {loading ? <RefreshCcw className="animate-spin" size={18}/> : <Save size={18}/>}
            {lang === 'ar' ? 'حفظ التعديل' : 'Save Adjustment'}
          </button>
        </form>
      </Card>

      <Card className="p-5 sm:p-6 lg:col-span-2 border-2 border-slate-50 rounded-2xl shadow-lg">
        <h3 className="font-black text-xl text-slate-800 mb-6 flex items-center gap-2">
          <History size={24} className="text-slate-400"/> {lang === 'ar' ? 'آخر التعديلات اليدوية' : 'Recent Adjustments'}
        </h3>
        <div className="overflow-x-auto">
          <table className="w-full text-sm text-left rtl:text-right">
            <thead className="bg-slate-50 text-slate-400 uppercase text-[9px] font-black tracking-widest border-b">
              <tr>
                <th className="px-4 py-4">{lang === 'ar' ? 'التاريخ' : 'Date'}</th>
                <th className="px-4 py-4">{lang === 'ar' ? 'الصنف' : 'Product'}</th>
                <th className="px-4 py-4">{lang === 'ar' ? 'المخزن' : 'Warehouse'}</th>
                <th className="px-4 py-4">{lang === 'ar' ? 'الحركة' : 'Change'}</th>
                <th className="px-4 py-4">{lang === 'ar' ? 'السبب' : 'Reason'}</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-50">
              {adjustments.map(a => (
                <tr key={a.id} className="hover:bg-slate-50/50 transition-colors">
                  <td className="px-4 py-4 text-slate-400 font-mono text-[10px]">
                    {a.createdAt?.seconds ? new Date(a.createdAt.seconds * 1000).toLocaleDateString() : '...'}
                  </td>
                  <td className="px-4 py-4 font-bold text-slate-800">{a.productName}</td>
                  <td className="px-4 py-4"><span className="text-[10px] font-black uppercase text-slate-500">{a.warehouseName}</span></td>
                  <td className="px-4 py-4">
                    <span className={`flex items-center gap-1 font-black ${a.direction === 'add' ? 'text-emerald-600' : 'text-rose-600'}`}>
                      {a.direction === 'add' ? <ArrowUp size={12}/> : <ArrowDown size={12}/>}
                      {a.quantity}
                    </span>
                  </td>
                  <td className="px-4 py-4 text-xs italic text-slate-400">{a.reason}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </Card>
    </div>
  );
});

const StockMovementLog = memo(({ lang }: { lang: 'ar' | 'en' }) => {
  const [movements, setMovements] = useState<any[]>([]);
  const [loading, setLoading] = useState(true);

  useEffect(() => {
    const q = query(collection(db, "stock_movements"), orderBy("createdAt", "desc"));
    return onSnapshot(q, (snapshot) => {
      setMovements(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
      setLoading(false);
    });
  }, []);

  return (
    <Card className="p-4 sm:p-6 border-2 border-slate-100 rounded-2xl shadow-xl">
      <div className="flex flex-wrap justify-between items-center gap-3 mb-6 sm:mb-8">
        <div>
          <h3 className="font-black text-2xl text-slate-800 tracking-tight flex items-center gap-3">
             <div className="p-2 bg-slate-800 text-white rounded-xl">
               <History size={24}/>
             </div>
             {lang === 'ar' ? 'سجل حركات المخزن الموحد' : 'Unified Stock Movements'}
          </h3>
          <p className="text-xs text-slate-400 font-bold uppercase tracking-widest mt-1 ml-11">Complete activity log across all warehouses</p>
        </div>
        <button onClick={() => {
           const ws = XLSX.utils.json_to_sheet(movements.map(m => ({
             Date: m.createdAt?.seconds ? new Date(m.createdAt.seconds * 1000).toISOString() : '',
             Type: m.type,
             Product: m.productName,
             From: m.fromWarehouseName || m.warehouseName || '---',
             To: m.toWarehouseName || '---',
             Quantity: m.quantity,
             Reason: m.reason || ''
           })));
           const wb = XLSX.utils.book_new();
           XLSX.utils.book_append_sheet(wb, ws, "Movements");
           XLSX.writeFile(wb, `Stock_Movements_${new Date().toLocaleDateString()}.xlsx`);
        }} className="flex items-center gap-2 px-6 py-2.5 bg-emerald-600 text-white rounded-xl text-xs font-black shadow-lg shadow-emerald-100 hover:bg-emerald-700 transition-all uppercase tracking-tight">
          <Download size={16}/> {lang === 'ar' ? 'تصدير التقرير' : 'Export Report'}
        </button>
      </div>

      <div className="overflow-x-auto rounded-xl border border-slate-100">
        <table className="w-full text-sm text-left rtl:text-right">
          <thead className="bg-slate-50 text-slate-500 uppercase text-[9px] font-black tracking-widest border-b">
            <tr>
              <th className="px-6 py-5">{lang === 'ar' ? 'التاريخ والوقت' : 'Timestamp'}</th>
              <th className="px-6 py-5">{lang === 'ar' ? 'النوع' : 'Move Type'}</th>
              <th className="px-6 py-5">{lang === 'ar' ? 'الصنف' : 'Product'}</th>
              <th className="px-6 py-5">{lang === 'ar' ? 'المصدر / الوجهة' : 'Source / Destination'}</th>
              <th className="px-6 py-5">{lang === 'ar' ? 'الكمية' : 'Qty'}</th>
              <th className="px-6 py-5">{lang === 'ar' ? 'ملاحظات' : 'Notes'}</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-50">
            {movements.map(m => (
              <tr key={m.id} className="hover:bg-slate-50/50 transition-colors group">
                <td className="px-6 py-4">
                  <div className="flex items-center gap-2">
                    <Clock size={12} className="text-slate-300"/>
                    <span className="text-[11px] font-mono font-bold text-slate-400">
                      {m.createdAt?.seconds ? new Date(m.createdAt.seconds * 1000).toLocaleString() : '...'}
                    </span>
                  </div>
                </td>
                <td className="px-6 py-4">
                  <span className={`px-2.5 py-1 rounded-lg text-[9px] font-black uppercase tracking-tight border ${
                    m.type === 'transfer' ? 'bg-indigo-50 text-indigo-600 border-indigo-100' : 
                    m.type === 'adjustment' ? 'bg-amber-50 text-amber-600 border-amber-100' :
                    'bg-slate-50 text-slate-600 border-slate-100'
                  }`}>
                    {m.type === 'transfer' ? (lang === 'ar' ? 'تحويل' : 'Transfer') : (lang === 'ar' ? 'تعديل' : 'Adjustment')}
                  </span>
                </td>
                <td className="px-6 py-4 font-black text-slate-800 tracking-tight">{m.productName}</td>
                <td className="px-6 py-4">
                  {m.type === 'transfer' ? (
                    <div className="flex items-center gap-2 text-[10px] font-black">
                      <span className="text-rose-500 bg-rose-50 px-2 py-0.5 rounded uppercase">{m.fromWarehouseName}</span>
                      <ArrowRight size={10} className="text-slate-300"/>
                      <span className="text-emerald-500 bg-emerald-50 px-2 py-0.5 rounded uppercase">{m.toWarehouseName}</span>
                    </div>
                  ) : (
                    <span className="text-[10px] font-black uppercase text-slate-400 bg-slate-50 px-2 py-0.5 rounded">{m.warehouseName}</span>
                  )}
                </td>
                <td className="px-6 py-4">
                   <div className={`font-black text-sm flex items-center gap-1 ${m.direction === 'subtract' ? 'text-rose-500' : m.direction === 'add' ? 'text-emerald-500' : 'text-indigo-600'}`}>
                     {m.type === 'transfer' ? <RefreshCcw size={12}/> : m.direction === 'add' ? <Plus size={12}/> : <Minus size={12}/>}
                     {m.quantity}
                   </div>
                </td>
                <td className="px-6 py-4 text-xs text-slate-400 italic">{m.reason || '---'}</td>
              </tr>
            ))}
            {movements.length === 0 && !loading && (
              <tr>
                <td colSpan={6} className="py-20 text-center">
                  <History className="mx-auto text-slate-200 mb-2" size={48}/>
                  <p className="text-xs text-slate-400 font-bold uppercase tracking-widest">{lang === 'ar' ? 'لا توجد حركات مسجلة' : 'No movements found'}</p>
                </td>
              </tr>
            )}
          </tbody>
        </table>
      </div>
    </Card>
  );
});

const SalesView = memo(({ lang, currency, initialHeldSale, onClearResume, initialEditSale, onClearEdit, onOpenHeldSales, logo, logoTimestamp, companyName, systemUser, userSettings }: { lang: 'ar' | 'en', currency?: string, initialHeldSale?: any, onClearResume?: () => void, initialEditSale?: any, onClearEdit?: () => void, onOpenHeldSales?: () => void, logo?: string, logoTimestamp?: number, companyName?: string, systemUser?: SystemUser | null, userSettings?: UserSettings | null }) => {
  const t = translations[lang];
  const curr = useMemo(() => currency || "EGP", [currency]);
  const [sales, setSales] = useState<any[]>([]);
  const [products, setProducts] = useState<any[]>([]);
  const [customers, setCustomers] = useState<any[]>([]);
  const [categories, setCategories] = useState<any[]>([]);
  const [selectedCategory, setSelectedCategory] = useState<string>("all");
  const [productSearch, setProductSearch] = useState("");
  const [showForm, setShowForm] = useState(false);
  const [editingId, setEditingId] = useState<string | null>(null);
  const [originalEditingItems, setOriginalEditingItems] = useState<any[]>([]);
  const [settings, setSettings] = useState<any>(null);
  const [warehouses, setWarehouses] = useState<any[]>([]);
  const [selectedWarehouseId, setSelectedWarehouseId] = useState<string>(userSettings?.defaultWarehouseId || systemUser?.warehouseId || "");
  const [safes, setSafes] = useState<any[]>([]);
  const [selectedSafeId, setSelectedSafeId] = useState<string>(userSettings?.defaultSafeId || systemUser?.safeId || "");
  const [heldSalesCount, setHeldSalesCount] = useState<number>(0);
  const [holdNote, setHoldNote] = useState<string>("");
  const [previewInvoice, setPreviewInvoice] = useState<PreviewInvoiceData | null>(null);
  const [previewFormat, setPreviewFormat] = useState<PrintPaperFormat>("80mm");
  const [previewShowSend, setPreviewShowSend] = useState<boolean>(false);
  const [saleToDelete, setSaleToDelete] = useState<any>(null);
  const [deletingSale, setDeletingSale] = useState<boolean>(false);
  const [saleFeedback, setSaleFeedback] = useState<{ type: 'success' | 'error'; message: string } | null>(null);
  const [savingQuickCustomer, setSavingQuickCustomer] = useState<boolean>(false);
  const [showConfirmSaveModal, setShowConfirmSaveModal] = useState<boolean>(false);
  const [savingInvoice, setSavingInvoice] = useState<boolean>(false);
  const [lastSavedSale, setLastSavedSale] = useState<any | null>(null);

  useEffect(() => {
    const unsub = onSnapshot(collection(db, "warehouses"), (snapshot) => {
      setWarehouses(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    }, (error) => handleFirestoreError(error, OperationType.LIST, "warehouses"));
    const unsubHeld = onSnapshot(collection(db, "held_sales"), (snapshot) => {
      setHeldSalesCount(snapshot.size);
    });
    return () => { unsub(); unsubHeld(); };
  }, []);


  useEffect(() => {
    if (initialHeldSale) {
      setEditingId(null);
      setOriginalEditingItems([]);
      setCustomer(initialHeldSale.customerName || "");
      setCustomerPhone(initialHeldSale.customerPhone || "");
      setSelectedItems(initialHeldSale.items || []);
      setPaidAmount(initialHeldSale.paidAmount?.toString() || "");
      setDiscount(initialHeldSale.discount?.toString() || "");
      if (lockTaxZero) {
        setTaxRate(0);
      } else if (typeof initialHeldSale.taxRate === 'number') {
        setTaxRate(initialHeldSale.taxRate);
      }
      if (initialHeldSale.paymentMethod) setPaymentMethod(initialHeldSale.paymentMethod);
      if (Array.isArray(initialHeldSale.payments)) setPayments(initialHeldSale.payments);
      if (initialHeldSale.warehouseId) setSelectedWarehouseId(initialHeldSale.warehouseId);
      if (initialHeldSale.safeId) setSelectedSafeId(initialHeldSale.safeId);
      if (initialHeldSale.note) setHoldNote(initialHeldSale.note);
      const removeHeld = async () => {
        try { await deleteDoc(doc(db, "held_sales", initialHeldSale.id)); } catch(e) {}
      };
      removeHeld();
      setShowForm(true);
      onClearResume?.();
    }
  }, [initialHeldSale]);

  useEffect(() => {
    const unsub = onSnapshot(doc(db, "settings", "config"), (doc) => {
      if (doc.exists()) setSettings(doc.data());
    }, (error) => handleFirestoreError(error, OperationType.GET, "settings/config"));
    return () => unsub();
  }, []);
  
  // Filtering & Sorting States
  const [salesTab, setSalesTab] = useState<'history' | 'returns'>('history');
  const [returns, setReturns] = useState<any[]>([]);
  const [startDate, setStartDate] = useState("");
  const [endDate, setEndDate] = useState("");
  const [searchCustomer, setSearchCustomer] = useState("");
  const [paymentMethodFilter, setPaymentMethodFilter] = useState<string>("all");
  const [minAmountFilter, setMinAmountFilter] = useState<string>("");
  const [maxAmountFilter, setMaxAmountFilter] = useState<string>("");
  const [returnConfirmDeleteId, setReturnConfirmDeleteId] = useState<string | null>(null);
  const [sortField, setSortField] = useState<string>("createdAt");
  const [sortOrder, setSortOrder] = useState<"asc" | "desc">("desc");
  
  // Form fields
  const [customer, setCustomer] = useState("");
  const [customerPhone, setCustomerPhone] = useState("");
  const [selectedItems, setSelectedItems] = useState<any[]>([]);
  const printFrameRef = useRef<HTMLIFrameElement>(null);
  const [lockTaxZero, setLockTaxZero] = useState<boolean>(() => {
    try {
      return localStorage.getItem('pos_lock_tax_zero') === 'true';
    } catch {
      return false;
    }
  });
  const [taxRate, setTaxRate] = useState<number>(() => {
    try {
      if (localStorage.getItem('pos_lock_tax_zero') === 'true') return 0;
    } catch {}
    return userSettings?.defaultTaxRate ?? 14;
  });
  const [discount, setDiscount] = useState<string>("");
  const [paymentMethod, setPaymentMethod] = useState<'cash' | 'card' | 'bank' | 'vodafone' | 'instapay'>(userSettings?.defaultPaymentMethod || 'cash');
  const [status, setStatus] = useState<'paid' | 'booked'>('paid');
  const [barcodeInput, setBarcodeInput] = useState("");
  const [paidAmount, setPaidAmount] = useState<string>("");
  const [payments, setPayments] = useState<{method: string, amount: number}[]>([]);
  const [showNumpad, setShowNumpad] = useState(userSettings?.showPosNumpad ?? false);
  const [holding, setHolding] = useState(false);
  const [showCartMobile, setShowCartMobile] = useState(false);

  const handleToggleLockTaxZero = () => {
    const next = !lockTaxZero;
    setLockTaxZero(next);
    try {
      localStorage.setItem('pos_lock_tax_zero', String(next));
    } catch {}
    if (next) {
      setTaxRate(0);
    } else {
      setTaxRate(userSettings?.defaultTaxRate ?? 0);
    }
  };

  // Apply personal user settings defaults when user settings load/change
  useEffect(() => {
    if (!userSettings) return;
    if (userSettings.defaultWarehouseId) setSelectedWarehouseId(userSettings.defaultWarehouseId);
    if (userSettings.defaultSafeId) setSelectedSafeId(userSettings.defaultSafeId);
    if (userSettings.defaultPaymentMethod) setPaymentMethod(userSettings.defaultPaymentMethod);
    if (lockTaxZero) {
      setTaxRate(0);
    } else if (typeof userSettings.defaultTaxRate === 'number') {
      setTaxRate(userSettings.defaultTaxRate);
    }
    setShowNumpad(!!userSettings.showPosNumpad);
  }, [
    userSettings?.defaultWarehouseId,
    userSettings?.defaultSafeId,
    userSettings?.defaultPaymentMethod,
    userSettings?.defaultTaxRate,
    userSettings?.showPosNumpad,
    lockTaxZero,
  ]);
  
  const effectiveTaxRate = lockTaxZero ? 0 : (taxRate || 0);
  const discountVal = parseFloat(discount) || 0;
  const totalPayments = payments.reduce((sum, p) => sum + p.amount, 0);
  const paidVal = (parseFloat(paidAmount) || 0) + totalPayments;

  const calculateSubtotal = () => selectedItems.reduce((sum, item) => sum + (item.price * item.quantity), 0);
  const calculateTotal = () => {
    const sub = calculateSubtotal();
    const withTax = sub + (sub * (effectiveTaxRate / 100));
    return withTax - discountVal;
  };

  const totalAmount = useMemo(() => calculateTotal(), [selectedItems, discountVal, effectiveTaxRate]);
  const remainingAmount = useMemo(() => totalAmount - paidVal, [totalAmount, paidVal]);

  const addPayment = (method: string) => {
    const amt = parseFloat(paidAmount);
    if (!amt || amt <= 0) return;
    setPayments([...payments, { method, amount: amt }]);
    setPaidAmount("");
  };

  const removePayment = (index: number) => {
    setPayments(payments.filter((_, i) => i !== index));
  };

  useEffect(() => {
    const q = query(collection(db, "sales"), orderBy("createdAt", "desc"));
    const unsubscribe = onSnapshot(q, (snapshot) => {
      setSales(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    }, (error) => {
      handleFirestoreError(error, OperationType.LIST, "sales");
    });
    
    // Also need products for the invoice selection
    const qProd = query(collection(db, "products"), orderBy("name", "asc"));
    const unsubProd = onSnapshot(qProd, (snapshot) => {
      setProducts(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });

    const unsubCust = onSnapshot(collection(db, "customers"), (snapshot) => {
      setCustomers(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });

    const unsubCats = onSnapshot(collection(db, "categories"), (snapshot) => {
      setCategories(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });

    const unsubReturns = onSnapshot(collection(db, "sales_returns"), (snapshot) => {
      setReturns(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });

    const unsubSafes = onSnapshot(collection(db, "safes"), (snapshot) => {
      setSafes(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });

    return () => { unsubscribe(); unsubProd(); unsubCust(); unsubCats(); unsubReturns(); unsubSafes(); };
  }, []);

  const handleAddItem = useCallback((productId: string) => {
    const prod = products.find(p => p.id === productId);
    if (!prod) return;

    const origQty = editingId
      ? (originalEditingItems.find(i => i.productId === productId)?.quantity || 0)
      : 0;
    const availableStock = (prod.quantity || 0) + origQty;

    // Offer detection logic
    let finalPrice = prod.sellingPrice || 0;
    let isOfferActive = false;
    if (prod.offerPrice && prod.offerPrice > 0 && prod.offerExpiry) {
      const expiryDate = new Date(prod.offerExpiry);
      const today = new Date();
      today.setHours(0, 0, 0, 0);
      if (expiryDate >= today) {
        finalPrice = prod.offerPrice;
        isOfferActive = true;
      }
    }

    const existing = selectedItems.find(item => item.productId === productId);
    if (existing) {
      if (existing.quantity + 1 > availableStock) {
        setSaleFeedback({
          type: 'error',
          message: lang === 'ar'
            ? `الكمية المطلوبة تتجاوز المخزون المتاح (${availableStock})`
            : `Requested quantity exceeds available stock (${availableStock})`
        });
        return;
      }
      setSelectedItems(prevItems =>
        prevItems.map(item =>
          item.productId === productId ? { ...item, quantity: item.quantity + 1 } : item
        )
      );
      return;
    }

    if (availableStock <= 0) {
      setSaleFeedback({
        type: 'error',
        message: lang === 'ar' ? "هذا المنتج غير متوفر في المخزن" : "This product is out of stock"
      });
      return;
    }

    setSelectedItems(prevItems => {
      const alreadyInCart = prevItems.find(item => item.productId === productId);
      if (alreadyInCart) {
        if (alreadyInCart.quantity + 1 > availableStock) return prevItems;
        return prevItems.map(item =>
          item.productId === productId ? { ...item, quantity: item.quantity + 1 } : item
        );
      }
      return [
        ...prevItems,
        {
          productId: prod.id,
          name: prod.name,
          price: finalPrice,
          originalPrice: prod.sellingPrice,
          isOffer: isOfferActive,
          quantity: 1
        }
      ];
    });
  }, [products, selectedItems, lang, editingId, originalEditingItems]);

  const handleRemoveItem = useCallback((productId: string) => {
    setSelectedItems(prev => prev.filter(item => item.productId !== productId));
  }, []);

  const handleEdit = useCallback((sale: any) => {
    const clonedItems = (sale.items || []).map((i: any) => ({ ...i }));
    const matchedCust = customers.find(
      (c) => c.name?.trim().toLowerCase() === (sale.customerName || "").trim().toLowerCase()
    );
    setEditingId(sale.id);
    setOriginalEditingItems(clonedItems);
    setCustomer(sale.customerName || "");
    setCustomerPhone(sale.customerPhone || matchedCust?.phone || "");
    setSelectedItems(clonedItems);
    setDiscount((sale.discount ?? 0).toString());
    setTaxRate(lockTaxZero ? 0 : (typeof sale.taxRate === 'number' ? sale.taxRate : (userSettings?.defaultTaxRate ?? 14)));
    const existingPayments = Array.isArray(sale.payments) ? sale.payments : [];
    setPayments(existingPayments);
    const paymentsSum = existingPayments.reduce((s: number, p: any) => s + Number(p.amount || 0), 0);
    const remainingPaidInput = Math.max(0, Number(sale.paidAmount || 0) - paymentsSum);
    setPaidAmount(remainingPaidInput > 0 ? remainingPaidInput.toString() : "");
    if (sale.paymentMethod && sale.paymentMethod !== 'mixed') {
      setPaymentMethod(sale.paymentMethod);
    }
    if (sale.warehouseId) setSelectedWarehouseId(sale.warehouseId);
    if (sale.safeId) setSelectedSafeId(sale.safeId);
    setHoldNote(sale.note || "");
    setSaleFeedback({
      type: 'success',
      message: lang === 'ar'
        ? `وضع تعديل الفاتورة ${sale.invoiceNo || ""} — يمكنك تعديل الأصناف أو العميل ثم الحفظ`
        : `Editing invoice ${sale.invoiceNo || ""} — modify items or customer then save`
    });
    setShowForm(true);
  }, [customers, userSettings?.defaultTaxRate, lockTaxZero, lang]);

  useEffect(() => {
    if (initialEditSale) {
      handleEdit(initialEditSale);
      onClearEdit?.();
    }
  }, [initialEditSale, handleEdit, onClearEdit]);

  const resetForm = () => {
    setEditingId(null);
    setOriginalEditingItems([]);
    setCustomer("");
    setCustomerPhone("");
    setSelectedItems([]);
    setDiscount("");
    setPaidAmount("");
    setPayments([]);
    setHoldNote("");
    setShowForm(false);
  };

  const clearSale = () => {
    setEditingId(null);
    setOriginalEditingItems([]);
    setCustomer("");
    setCustomerPhone("");
    setSelectedItems([]);
    setDiscount("");
    setPaidAmount("");
    setPayments([]);
    setBarcodeInput("");
    setHoldNote("");
    setPaymentMethod(userSettings?.defaultPaymentMethod || 'cash');
    setTaxRate(lockTaxZero ? 0 : (userSettings?.defaultTaxRate ?? 14));
  };

  const handleQuickAddCustomer = async () => {
    const trimmedName = customer.trim();
    const trimmedPhone = customerPhone.trim().slice(0, 30);
    if (!trimmedName) {
      setSaleFeedback({
        type: 'error',
        message: lang === 'ar' ? "برجاء إدخال اسم العميل أولاً" : "Please enter customer name first"
      });
      return;
    }
    setSavingQuickCustomer(true);
    setSaleFeedback(null);
    try {
      const existing = customers.find(
        (c) => c.name?.trim().toLowerCase() === trimmedName.toLowerCase()
      );
      if (existing) {
        if (trimmedPhone && existing.phone !== trimmedPhone) {
          await updateDoc(doc(db, "customers", existing.id), {
            phone: trimmedPhone,
            updatedAt: serverTimestamp(),
          });
          setSaleFeedback({
            type: 'success',
            message: lang === 'ar'
              ? `تم تحديث رقم هاتف العميل "${trimmedName}" في قسم العملاء`
              : `Updated phone for customer "${trimmedName}" in Customers`
          });
        } else {
          setSaleFeedback({
            type: 'success',
            message: lang === 'ar'
              ? `العميل "${trimmedName}" مسجل بالفعل في قسم العملاء`
              : `Customer "${trimmedName}" is already saved in Customers`
          });
        }
      } else {
        await addDoc(collection(db, "customers"), {
          name: trimmedName.slice(0, 100),
          phone: trimmedPhone,
          createdAt: serverTimestamp(),
        });
        setSaleFeedback({
          type: 'success',
          message: lang === 'ar'
            ? `تمت إضافة العميل "${trimmedName}" إلى قسم العملاء بنجاح`
            : `Customer "${trimmedName}" added to Customers successfully`
        });
      }
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, "customers");
    } finally {
      setSavingQuickCustomer(false);
    }
  };

  const handleHoldInvoice = async (silent = false, status = 'held') => {
    if (selectedItems.length === 0) {
      setSaleFeedback({
        type: 'error',
        message: lang === 'ar' ? "أضف صنفاً واحداً على الأقل قبل حجز الفاتورة" : "Add at least one item before reserving the invoice"
      });
      return;
    }
    setHolding(true);
    setSaleFeedback(null);
    try {
      const matchedCustomer = customers.find(
        (c) => c.name?.toLowerCase() === customer.trim().toLowerCase()
      );
      await addDoc(collection(db, "held_sales"), {
        customerName: customer.trim() || (lang === 'ar' ? "عميل عابر" : "Walk-in Customer"),
        customerPhone: customerPhone.trim() || matchedCustomer?.phone || "",
        items: selectedItems,
        subtotal: calculateSubtotal(),
        discount: discountVal,
        taxRate: effectiveTaxRate,
        total: totalAmount,
        paidAmount: paidVal,
        payments: payments,
        remainingAmount: Math.max(0, totalAmount - paidVal),
        paymentMethod,
        warehouseId: selectedWarehouseId || "",
        safeId: selectedSafeId || "",
        note: holdNote.trim(),
        status: status,
        createdBy: systemUser?.fullName || systemUser?.username || "Staff",
        createdAt: serverTimestamp()
      });
      clearSale();
      if (!silent) {
        setSaleFeedback({
          type: 'success',
          message: lang === 'ar'
            ? "تم حجز الفاتورة بنجاح ونقلها إلى قسم حجوزات الفواتير — يمكنك استكمالها في أي وقت"
            : "Invoice reserved successfully in Held Invoices — resume it anytime"
        });
      }
    } catch (err) {
      handleFirestoreError(err, OperationType.CREATE, "held_sales");
    } finally {
      setHolding(false);
    }
  };

  const confirmDeleteSaleWithRestore = async () => {
    if (!saleToDelete) return;
    setDeletingSale(true);
    setSaleFeedback(null);
    try {
      const result = await deleteSaleAndRestoreStock(saleToDelete, systemUser);
      const invLabel = saleToDelete.invoiceNo || saleToDelete.id;
      setSaleToDelete(null);
      setSaleFeedback({
        type: 'success',
        message: result.alreadyReturned
          ? (lang === 'ar'
              ? `تم حذف الفاتورة ${invLabel} بنجاح (كانت أصنافها مسترجعة مسبقاً)`
              : `Invoice ${invLabel} deleted (items were already returned)`)
          : (lang === 'ar'
              ? `تم حذف الفاتورة ${invLabel} واسترجاع ${result.restoredUnitsCount} وحدة (${result.restoredItemsCount} صنف) إلى المخزون بنجاح`
              : `Invoice ${invLabel} deleted and ${result.restoredUnitsCount} units (${result.restoredItemsCount} items) restored to stock`)
      });
    } catch (err: any) {
      setSaleFeedback({
        type: 'error',
        message: lang === 'ar' ? `تعذر حذف الفاتورة: ${err?.message || ""}` : `Failed to delete invoice: ${err?.message || ""}`
      });
      handleFirestoreError(err, OperationType.DELETE, "sales/" + saleToDelete.id);
    } finally {
      setDeletingSale(false);
    }
  };

  const openPreviewForCart = (fmt: PrintPaperFormat = "80mm", showSend = false, passedInvoiceNo?: string) => {
    if (selectedItems.length === 0) {
      setSaleFeedback({
        type: 'error',
        message: lang === 'ar' ? "السلة فارغة — أضف أصنافاً للمعاينة أو الطباعة" : "Cart is empty — add items to preview or print"
      });
      return;
    }
    const subtotal = calculateSubtotal();
    const disc = parseFloat(discount) || 0;
    const taxAmt = Math.max(0, ((subtotal - disc) * effectiveTaxRate) / 100);
    const total = calculateTotal();
    const paid = paidVal;
    const matchedCustomer = customers.find(
      (c) => c.name?.toLowerCase() === customer.trim().toLowerCase()
    );
    setPreviewInvoice({
      invoiceNo: passedInvoiceNo || `SAL-${Date.now().toString().slice(-6)}`,
      date: new Date().toLocaleString(lang === 'ar' ? 'ar-EG' : 'en-US'),
      customerName: customer.trim() || (lang === 'ar' ? "عميل نقدي" : "Walk-in Customer"),
      customerPhone: customerPhone.trim() || matchedCustomer?.phone || "",
      customerEmail: matchedCustomer?.email || "",
      items: selectedItems.map((it: any) => ({
        name: it.name,
        quantity: Number(it.quantity || 1),
        price: Number(it.price || 0),
        total: Number(it.price || 0) * Number(it.quantity || 1),
      })),
      subtotal,
      discount: disc,
      taxRate: effectiveTaxRate,
      taxAmount: taxAmt,
      total,
      paidAmount: paid,
      remainingAmount: Math.max(0, total - paid),
      paymentMethod,
      status: total - paid <= 0 ? 'paid' : 'partial',
      note: holdNote.trim(),
      cashierName: systemUser?.fullName || systemUser?.username || "",
    });
    setPreviewFormat(fmt);
    setPreviewShowSend(showSend);
  };

  const openPreviewForSale = (sale: any, fmt: PrintPaperFormat = "80mm", showSend = false) => {
    setPreviewInvoice(buildPreviewInvoiceFromSale(sale, customers, lang));
    setPreviewFormat(fmt);
    setPreviewShowSend(showSend);
  };

  const handleReturnSale = async (sale: any) => {
    if (sale.status === 'returned') {
      setSaleFeedback({
        type: 'error',
        message: lang === 'ar' ? "هذه الفاتورة مرتجعة بالفعل" : "This invoice is already returned"
      });
      return;
    }

    try {
      const batch = writeBatch(db);
      
      // Update sale status
      const saleRef = doc(db, "sales", sale.id);
      batch.update(saleRef, { 
        status: 'returned',
        updatedAt: serverTimestamp()
      });

      // Increase stock for each item (guard against deleted products)
      if (sale.items && Array.isArray(sale.items)) {
        for (const item of sale.items) {
          if (item.productId) {
            const productRef = doc(db, "products", item.productId);
            const prodSnap = await getDoc(productRef);
            if (prodSnap.exists()) {
              batch.update(productRef, {
                quantity: increment(item.quantity || 0)
              });
            }
          }
        }
      }

      // Add actual return record (includes invoiceNo required by firestore.rules)
      const returnRef = doc(collection(db, "sales_returns"));
      batch.set(returnRef, {
        invoiceNo: sale.invoiceNo || sale.id,
        originalInvoiceId: sale.id,
        originalInvoiceNo: sale.invoiceNo || sale.id,
        customerName: sale.customerName || "",
        items: sale.items || [],
        total: Number(sale.total || sale.amount || 0),
        amount: Number(sale.total || sale.amount || 0),
        reason: lang === 'ar' ? "إرجاع كامل للمخزون" : "Full Return to Stock",
        createdAt: serverTimestamp()
      });

      await batch.commit();
      setSaleFeedback({
        type: 'success',
        message: lang === 'ar'
          ? `تم إرجاع الفاتورة ${sale.invoiceNo || ''} واسترجاع الأصناف للمخزون بنجاح`
          : `Invoice ${sale.invoiceNo || ''} returned and items restored to stock`
      });
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, "sales_returns");
    }
  };

  const handlePrint = (printerId?: string, passedInvoiceNo?: string) => {
    if (selectedItems.length === 0) {
      setSaleFeedback({
        type: 'error',
        message: lang === 'ar' ? "السلة فارغة — أضف أصنافاً للطباعة" : "Cart is empty — add items to print"
      });
      return;
    }

    // Find printer config
    const allPrinters = settings?.printers || [];
    let printQueue: any[] = [];
    
    if (printerId) {
      const pc = allPrinters.find((p: any) => p.id === printerId);
      if (pc) printQueue.push(pc);
    } else {
      // Find all receipt/invoice printers for multi-printing
      const printers = allPrinters.filter((p: any) => p.purpose === 'receipt' || p.purpose === 'invoice');
      if (printers.length > 0) {
        printQueue = printers;
      } else {
        printQueue.push({ type: '80mm', showLogo: true, name: 'Default' });
      }
    }

    const subtotal = calculateSubtotal();
    const total = calculateTotal();
    const printedTax = subtotal * (effectiveTaxRate / 100);
    const printedDiscount = parseFloat(discount) || 0;
    const printedPaid = (parseFloat(paidAmount) || 0) + totalPayments;
    const printedRemaining = total - printedPaid;
    const effectiveCustomer = customer.trim() || (lang === 'ar' ? "عميل نقدي" : "Cash Customer");
    const invoiceNoToPrint = passedInvoiceNo || `SAL-${Date.now().toString().slice(-6)}`;

    // Loop through printers
    printQueue.forEach((pc, index) => {
      const performPrint = () => {
        const pWidth = pc.type === '58mm' ? '54mm' : (pc.type === 'A4' ? '210mm' : '76mm');
        const isPrep = pc.purpose === 'prep';

        const printHtml = `
          <html dir="${lang === 'ar' ? 'rtl' : 'ltr'}">
            <head>
              <title>${lang === 'ar' ? (isPrep ? 'طلب تحضير' : 'طباعة فاتورة') : (isPrep ? 'Prep Order' : 'Print Invoice')} - ${pc.name}</title>
              <style>
                @import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;700;900&family=JetBrains+Mono:wght@400;700&display=swap');
                
                @page {
                  size: ${pc.type === 'A4' ? 'A4' : pc.type + ' auto'};
                  margin: 0;
                }

                body { 
                  font-family: 'Cairo', sans-serif; 
                  width: ${pWidth}; 
                  padding: ${pc.type === 'A4' ? '10mm' : '4mm'};
                  margin: 0 auto;
                  color: #000;
                  background: #fff;
                  line-height: 1.3;
                }

            .mono { font-family: 'JetBrains Mono', monospace; font-variant-numeric: tabular-nums; }
            .receipt-header { 
              text-align: center; 
              margin-bottom: 5mm; 
              border-bottom: 1.5px dashed #000;
              padding-bottom: 3mm;
            }
            .receipt-header h2 { margin: 0; font-size: ${pc.type === 'A4' ? '26px' : '18px'}; font-weight: 900; }
            .receipt-header p { margin: 2px 0; font-size: 12px; }

            .info { 
              margin-bottom: 4mm; 
              font-size: 11px; 
              border-bottom: 1px dashed #000;
              padding-bottom: 2mm;
            }
            .info-item { display: flex; justify-content: space-between; margin-bottom: 2px; }

            table { width: 100%; border-collapse: collapse; margin-top: 2mm; }
            th { 
              border-bottom: 1.5px solid #000; 
              padding: 6px 2px; 
              text-align: ${lang === 'ar' ? 'right' : 'left'}; 
              font-size: 11px;
              font-weight: 900;
            }
            td { 
              padding: 6px 2px; 
              border-bottom: 0.5px solid #eee; 
              font-size: 11px; 
              vertical-align: top;
            }

            .qty-col { text-align: center; width: 12%; }
            .price-col { text-align: right; width: 22%; font-family: 'JetBrains Mono', monospace; }
            .total-col { text-align: right; width: 25%; font-family: 'JetBrains Mono', monospace; font-weight: bold; }

            .totals { 
              margin-top: 4mm; 
              border-top: 1.5px solid #000; 
              padding-top: 3mm; 
              display: ${isPrep ? 'none' : 'block'};
            }
            .total-row { 
              display: flex; 
              justify-content: space-between; 
              margin-bottom: 4px; 
              font-size: 12px; 
            }
            .grand-total { 
              font-weight: 900; 
              font-size: 16px; 
              border-top: 1.5px dashed #000; 
              padding-top: 5px;
              margin-top: 5px;
            }

            .footer { 
              text-align: center; 
              margin-top: 10mm; 
              font-size: 11px; 
              border-top: 1.5px dashed #000;
              padding-top: 5mm;
            }

            .logo { max-width: 45mm; max-height: 25mm; margin: 0 auto 8px; display: block; }

            @media print {
              body { width: ${pWidth}; }
            }
          </style>
        </head>
        <body>
          <div class="receipt-header">
            ${pc.showLogo && (logo || settings?.logoPath) ? `<img src="${getLogoSrc(logo || settings.logoPath, logoTimestamp || Date.now())}" class="logo" />` : ''}
            <h2>${companyName || settings?.companyName || (lang === 'ar' ? 'اسم المتجر' : 'Store Name')}</h2>
            ${(settings?.governorate) ? `<p>${settings.governorate} - ${settings.address || ''}</p>` : `<p>${lang === 'ar' ? 'فرع الرياض - حي العليا' : 'Riyadh Branch - Olaya'}</p>`}
            ${(settings?.phone) ? `<p>${lang === 'ar' ? 'هاتف' : 'Tel'}: ${settings.phone}</p>` : ''}
            ${(settings?.whatsapp) ? `<p>${lang === 'ar' ? 'واتساب' : 'WhatsApp'}: ${settings.whatsapp}</p>` : ''}
            <p style="font-weight:bold; margin-top:4px;">${lang === 'ar' ? 
              (pc.purpose === 'invoice' ? 'فاتورة ضريبية' : (pc.purpose === 'prep' ? 'طلب تحضير أوردر' : 'فاتورة بيع')) : 
              (pc.purpose === 'invoice' ? 'Tax Invoice' : (pc.purpose === 'prep' ? 'Kitchen Slip' : 'Sales Invoice'))
            }</p>
          </div>

          <div class="info">
            <div class="info-item">
              <span>${lang === 'ar' ? 'رقم الفاتورة' : 'Inv No'}:</span>
              <span class="mono">#${invoiceNoToPrint}</span>
            </div>
            <div class="info-item">
              <span>${lang === 'ar' ? 'التاريخ' : 'Date'}:</span>
              <span class="mono">${new Date().toLocaleDateString()} ${new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })}</span>
            </div>
            <div class="info-item">
              <span>${lang === 'ar' ? 'العميل' : 'Customer'}:</span>
              <span>${effectiveCustomer}</span>
            </div>
            <div class="info-item">
              <span>${lang === 'ar' ? 'طريقة الدفع' : 'Payment Method'}:</span>
              <span>${
                paymentMethod === 'cash' ? (lang === 'ar' ? 'نقدي' : 'Cash') :
                paymentMethod === 'card' ? (lang === 'ar' ? 'فيزا' : 'Card') :
                paymentMethod === 'bank' ? (lang === 'ar' ? 'تحويل' : 'Bank') :
                paymentMethod === 'vodafone' ? (lang === 'ar' ? 'فودافون كاش' : 'Vodafone Cash') :
                paymentMethod === 'instapay' ? (lang === 'ar' ? 'انستا باي' : 'Instapay') :
                paymentMethod
              }</span>
            </div>
          </div>

          <table>
            <thead>
              <tr>
                <th>${lang === 'ar' ? 'الصنف' : 'Item'}</th>
                <th class="qty-col">${lang === 'ar' ? 'ق' : 'Q'}</th>
                ${!isPrep ? `
                  <th class="price-col">${lang === 'ar' ? 'سعر' : 'Prc'}</th>
                  <th class="total-col">${lang === 'ar' ? 'م' : 'Tot'}</th>
                ` : ''}
              </tr>
            </thead>
            <tbody>
              ${selectedItems.map(item => `
                <tr>
                  <td style="${isPrep ? 'font-weight: 900; font-size: 14px;' : ''}">${item.name}</td>
                  <td class="qty-col mono" style="${isPrep ? 'font-size: 16px;' : ''}">${item.quantity}</td>
                  ${!isPrep ? `
                    <td class="price-col mono">${item.price.toFixed(2)}</td>
                    <td class="total-col mono">${(item.quantity * item.price).toFixed(2)}</td>
                  ` : ''}
                </tr>
              `).join('')}
            </tbody>
          </table>

          <div class="totals">
            <div class="total-row">
              <span>${lang === 'ar' ? 'المجموع' : 'Subtotal'}</span>
              <span class="mono">${subtotal.toFixed(2)}</span>
            </div>
            ${effectiveTaxRate > 0 ? `
            <div class="total-row">
              <span>${lang === 'ar' ? `الضريبة (${effectiveTaxRate}%)` : `Tax (${effectiveTaxRate}%)`}</span>
              <span class="mono">${printedTax.toFixed(2)}</span>
            </div>` : ''}
            <div class="total-row">
              <span>${lang === 'ar' ? 'الخصم' : 'Discount'}</span>
              <span class="mono">${printedDiscount.toFixed(2)}</span>
            </div>
            <div class="total-row grand-total">
              <span>${lang === 'ar' ? 'الإجمالي' : 'Grand Total'}</span>
              <span class="mono">${total.toFixed(2)} ${curr}</span>
            </div>
            <div class="total-row" style="margin-top:4px; font-size:10px;">
              <span>${lang === 'ar' ? 'المدفوع' : 'Paid'}</span>
              <span class="mono">${printedPaid.toFixed(2)}</span>
            </div>
            <div class="total-row" style="font-size:10px;">
              <span>${lang === 'ar' ? 'المتبقي' : 'Balance'}</span>
              <span class="mono">${Math.abs(printedRemaining).toFixed(2)}</span>
            </div>
          </div>

          <div class="footer">
            <p>${lang === 'ar' ? 'شكراً لزيارتكم' : 'Thank you for your visit'}</p>
            <div style="font-size: 8px; margin-top: 5px; color: #666;">
              ${new Date().getFullYear()} © Store Management System - ${pc.name}
            </div>
          </div>
        </body>
      </html>
    `;

    if (printFrameRef.current) {
        const frame = printFrameRef.current;
        const frameDoc = frame.contentDocument || frame.contentWindow?.document;
        if (frameDoc) {
          frameDoc.open();
          frameDoc.write(printHtml);
          frameDoc.close();
          
          // Small delay to ensure styles/fonts are ready before printing
          setTimeout(() => {
            frame.contentWindow?.focus();
            frame.contentWindow?.print();
          }, 350);
        }
      }
    };

      if (index === 0) {
        performPrint();
      } else {
        setTimeout(performPrint, index * 800);
      }
    });
  };

  const handleSaveSales = async (): Promise<string | undefined> => {
    if (selectedItems.length === 0) {
      setSaleFeedback({
        type: 'error',
        message: lang === 'ar' ? "برجاء اختيار أصناف أولاً" : "Please select items first"
      });
      return;
    }
    
    const subtotal = calculateSubtotal();
    const maxDiscPct = userSettings?.maxDiscountPercent ?? 100;
    if (discountVal > 0 && subtotal > 0 && maxDiscPct < 100) {
      const appliedPct = (discountVal / subtotal) * 100;
      if (appliedPct > maxDiscPct + 0.01) {
        setSaleFeedback({
          type: 'error',
          message: lang === 'ar'
            ? `الخصم المطبق (${appliedPct.toFixed(1)}%) يتجاوز الحد الأقصى المسموح لحسابك (${maxDiscPct}%)`
            : `Applied discount (${appliedPct.toFixed(1)}%) exceeds your allowed limit (${maxDiscPct}%)`
        });
        return;
      }
    }
    const total = calculateTotal();
    const remaining = total - paidVal;
    const effectiveCustomer = customer.trim() || (lang === 'ar' ? "عميل نقدي" : "Cash Customer");
    const effectivePhone = customerPhone.trim().slice(0, 30);
    const existingSaleSnap = editingId ? await getDoc(doc(db, "sales", editingId)) : null;
    const invoiceNo = editingId
      ? (existingSaleSnap?.data()?.invoiceNo || `SAL-${Date.now().toString().slice(-6)}`)
      : `SAL-${Date.now().toString().slice(-6)}`;
    
    // Build original quantities map when editing so we only check/apply the stock delta
    const origQtyMap = new Map<string, number>();
    if (editingId) {
      for (const orig of originalEditingItems) {
        if (orig.productId) {
          origQtyMap.set(orig.productId, (origQtyMap.get(orig.productId) || 0) + Number(orig.quantity || 0));
        }
      }
    }
    const newQtyMap = new Map<string, number>();
    for (const item of selectedItems) {
      if (item.productId) {
        newQtyMap.set(item.productId, (newQtyMap.get(item.productId) || 0) + Number(item.quantity || 0));
      }
    }

    // FINAL STOCK CHECK (net additional units required)
    for (const item of selectedItems) {
      const prodDoc = products.find(p => p.id === item.productId);
      const neededDelta = Number(item.quantity || 0) - (origQtyMap.get(item.productId) || 0);
      if (neededDelta > 0 && (!prodDoc || (prodDoc.quantity || 0) < neededDelta)) {
        setSaleFeedback({
          type: 'error',
          message: lang === 'ar'
            ? `عذراً، المنتج "${item.name}" نفد أو الكمية المطلوبة غير متوفرة حالياً`
            : `Sorry, product "${item.name}" is out of stock or requested quantity is unavailable`
        });
        return;
      }
    }

    try {
      const batch = writeBatch(db);

      // AUTO-ADD OR UPDATE CUSTOMER WITH PHONE IN CUSTOMERS COLLECTION
      if (customer.trim()) {
        const existingCust = customers.find(c => c.name?.trim().toLowerCase() === customer.trim().toLowerCase());
        if (!existingCust) {
          const custRef = doc(collection(db, "customers"));
          batch.set(custRef, {
            name: customer.trim().slice(0, 100),
            phone: effectivePhone,
            createdAt: serverTimestamp()
          });
        } else if (effectivePhone && !existingCust.phone) {
          batch.update(doc(db, "customers", existingCust.id), {
            phone: effectivePhone,
            updatedAt: serverTimestamp()
          });
        }
      }

      const saleData = {
        invoiceNo,
        customerName: effectiveCustomer,
        customerPhone: effectivePhone,
        items: selectedItems,
        subtotal: subtotal || 0,
        discount: discountVal || 0,
        taxRate: effectiveTaxRate,
        total: total || 0,
        amount: total || 0, // For compatibility with summary
        paidAmount: paidVal || 0,
        payments: payments,
        remainingAmount: remaining || 0,
        paymentMethod: payments.length === 1 ? payments[0].method : (payments.length > 1 ? 'mixed' : (paymentMethod || 'cash')),
        status: status || 'paid',
        warehouseId: selectedWarehouseId,
        safeId: selectedSafeId,
        note: holdNote.trim(),
        updatedAt: serverTimestamp(),
        createdBy: systemUser?.username || auth.currentUser?.uid || 'system',
        creatorId: systemUser?.id || auth.currentUser?.uid || 'system'
      };

      if (editingId) {
        batch.update(doc(db, "sales", editingId), saleData);

        // RECONCILE STOCK DELTAS ON EDIT (positive delta = deduct more, negative delta = restore to stock)
        const allProductIds = new Set<string>([...origQtyMap.keys(), ...newQtyMap.keys()]);
        for (const prodId of allProductIds) {
          const delta = (newQtyMap.get(prodId) || 0) - (origQtyMap.get(prodId) || 0);
          if (delta !== 0) {
            const prodRef = doc(db, "products", prodId);
            const prodSnap = await getDoc(prodRef);
            if (prodSnap.exists()) {
              batch.update(prodRef, {
                quantity: increment(-delta)
              });
            }
          }
        }
      } else {
        const saleRef = doc(collection(db, "sales"));
        batch.set(saleRef, { 
          ...saleData,
          createdAt: serverTimestamp() 
        });

        // DECREASE STOCK
        for (const item of selectedItems) {
          const prodRef = doc(db, "products", item.productId);
          batch.update(prodRef, {
            quantity: increment(-item.quantity)
          });
        }
      }

      await batch.commit();
      setLastSavedSale({ ...saleData, id: editingId || invoiceNo, createdAt: { toDate: () => new Date() } });
      setSaleFeedback({
        type: 'success',
        message: editingId
          ? (lang === 'ar' ? `تم حفظ تعديلات الفاتورة ${invoiceNo} وتحديث المخزون بنجاح` : `Invoice ${invoiceNo} updated and stock reconciled`)
          : (lang === 'ar' ? `تم حفظ الفاتورة ${invoiceNo} بنجاح` : `Invoice ${invoiceNo} saved successfully`)
      });
      return invoiceNo;
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, "sales");
    }
  };

  // Direct Save & Print (no confirmation modal)
  const handleDirectSaveAndPrint = async () => {
    if (savingInvoice) return;
    if (selectedItems.length === 0) {
      if (lastSavedSale) {
        handleThermalPrint(lastSavedSale);
        setSaleFeedback({
          type: 'success',
          message: lang === 'ar'
            ? `تمت طباعة آخر فاتورة محفوظة (${lastSavedSale.invoiceNo})`
            : `Printed last saved invoice (${lastSavedSale.invoiceNo})`
        });
      } else {
        setSaleFeedback({
          type: 'error',
          message: lang === 'ar' ? "برجاء إضافة صنف واحد على الأقل قبل الحفظ والطباعة" : "Please add at least one item before saving and printing"
        });
      }
      return;
    }
    setSavingInvoice(true);
    try {
      const savedInvoiceNo = await handleSaveSales();
      if (savedInvoiceNo) {
        handlePrint(undefined, savedInvoiceNo);
        clearSale();
      }
    } finally {
      setSavingInvoice(false);
    }
  };

  // Direct Quick Save (no confirmation modal, no print)
  const handleDirectQuickSave = async () => {
    if (savingInvoice) return;
    if (selectedItems.length === 0) {
      setSaleFeedback({
        type: 'error',
        message: lang === 'ar' ? "برجاء إضافة صنف واحد على الأقل قبل الحفظ السريع" : "Please add at least one item before quick saving"
      });
      return;
    }
    setSavingInvoice(true);
    try {
      const savedInvoiceNo = await handleSaveSales();
      if (savedInvoiceNo) {
        clearSale();
      }
    } finally {
      setSavingInvoice(false);
    }
  };

  // Direct Printer button (prints current cart or reprints last saved invoice)
  const handleQuickPrint = () => {
    if (selectedItems.length > 0) {
      handlePrint();
    } else if (lastSavedSale) {
      handleThermalPrint(lastSavedSale);
      setSaleFeedback({
        type: 'success',
        message: lang === 'ar'
          ? `تمت طباعة آخر فاتورة (${lastSavedSale.invoiceNo})`
          : `Printed last invoice (${lastSavedSale.invoiceNo})`
      });
    } else {
      setSaleFeedback({
        type: 'error',
        message: lang === 'ar' ? "السلة فارغة — أضف أصنافاً للطباعة" : "Cart is empty — add items to print"
      });
    }
  };

  const directSaveAndPrintRef = useRef(handleDirectSaveAndPrint);
  const directQuickSaveRef = useRef(handleDirectQuickSave);
  directSaveAndPrintRef.current = handleDirectSaveAndPrint;
  directQuickSaveRef.current = handleDirectQuickSave;

  // Keyboard shortcuts for Sales POS:
  // - F10 or Ctrl+P: Save & Print directly (without confirmation) / Print last invoice
  // - Ctrl+S or Alt+Enter: Quick Save directly (without confirmation)
  useEffect(() => {
    const onSalesKeyDown = (e: KeyboardEvent) => {
      if (previewInvoice || saleToDelete || showConfirmSaveModal) return;
      const key = e.key.toLowerCase();

      if (!showForm) {
        if (e.key === 'F10') {
          e.preventDefault();
          e.stopPropagation();
          clearSale();
          setShowForm(true);
        }
        return;
      }

      if (e.key === 'F10' || ((e.ctrlKey || e.metaKey) && key === 'p')) {
        e.preventDefault();
        e.stopPropagation();
        directSaveAndPrintRef.current();
        return;
      }

      if (((e.ctrlKey || e.metaKey) && key === 's') || (e.altKey && e.key === 'Enter')) {
        e.preventDefault();
        e.stopPropagation();
        directQuickSaveRef.current();
      }
    };

    window.addEventListener('keydown', onSalesKeyDown, true);
    return () => window.removeEventListener('keydown', onSalesKeyDown, true);
  }, [showForm, previewInvoice, saleToDelete, showConfirmSaveModal]);

  const handleBarcodeSearch = (code: string) => {
    const prod = products.find(p => p.code === code || p.serialNo === code || p.barcode === code);
    if (prod) {
      handleAddItem(prod.id);
      setBarcodeInput("");
      setSaleFeedback({
        type: 'success',
        message: lang === 'ar' ? `تمت إضافة: ${prod.name}` : `Added: ${prod.name}`
      });
    } else {
      setSaleFeedback({
        type: 'error',
        message: lang === 'ar' ? 'لم يتم العثور على صنف بهذا الباركود' : 'No product found with this barcode'
      });
    }
  };

  const downloadPDF = async (sale: any) => {
    const element = document.getElementById(`invoice-render-${sale.id}`);
    if (!element) return;
    
    // Temporarily show the element if it's hidden
    const originalDisplay = element.style.display;
    element.style.display = 'block';
    
    try {
      const canvas = await html2canvas(element, { scale: 2 });
      const imgData = canvas.toDataURL('image/png');
      const pdf = new jsPDF('p', 'mm', 'a4');
      const imgProps = pdf.getImageProperties(imgData);
      const pdfWidth = pdf.internal.pageSize.getWidth();
      const pdfHeight = (imgProps.height * pdfWidth) / imgProps.width;
      
      pdf.addImage(imgData, 'PNG', 0, 0, pdfWidth, pdfHeight);
      pdf.save(`${sale.invoiceNo}.pdf`);
    } catch (err) {
      console.error("PDF Error:", err);
    } finally {
      element.style.display = originalDisplay;
    }
  };

  const handleThermalPrint = (sale: any, printerConfig?: any) => {
    // Determine printer settings
    const pc = printerConfig || (settings?.printers?.length > 0 ? settings.printers[0] : { type: '80mm', showLogo: true });
    const pWidth = pc.type || '80mm';
    const showLogo = pc.showLogo !== false;
    const companyHeader = settings?.companyName || "SAM ERP";

    const receiptHtml = `
      <!DOCTYPE html>
      <html dir="${lang === 'ar' ? 'rtl' : 'ltr'}">
      <head>
        <meta charset="UTF-8">
        <style>
          @import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;700;900&family=JetBrains+Mono:wght@400;700&display=swap');
          @page { margin: 0; }
          body { 
            font-family: 'Cairo', sans-serif; 
            width: ${pWidth}; 
            margin: 0; 
            padding: 4mm; 
            font-size: 11px;
            line-height: 1.4;
            color: #000;
          }
          .mono { font-family: 'JetBrains Mono', monospace; }
          .center { text-align: center; }
          .bold { font-weight: bold; }
          .line { border-top: 1px dashed #000; margin: 8px 0; }
          table { width: 100%; border-collapse: collapse; }
          th { text-align: ${lang === 'ar' ? 'right' : 'left'}; border-bottom: 1px solid #000; padding: 2px 0; font-size: 10px; }
          td { padding: 4px 0; }
          .total-row { display: flex; justify-content: space-between; margin: 4px 0; font-size: 12px; }
          .logo { max-width: 40mm; max-height: 20mm; margin: 0 auto 5px; display: block; }
          .header-name { font-size: 16px; font-weight: 900; margin-bottom: 2px; }
          .footer { margin-top: 15px; font-size: 10px; color: #444; }
        </style>
      </head>
      <body>
        <div class="center">
          ${showLogo && (logo || settings?.logoPath) ? `<img src="${getLogoSrc(logo || settings.logoPath, logoTimestamp || Date.now())}" class="logo" />` : ''}
          <div class="header-name">${companyName || settings?.companyName || (lang === 'ar' ? 'فاتورة مبيعات' : 'Sales Invoice')}</div>
          <div class="bold">${lang === 'ar' ? 'فاتورة مبيعات' : 'Sales Receipt'}</div>
        </div>
        
        <div class="line"></div>
        
        <div style="font-size: 10px">
          <div><strong>${lang === 'ar' ? 'رقم الفاتورة:' : 'Inv #:'}</strong> <span class="mono">${sale.invoiceNo}</span></div>
          <div><strong>${lang === 'ar' ? 'التاريخ:' : 'Date:'}</strong> <span class="mono">${sale.createdAt?.toDate ? sale.createdAt.toDate().toLocaleString() : new Date().toLocaleString()}</span></div>
          <div><strong>${lang === 'ar' ? 'العميل:' : 'Cust:'}</strong> ${sale.customerName}</div>
        </div>
        
        <div class="line"></div>
        
        <table>
          <thead>
            <tr>
              <th style="width: 50%">${lang === 'ar' ? 'الصنف' : 'Item'}</th>
              <th>${lang === 'ar' ? 'الكمية' : 'Qty'}</th>
              <th style="text-align: right">${lang === 'ar' ? 'الإجمالي' : 'Total'}</th>
            </tr>
          </thead>
          <tbody>
            ${(sale.items || []).map((item: any) => `
              <tr>
                <td>${item.name}</td>
                <td class="mono">${item.quantity}</td>
                <td style="text-align: right" class="mono">${(item.price * item.quantity).toLocaleString()}</td>
              </tr>
            `).join('')}
          </tbody>
        </table>
        
        <div class="line"></div>
        
        <div class="total-row">
          <span class="bold">${lang === 'ar' ? 'الإجمالي:' : 'Total:'}</span>
          <span class="bold mono">${(sale.total || 0).toLocaleString()} ${curr}</span>
        </div>
        <div class="total-row">
          <span>${lang === 'ar' ? 'المدفوع:' : 'Paid:'}</span>
          <span class="mono">${(sale.paidAmount || 0).toLocaleString()} ${curr}</span>
        </div>
        <div class="total-row">
          <span class="bold">${lang === 'ar' ? 'المتبقي:' : 'Balance:'}</span>
          <span class="bold mono">${(sale.remainingAmount || 0).toLocaleString()} ${curr}</span>
        </div>
        
        <div class="line"></div>
        
        <div class="center footer">
          ${lang === 'ar' ? 'شكراً لزيارتكم' : 'Thank you for your visit'}
          <div style="margin-top: 5px; font-size: 8px; opacity: 0.5;">Powered by SAM ERP</div>
        </div>
      </body>
      </html>
    `;

    if (printFrameRef.current) {
      const frame = printFrameRef.current;
      const frameDoc = frame.contentDocument || frame.contentWindow?.document;
      if (frameDoc) {
        frameDoc.open();
        frameDoc.write(receiptHtml);
        frameDoc.close();
        setTimeout(() => {
          frame.contentWindow?.print();
        }, 500);
      }
    }
  };

  const shareWhatsApp = (sale: any) => {
    const text = lang === 'ar' 
      ? `فاتورة مبيعات: ${sale.invoiceNo}\nالعميل: ${sale.customerName}\nالإجمالي: ${sale.total} ${curr}\nالحالة: ${sale.status === 'paid' ? 'مدفوعة' : 'محجوزة'}`
      : `Sales Invoice: ${sale.invoiceNo}\nCustomer: ${sale.customerName}\nTotal: ${sale.total} ${curr}\nStatus: ${sale.status}`;
    window.open(`https://wa.me/?text=${encodeURIComponent(text)}`, '_blank');
  };

  const shareEmail = (sale: any) => {
    const subject = `${lang === 'ar' ? 'فاتورة رقم' : 'Invoice #'} ${sale.invoiceNo}`;
    const body = lang === 'ar'
      ? `تم إصدار فاتورة للعميل ${sale.customerName} بمبلغ ${sale.total} ${curr}`
      : `Invoice issued for ${sale.customerName} with total ${sale.total} ${curr}`;
    window.location.href = `mailto:?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(body)}`;
  };

  const applySalesDatePreset = (preset: 'today' | '7d' | '30d' | 'all') => {
    if (preset === 'all') {
      setStartDate("");
      setEndDate("");
      return;
    }
    const now = new Date();
    const toStr = now.toISOString().split('T')[0];
    const from = new Date(now);
    if (preset === '7d') from.setDate(from.getDate() - 6);
    else if (preset === '30d') from.setDate(from.getDate() - 29);
    setStartDate(from.toISOString().split('T')[0]);
    setEndDate(toStr);
  };

  const getPaymentMethodArabic = (method?: string) => {
    switch (method) {
      case 'cash': return lang === 'ar' ? 'نقدي' : 'Cash';
      case 'card': return lang === 'ar' ? 'بطاقة / فيزا' : 'Card';
      case 'bank': return lang === 'ar' ? 'تحويل بنكي' : 'Bank';
      case 'vodafone': return lang === 'ar' ? 'فودافون كاش' : 'Vodafone Cash';
      case 'instapay': return lang === 'ar' ? 'انستا باي' : 'InstaPay';
      case 'mixed': return lang === 'ar' ? 'دفع مختلط' : 'Mixed';
      default: return method || (lang === 'ar' ? 'نقدي' : 'Cash');
    }
  };

  const matchSaleQuery = (sale: any, qRaw: string) => {
    const q = qRaw.trim().toLowerCase();
    if (!q) return true;
    const itemMatch = Array.isArray(sale.items) && sale.items.some((it: any) =>
      String(it.name || '').toLowerCase().includes(q)
    );
    return (
      String(sale.invoiceNo || '').toLowerCase().includes(q) ||
      String(sale.customerName || '').toLowerCase().includes(q) ||
      String(sale.customerPhone || '').toLowerCase().includes(q) ||
      String(sale.createdBy || '').toLowerCase().includes(q) ||
      String(sale.note || '').toLowerCase().includes(q) ||
      String(sale.paymentMethod || '').toLowerCase().includes(q) ||
      getPaymentMethodArabic(sale.paymentMethod).toLowerCase().includes(q) ||
      String(sale.total ?? sale.amount ?? '').includes(q) ||
      itemMatch
    );
  };

  // Applied Filtering and Sorting (Upgraded Multi-Field Invoice Search)
  const filteredSales = useMemo(() => {
    const minVal = minAmountFilter !== "" ? parseFloat(minAmountFilter) : null;
    const maxVal = maxAmountFilter !== "" ? parseFloat(maxAmountFilter) : null;

    return sales.filter(sale => {
      const saleDate = sale.createdAt?.toDate ? sale.createdAt.toDate() : null;
      const matchesQuery = matchSaleQuery(sale, searchCustomer);
      const matchesPayment =
        paymentMethodFilter === "all" ||
        (sale.paymentMethod || 'cash') === paymentMethodFilter;

      const saleTotal = Number(sale.total ?? sale.amount ?? 0);
      const matchesMin = minVal === null || Number.isNaN(minVal) || saleTotal >= minVal;
      const matchesMax = maxVal === null || Number.isNaN(maxVal) || saleTotal <= maxVal;

      let matchesDate = true;
      if (saleDate) {
        if (startDate) {
          const start = new Date(startDate);
          start.setHours(0, 0, 0, 0);
          if (saleDate < start) matchesDate = false;
        }
        if (endDate) {
          const end = new Date(endDate);
          end.setHours(23, 59, 59, 999);
          if (saleDate > end) matchesDate = false;
        }
      } else if (startDate || endDate) {
        matchesDate = false;
      }

      return matchesQuery && matchesDate && matchesPayment && matchesMin && matchesMax;
    }).sort((a, b) => {
      let valA = a[sortField];
      let valB = b[sortField];

      if (sortField === 'createdAt') {
        valA = a.createdAt?.toDate?.()?.getTime() || 0;
        valB = b.createdAt?.toDate?.()?.getTime() || 0;
      }

      if (valA < valB) return sortOrder === 'asc' ? -1 : 1;
      if (valA > valB) return sortOrder === 'asc' ? 1 : -1;
      return 0;
    });
  }, [sales, searchCustomer, startDate, endDate, paymentMethodFilter, minAmountFilter, maxAmountFilter, sortField, sortOrder]);

  const filteredProducts = useMemo(() => {
    return products.filter(p => 
      (selectedCategory === 'all' || p.categoryName === selectedCategory) && 
      (productSearch === "" || p.name.toLowerCase().includes(productSearch.toLowerCase()))
    );
  }, [products, selectedCategory, productSearch]);

  const toggleSort = (field: string) => {
    if (sortField === field) {
      setSortOrder(sortOrder === 'asc' ? 'desc' : 'asc');
    } else {
      setSortField(field);
      setSortOrder('asc');
    }
  };

  return (
    <Card className="p-4 border-2 border-slate-100">
      <div className="flex flex-wrap justify-between items-center gap-3 mb-4">
        <h3 className="font-bold text-lg flex items-center gap-2 text-green-700">
          <DollarSign size={20}/> {t.sales}
        </h3>
        <div className="flex flex-wrap items-center gap-2">
          {onOpenHeldSales && (
            <button
              type="button"
              onClick={onOpenHeldSales}
              className="bg-amber-50 text-amber-800 border border-amber-200 px-4 py-2.5 rounded-xl text-xs font-black flex items-center gap-2 hover:bg-amber-100 transition-all shadow-sm active:scale-95"
            >
              <Clock size={15} className="text-amber-600" />
              {lang === 'ar' ? 'حجوزات الفواتير' : 'Held Invoices'}
              <span className="px-2 py-0.5 rounded-full bg-amber-500 text-white text-[10px] font-mono">
                {heldSalesCount}
              </span>
            </button>
          )}
          <button 
            onClick={() => {
              if (showForm) resetForm();
              else {
                clearSale();
                setShowForm(true);
              }
            }}
            className="bg-green-600 text-white px-5 py-2.5 rounded-xl text-sm font-black flex items-center gap-2 hover:bg-green-700 transition-all shadow-md active:scale-95"
          >
            {showForm ? (lang === 'ar' ? 'إغلاق' : 'Close') : (
              <><PlusCircle size={16}/> {lang === 'ar' ? 'فاتورة جديدة (الشاشة الكاملة)' : 'New Full-Screen Sale'}</>
            )}
          </button>
        </div>
      </div>

      {saleFeedback && !showForm && (
        <div className={`mb-4 p-3.5 rounded-xl text-xs font-bold flex items-center justify-between gap-2 ${saleFeedback.type === 'success' ? 'bg-emerald-50 text-emerald-700 border border-emerald-200' : 'bg-rose-50 text-rose-700 border border-rose-200'}`}>
          <div className="flex items-center gap-2">
            {saleFeedback.type === 'success' ? <CheckCircle2 size={16}/> : <AlertTriangle size={16}/>}
            <span>{saleFeedback.message}</span>
          </div>
          <button type="button" onClick={() => setSaleFeedback(null)} className="opacity-60 hover:opacity-100">
            <X size={14}/>
          </button>
        </div>
      )}

      {!showForm && (
        <div className="flex gap-2 mb-6 p-1.5 bg-slate-100/50 rounded-2xl border border-slate-100">
          <button 
            onClick={() => setSalesTab('history')}
            className={`flex-1 py-3 px-4 rounded-xl text-xs font-black uppercase transition-all flex items-center justify-center gap-2 ${salesTab === 'history' ? 'bg-white text-green-600 shadow-sm' : 'text-slate-400 hover:bg-slate-100'}`}
          >
            <DollarSign size={16}/>
            {lang === 'ar' ? 'سجل المبيعات' : 'Sales History'}
          </button>
          {onOpenHeldSales && (
            <button
              type="button"
              onClick={onOpenHeldSales}
              className="flex-1 py-3 px-4 rounded-xl text-xs font-black uppercase transition-all flex items-center justify-center gap-2 text-amber-700 hover:bg-amber-50"
            >
              <Clock size={16} />
              {lang === 'ar' ? 'حجوزات الفواتير' : 'Held Invoices'}
              <span className="px-1.5 py-0.5 rounded-full bg-amber-500 text-white text-[10px]">
                {heldSalesCount}
              </span>
            </button>
          )}
          <button 
            onClick={() => setSalesTab('returns')}
            className={`flex-1 py-3 px-4 rounded-xl text-xs font-black uppercase transition-all flex items-center justify-center gap-2 ${salesTab === 'returns' ? 'bg-white text-rose-600 shadow-sm' : 'text-slate-400 hover:bg-slate-100'}`}
          >
            <RefreshCcw size={16}/>
            {lang === 'ar' ? 'سجل المرتجعات' : 'Returns History'}
          </button>
        </div>
      )}

      {showForm && (
        <Card className="fixed inset-0 z-[80] w-full h-[100dvh] rounded-none border-none bg-slate-100 overflow-hidden flex flex-col pt-0">
          <div className="bg-white border-b px-3 sm:px-4 py-2.5 sm:py-3 flex flex-wrap justify-between items-center gap-2 shadow-sm shrink-0">
            <h3 className="font-black text-slate-800 flex items-center gap-2 text-sm sm:text-base min-w-0">
              <ShoppingCart className="text-green-600 shrink-0" size={20}/> 
              <span className="truncate">
                {editingId ? (lang === 'ar' ? 'تعديل فاتورة مبيعات' : 'Edit Sales Invoice') : (lang === 'ar' ? 'شاشة المبيعات الكاملة (نقطة البيع)' : 'Full-Screen POS Sales')}
              </span>
              {editingId && (
                <span className="px-2 py-0.5 rounded-full bg-amber-100 text-amber-800 text-[10px] font-black shrink-0">
                  {lang === 'ar' ? 'وضع التعديل' : 'Editing'}
                </span>
              )}
            </h3>
            <div className="flex flex-wrap items-center gap-1.5 sm:gap-2">
              <button
                type="button"
                onClick={handleDirectSaveAndPrint}
                disabled={savingInvoice}
                title={lang === 'ar' ? 'حفظ وطباعة مباشرة بدون تأكيد (F10 أو Ctrl+P)' : 'Save & Print immediately (F10 / Ctrl+P)'}
                className="hidden sm:inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-black shadow-sm transition-all active:scale-95 disabled:opacity-50"
              >
                <Printer size={14} />
                <span>{lang === 'ar' ? 'طابعة / حفظ وطباعة' : 'Save & Print'}</span>
                <kbd className="px-1.5 py-0.5 rounded bg-white/20 text-[10px] font-mono">F10</kbd>
              </button>
              <button
                type="button"
                onClick={handleDirectQuickSave}
                disabled={savingInvoice}
                title={lang === 'ar' ? 'حفظ سريع بدون تأكيد (Ctrl+S)' : 'Quick Save without confirmation (Ctrl+S)'}
                className="hidden sm:inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-teal-700 hover:bg-teal-800 text-white text-xs font-black shadow-sm transition-all active:scale-95 disabled:opacity-50"
              >
                <Zap size={14} />
                <span>{lang === 'ar' ? 'حفظ سريع' : 'Quick Save'}</span>
                <kbd className="px-1.5 py-0.5 rounded bg-white/20 text-[10px] font-mono">Ctrl+S</kbd>
              </button>
              {onOpenHeldSales && (
                <button
                  type="button"
                  onClick={() => {
                    setShowForm(false);
                    onOpenHeldSales();
                  }}
                  className="min-h-[38px] px-2.5 sm:px-3 py-1.5 rounded-xl bg-amber-50 hover:bg-amber-100 text-amber-800 border border-amber-200 text-xs font-black flex items-center gap-1.5 transition-all"
                >
                  <Clock size={14} />
                  <span>{lang === 'ar' ? 'الحجوزات' : 'Held'} ({heldSalesCount})</span>
                </button>
              )}
              <button
                type="button"
                onClick={resetForm}
                className="min-h-[38px] px-2.5 sm:px-3 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-black flex items-center gap-1.5 transition-all"
              >
                <FileText size={14} />
                <span>{lang === 'ar' ? 'سجل الفواتير' : 'Invoices'}</span>
              </button>
              <button onClick={resetForm} aria-label={lang === 'ar' ? 'إغلاق' : 'Close'} className="min-w-[38px] min-h-[38px] p-2 hover:bg-slate-100 rounded-full transition-all text-slate-400 flex items-center justify-center">
                <X size={22}/>
              </button>
            </div>
          </div>
          {saleFeedback && (
            <div className={`px-4 py-2 text-xs font-bold flex items-center justify-between shrink-0 ${saleFeedback.type === 'success' ? 'bg-emerald-50 text-emerald-700 border-b border-emerald-200' : 'bg-rose-50 text-rose-700 border-b border-rose-200'}`}>
              <span>{saleFeedback.message}</span>
              <button type="button" onClick={() => setSaleFeedback(null)}><X size={14}/></button>
            </div>
          )}

          <div className="flex-1 min-h-0 flex flex-col md:flex-row overflow-hidden relative">
            {/* SIDEBAR 1: CATEGORIES (Horizontal strip on mobile, Vertical sidebar on tablet/desktop) */}
            <aside className="w-full md:w-32 lg:w-36 bg-white border-b md:border-b-0 md:border-r md:rtl:border-r-0 md:rtl:border-l border-slate-200 flex flex-col md:min-h-0 shrink-0 shadow-sm">
              <div className="hidden md:flex px-2 py-2 border-b border-slate-200 bg-slate-50 items-center justify-between shrink-0">
                <span className="text-xs font-black text-slate-700 flex items-center gap-1">
                  <Tag size={13} className="text-green-600" />
                  {lang === 'ar' ? 'الأقسام' : 'Categories'}
                </span>
                <span className="px-1.5 py-0.5 rounded-full bg-green-100 text-green-700 text-[10px] font-black font-mono">
                  {categories.length + 1}
                </span>
              </div>
              <div className="flex md:flex-col gap-1.5 overflow-x-auto md:overflow-x-hidden md:overflow-y-scroll pos-scrollbar p-1.5 md:flex-1 md:min-h-0">
                <button 
                  type="button"
                  onClick={() => setSelectedCategory("all")}
                  className={`shrink-0 md:w-full min-h-[36px] px-2.5 py-1.5 md:p-2 rounded-xl text-start transition-all flex items-center justify-between gap-1.5 whitespace-nowrap md:whitespace-normal ${selectedCategory === 'all' ? 'bg-green-600 text-white shadow-md' : 'bg-slate-50 text-slate-700 border border-slate-200 hover:bg-green-50 hover:border-green-200'}`}
                >
                  <span className="text-xs font-black truncate">{lang === 'ar' ? 'كل الأقسام' : 'All'}</span>
                  <span className={`text-[10px] font-mono px-1.5 py-0.5 rounded-md shrink-0 ${selectedCategory === 'all' ? 'bg-white/20 text-white' : 'bg-white text-slate-500'}`}>
                    {products.length}
                  </span>
                </button>
                {categories.map(cat => {
                  const catCount = products.filter(p => p.categoryName === cat.name || p.category === cat.name).length;
                  return (
                    <button 
                      type="button"
                      key={cat.id}
                      onClick={() => setSelectedCategory(cat.name)}
                      className={`shrink-0 md:w-full min-h-[36px] px-2.5 py-1.5 md:p-2 rounded-xl text-start transition-all flex items-center justify-between gap-1.5 whitespace-nowrap md:whitespace-normal ${selectedCategory === cat.name ? 'bg-green-600 text-white shadow-md' : 'bg-white text-slate-700 border border-slate-200 hover:bg-green-50 hover:border-green-200 shadow-sm'}`}
                    >
                      <span className="text-xs font-black truncate">{cat.name}</span>
                      <span className={`text-[10px] font-mono px-1.5 py-0.5 rounded-md shrink-0 ${selectedCategory === cat.name ? 'bg-white/20 text-white' : 'bg-slate-100 text-slate-500'}`}>
                        {catCount}
                      </span>
                    </button>
                  );
                })}
              </div>
            </aside>

            {/* SIDEBAR 2: PRODUCTS / ITEMS */}
            <section className="flex-1 md:flex-none md:w-[44%] lg:w-[43%] xl:w-[41%] min-w-0 min-h-0 flex flex-col bg-slate-50 border-b md:border-b-0 md:border-r md:rtl:border-r-0 md:rtl:border-l border-slate-200">
              <div className="p-2 md:p-2.5 bg-white border-b border-slate-200 shrink-0 space-y-1.5">
                <div className="flex items-center justify-between gap-2">
                  <span className="text-sm font-black text-slate-800 flex items-center gap-1.5 min-w-0">
                    <Package size={16} className="text-green-600 shrink-0" />
                    <span className="truncate">{lang === 'ar' ? 'الأصناف والمنتجات' : 'Products & Items'}</span>
                    {selectedCategory !== 'all' && (
                      <span className="px-2 py-0.5 rounded-full bg-green-50 text-green-700 text-[11px] font-black border border-green-200 shrink-0">
                        {selectedCategory}
                      </span>
                    )}
                  </span>
                  <span className="px-2 py-0.5 rounded-full bg-slate-100 text-slate-700 text-[11px] font-black font-mono shrink-0">
                    {filteredProducts.length} {lang === 'ar' ? 'صنف' : 'items'}
                  </span>
                </div>
                <div className="grid grid-cols-1 lg:grid-cols-2 gap-1.5">
                  <div className="relative">
                    <Search className="absolute left-2.5 top-1/2 -translate-y-1/2 text-slate-400" size={15}/>
                    <input 
                      value={productSearch}
                      onChange={(e) => setProductSearch(e.target.value)}
                      className="w-full pl-8 pr-2.5 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs sm:text-sm font-bold focus:bg-white focus:border-green-500 transition-all outline-none"
                      placeholder={lang === 'ar' ? "البحث بالاسم أو السعر..." : "Search products..."}
                    />
                  </div>
                  <div className="relative hidden md:block">
                    <BarcodeIcon className="absolute left-2.5 top-1/2 -translate-y-1/2 text-slate-400" size={15}/>
                    <input 
                      value={barcodeInput}
                      onChange={(e) => setBarcodeInput(e.target.value)}
                      onKeyDown={(e) => e.key === 'Enter' && handleBarcodeSearch(barcodeInput)}
                      className="w-full pl-8 pr-2.5 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs sm:text-sm font-bold focus:bg-white focus:border-green-500 outline-none"
                      placeholder={lang === 'ar' ? "مسح الباركود + Enter..." : "Scan barcode + Enter..."}
                    />
                  </div>
                </div>
              </div>

              <div className="flex-1 min-h-0 overflow-y-scroll pos-scrollbar p-1.5 md:p-2 pb-24 md:pb-3">
                <div className="bg-white rounded-xl shadow-sm border border-slate-200 overflow-x-auto">
                  <table className="w-full text-start text-xs sm:text-sm">
                    <thead className="bg-slate-100 text-slate-700 font-black uppercase text-[11px] sticky top-0 z-10 border-b border-slate-200">
                      <tr>
                        <th className="p-2">{lang === 'ar' ? 'الصنف' : 'Product'}</th>
                        <th className="p-2">{lang === 'ar' ? 'السعر' : 'Price'}</th>
                        <th className="p-2 text-center">{lang === 'ar' ? 'المخزون' : 'Stock'}</th>
                        <th className="p-2 text-end">{lang === 'ar' ? 'إضافة' : 'Add'}</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {filteredProducts.map(p => {
                        const isOfferActive = p.offerPrice && p.offerPrice > 0 && p.offerExpiry && (new Date(p.offerExpiry).setHours(23,59,59,999) >= new Date().getTime());
                        const inCartItem = selectedItems.find(i => i.productId === p.id);
                        return (
                        <tr key={p.id} className={`hover:bg-green-50/40 transition-colors ${inCartItem ? 'bg-emerald-50/30' : ''}`}>
                          <td className="p-2 font-black text-slate-800 text-xs sm:text-sm leading-snug">
                            <div className="flex items-center gap-1.5 flex-wrap">
                              <span>{p.name}</span>
                              {inCartItem && (
                                <span className="px-1.5 py-0.5 rounded-full bg-green-600 text-white text-[11px] font-black font-mono">
                                  ×{inCartItem.quantity}
                                </span>
                              )}
                            </div>
                            {isOfferActive && (
                              <span className="block text-[10px] text-amber-600 font-bold uppercase tracking-tight bg-amber-50 px-1.5 py-0.5 rounded w-fit mt-0.5">
                                {t.offerActive}
                              </span>
                            )}
                          </td>
                          <td className="p-2 font-black text-xs sm:text-sm whitespace-nowrap">
                            {isOfferActive ? (
                              <div className="flex flex-col">
                                <span className="text-green-600 font-mono font-black">{p.offerPrice} {curr}</span>
                                <span className="text-[11px] text-slate-300 line-through font-mono">{p.sellingPrice} {curr}</span>
                              </div>
                            ) : (
                              <span className="text-green-600 font-mono font-black">{p.sellingPrice} {curr}</span>
                            )}
                          </td>
                          <td className="p-2 text-center text-slate-600 font-mono font-black text-xs sm:text-sm">{p.quantity || 0}</td>
                          <td className="p-2 text-end">
                            <button 
                              type="button"
                              onClick={() => handleAddItem(p.id)}
                              className="min-h-[34px] bg-green-600 text-white px-2.5 sm:px-3 py-1.5 rounded-lg font-black text-xs hover:bg-green-700 transition-all active:scale-95 shadow-sm whitespace-nowrap"
                            >
                              {lang === 'ar' ? '+ إضافة' : '+ Add'}
                            </button>
                          </td>
                        </tr>
                      )})}
                      {filteredProducts.length === 0 && (
                        <tr>
                          <td colSpan={4} className="p-10 text-center text-slate-400 font-bold text-sm">
                            {lang === 'ar' ? 'لا توجد أصناف مطابقة للبحث' : 'No matching products found'}
                          </td>
                        </tr>
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </section>

            {/* MOBILE FLOATING CART TRIGGER */}
            {!showCartMobile && (
              <button
                type="button"
                onClick={() => setShowCartMobile(true)}
                className="md:hidden fixed bottom-3 inset-x-3 mb-safe z-[85] bg-green-600 text-white py-3.5 px-5 rounded-2xl font-black text-sm shadow-2xl flex items-center justify-between active:scale-95"
              >
                <span className="flex items-center gap-2">
                  <ShoppingCart size={18} />
                  {lang === 'ar' ? `عرض السلة (${selectedItems.length})` : `View Cart (${selectedItems.length})`}
                </span>
                <span className="font-mono">{totalAmount.toLocaleString()} {curr}</span>
              </button>
            )}

            {/* SIDEBAR 3: COMPACT SALES CART WITH ITEMS PROMINENTLY VISIBLE */}
            <aside className={`
                w-full md:flex-1 min-w-0 h-full min-h-0 bg-white border-l border-slate-200 shadow-2xl flex flex-col 
                md:relative fixed inset-0 z-[90] md:z-auto transition-transform duration-300 transform
                ${showCartMobile ? 'translate-y-0' : 'translate-y-full md:translate-y-0'}
            `}>
              {/* Compact Cart Header */}
              <div className="px-3 py-1.5 border-b border-slate-200 flex justify-between items-center bg-slate-50 shrink-0">
                 <h3 className="font-black text-slate-800 flex items-center gap-1.5 text-base sm:text-lg tracking-tight">
                    <ShoppingCart className="text-green-600 shrink-0" size={18}/> 
                    <span>{lang === 'ar' ? 'سلة المبيعات' : 'Sales Cart'}</span>
                    <span className="px-2 py-0.5 rounded-full bg-green-600 text-white text-xs font-black font-mono">
                      {selectedItems.length}
                    </span>
                 </h3>
                 <div className="flex items-center gap-1.5">
                   {selectedItems.length > 0 && (
                     <button
                       type="button"
                       onClick={clearSale}
                       className="min-h-[30px] px-2.5 py-1 rounded-lg bg-rose-50 hover:bg-rose-100 text-rose-600 text-xs font-black transition-all"
                     >
                       {lang === 'ar' ? 'تفريغ' : 'Clear'}
                     </button>
                   )}
                   <button onClick={() => setShowCartMobile(false)} aria-label={lang === 'ar' ? 'إغلاق السلة' : 'Close Cart'} className="md:hidden min-w-[36px] min-h-[36px] p-1.5 hover:bg-slate-200 rounded-full transition-all text-slate-500 flex items-center justify-center">
                      <X size={20}/>
                   </button>
                 </div>
              </div>

              {/* Scrollable Cart Sidebar Body: CART ITEMS FIRST so added items are immediately visible */}
              <div className="flex-1 min-h-0 overflow-y-scroll pos-scrollbar flex flex-col">
                {/* CART ITEMS */}
                <div className="p-2 space-y-1.5 bg-slate-50/60 border-b border-slate-200">
                  <div className="flex items-center justify-between px-1">
                    <span className="text-xs font-black text-slate-700">
                      {lang === 'ar' ? 'الأصناف في السلة' : 'Cart Items'} ({selectedItems.length})
                    </span>
                    <span className="text-xs font-black text-slate-500 font-mono">
                      {selectedItems.reduce((sum, i) => sum + Number(i.quantity || 0), 0)} {lang === 'ar' ? 'قطعة' : 'pcs'}
                    </span>
                  </div>
                  {selectedItems.map(item => (
                    <div key={item.productId} className="bg-white px-2.5 py-2 rounded-xl border border-slate-200/90 shadow-sm flex flex-col gap-1.5 hover:border-green-300 transition-all">
                      <div className="flex justify-between items-center gap-2">
                        <div className="flex-1 min-w-0">
                          <p className="font-black text-slate-900 text-sm sm:text-base leading-tight truncate" title={item.name}>
                            {item.name}
                          </p>
                        </div>
                        <span className="font-mono font-black text-green-700 text-sm whitespace-nowrap shrink-0">
                          {(item.price * item.quantity).toLocaleString()} {curr}
                        </span>
                        <button onClick={() => handleRemoveItem(item.productId)} className="min-w-[28px] min-h-[28px] p-1 text-slate-300 hover:text-rose-500 hover:bg-rose-50 rounded-lg transition-all flex items-center justify-center shrink-0">
                          <Trash2 size={15}/>
                        </button>
                      </div>

                      <div className="flex items-center justify-between gap-2 bg-slate-50 px-1.5 py-1 rounded-lg">
                        <div className="flex items-center gap-1">
                          <button 
                            type="button"
                            onClick={() => setSelectedItems(prev => prev.map(i => i.productId === item.productId ? { ...i, price: Math.max(0, i.price - 1) } : i))}
                            className="w-6 h-6 flex items-center justify-center bg-white border border-slate-200 rounded text-slate-500 hover:text-green-600 transition-all"
                          >
                            <Minus size={12}/>
                          </button>
                          <input 
                            type="number" 
                            value={item.price}
                            step="0.01"
                            onChange={(e) => {
                              const val = parseFloat(e.target.value) || 0;
                              setSelectedItems(prev => prev.map(i => i.productId === item.productId ? { ...i, price: val } : i));
                            }}
                            className="w-16 bg-transparent text-sm font-black text-green-700 text-center outline-none font-mono"
                          />
                          <button 
                            type="button"
                            onClick={() => setSelectedItems(prev => prev.map(i => i.productId === item.productId ? { ...i, price: i.price + 1 } : i))}
                            className="w-6 h-6 flex items-center justify-center bg-white border border-slate-200 rounded text-slate-500 hover:text-green-600 transition-all"
                          >
                            <Plus size={12}/>
                          </button>
                        </div>

                        <div className="flex items-center gap-1 bg-white border border-slate-200 rounded-lg">
                          <button 
                            type="button"
                            onClick={() => setSelectedItems(prev => prev.map(i => i.productId === item.productId ? { ...i, quantity: Math.max(1, i.quantity - 1) } : i))}
                            className="w-7 h-7 flex items-center justify-center hover:bg-slate-50 text-slate-600"
                          >
                            <Minus size={14}/>
                          </button>
                          <input
                            type="number"
                            value={item.quantity}
                            min="1"
                            onChange={(e) => {
                              const val = parseInt(e.target.value) || 1;
                              setSelectedItems(prev => prev.map(i => i.productId === item.productId ? { ...i, quantity: Math.max(1, val) } : i));
                            }}
                            className="w-10 text-center text-sm font-black bg-transparent outline-none font-mono"
                          />
                          <button 
                            type="button"
                            onClick={() => {
                              const prod = products.find(p => p.id === item.productId);
                              const origQty = editingId
                                ? (originalEditingItems.find(i => i.productId === item.productId)?.quantity || 0)
                                : 0;
                              if (item.quantity + 1 > ((prod?.quantity || 0) + origQty)) return;
                              setSelectedItems(prev => prev.map(i => i.productId === item.productId ? { ...i, quantity: i.quantity + 1 } : i));
                            }}
                            className="w-7 h-7 flex items-center justify-center hover:bg-slate-50 text-slate-600"
                          >
                            <Plus size={14}/>
                          </button>
                        </div>
                      </div>
                    </div>
                  ))}
                  {selectedItems.length === 0 && (
                    <div className="flex flex-col items-center justify-center text-slate-300 py-5">
                      <ShoppingCart size={24} className="opacity-40 mb-1"/>
                      <p className="text-xs font-black text-slate-400">{lang === 'ar' ? 'السلة فارغة — اختر أصنافاً للإضافة' : 'Cart is empty'}</p>
                    </div>
                  )}
                </div>

                {/* Compact Warehouse & Safe Selectors */}
                <div className="p-2 border-b border-slate-100 grid grid-cols-2 gap-2">
                  <div className="min-w-0 space-y-0.5">
                    <label className="text-[11px] font-black text-slate-500">{lang === 'ar' ? 'المخزن' : 'Warehouse'}</label>
                    <select
                       value={selectedWarehouseId}
                       onChange={(e) => setSelectedWarehouseId(e.target.value)}
                       className="w-full px-2 py-1.5 bg-slate-50 border border-slate-200 rounded-lg text-xs sm:text-sm outline-none focus:border-green-500 transition-all font-black"
                    >
                       <option value="">{lang === 'ar' ? 'اختر مخزن' : 'Select'}</option>
                       {warehouses.map(w => <option key={w.id} value={w.id}>{w.name}</option>)}
                    </select>
                  </div>
                  <div className="min-w-0 space-y-0.5">
                    <label className="text-[11px] font-black text-slate-500">{lang === 'ar' ? 'الخزنة' : 'Safe'}</label>
                    <select
                       value={selectedSafeId}
                       onChange={(e) => setSelectedSafeId(e.target.value)}
                       className="w-full px-2 py-1.5 bg-slate-50 border border-slate-200 rounded-lg text-xs sm:text-sm outline-none focus:border-green-500 transition-all font-black"
                    >
                       <option value="">{lang === 'ar' ? 'اختر خزنة' : 'Select'}</option>
                       {safes.map(s => <option key={s.id} value={s.name}>{s.name}</option>)}
                    </select>
                  </div>
                </div>

                {/* Compact Customer Details */}
                <div className="p-2 border-b border-slate-100 space-y-1.5 bg-emerald-50/30">
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-[11px] font-black text-slate-600 truncate">
                      {lang === 'ar' ? 'بيانات العميل' : 'Customer Details'}
                    </span>
                    <button
                      type="button"
                      onClick={handleQuickAddCustomer}
                      disabled={savingQuickCustomer || !customer.trim()}
                      className="inline-flex items-center gap-1 px-2 py-1 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-[11px] font-black transition-all disabled:opacity-40 whitespace-nowrap shrink-0"
                    >
                      <UserPlus size={12} />
                      {lang === 'ar' ? 'حفظ العميل' : 'Save'}
                    </button>
                  </div>
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-1.5">
                    <div className="relative">
                      <UserIcon className="absolute left-2.5 top-1/2 -translate-y-1/2 text-slate-400" size={14}/>
                      <input 
                        list="pos-customers"
                        value={customer}
                        onChange={(e) => {
                          const val = e.target.value;
                          setCustomer(val);
                          const match = customers.find(c => c.name?.trim().toLowerCase() === val.trim().toLowerCase());
                          if (match?.phone) setCustomerPhone(match.phone);
                        }}
                        className="w-full pl-8 pr-2.5 py-1.5 bg-white border border-slate-200 rounded-lg text-xs sm:text-sm outline-none focus:border-green-500 transition-all font-bold"
                        placeholder={lang === 'ar' ? "اسم العميل" : "Customer Name"}
                      />
                      <datalist id="pos-customers">
                        {customers.map(c => <option key={c.id} value={c.name} />)}
                      </datalist>
                    </div>
                    <div className="relative">
                      <Smartphone className="absolute left-2.5 top-1/2 -translate-y-1/2 text-slate-400" size={14}/>
                      <input 
                        type="tel"
                        dir="ltr"
                        value={customerPhone}
                        onChange={(e) => setCustomerPhone(e.target.value)}
                        className="w-full pl-8 pr-2.5 py-1.5 bg-white border border-slate-200 rounded-lg text-xs sm:text-sm outline-none focus:border-green-500 transition-all font-bold"
                        placeholder={lang === 'ar' ? "رقم الهاتف" : "Phone"}
                      />
                    </div>
                  </div>
                </div>

                {/* COMPACT CHECKOUT DETAILS (Discount, Tax, Payments, Numpad, Note) */}
                <div className="p-2 bg-white space-y-2">
                  <div className="flex justify-between items-center text-sm font-black text-slate-600 px-0.5">
                    <span>{lang === 'ar' ? 'المجموع الفرعي' : 'Subtotal'}</span>
                    <span className="font-mono text-slate-900">{calculateSubtotal().toLocaleString()} {curr}</span>
                  </div>
                  
                  <div className="grid grid-cols-3 gap-1.5">
                     <div className="min-w-0 space-y-0.5">
                        <label className="text-[11px] font-black text-slate-500 block">{lang === 'ar' ? 'خصم' : 'Disc'}</label>
                        <input 
                          type="number"
                          value={discount}
                          onChange={(e) => setDiscount(e.target.value)}
                          placeholder="0"
                          className="w-full p-1.5 bg-rose-50/50 border border-rose-100 rounded-lg text-sm font-black outline-none text-rose-600 focus:ring-2 focus:ring-rose-200 transition-all text-center font-mono"
                        />
                     </div>
                     <div className="min-w-0 space-y-0.5 text-center">
                        <label className="text-[11px] font-black text-slate-500 flex items-center justify-center gap-0.5">
                          {lockTaxZero && <Lock size={11} className="text-emerald-600 shrink-0" />}
                          {lang === 'ar' ? 'ضريبة %' : 'Tax %'}
                        </label>
                        <input 
                          type="number"
                          value={effectiveTaxRate}
                          disabled={lockTaxZero}
                          onChange={(e) => {
                            if (lockTaxZero) return;
                            setTaxRate(parseFloat(e.target.value) || 0);
                          }}
                          className={`w-full p-1.5 border rounded-lg text-sm font-black outline-none transition-all text-center font-mono ${
                            lockTaxZero
                              ? 'bg-emerald-50/70 border-emerald-200 text-emerald-700 cursor-not-allowed'
                              : 'bg-blue-50/50 border-blue-100 text-blue-600 focus:ring-2 focus:ring-blue-200'
                          }`}
                        />
                     </div>
                     <div className="min-w-0 space-y-0.5">
                        <label className="text-[11px] font-black text-slate-500 block">{lang === 'ar' ? 'المدفوع' : 'Paid'}</label>
                        <input 
                          type="number"
                          value={paidAmount}
                          onChange={(e) => setPaidAmount(e.target.value)}
                          placeholder="0"
                          className="w-full p-1.5 bg-emerald-50/50 border border-emerald-200 rounded-lg text-sm font-black outline-none text-emerald-700 focus:ring-2 focus:ring-emerald-200 transition-all text-center font-mono"
                        />
                     </div>
                  </div>

                  {/* Persistent Lock Tax 0% Toggle */}
                  <button
                    type="button"
                    onClick={handleToggleLockTaxZero}
                    className={`w-full flex items-center justify-between px-2.5 py-1.5 rounded-lg border text-xs font-black transition-all ${
                      lockTaxZero
                        ? 'bg-emerald-50 border-emerald-200 text-emerald-700'
                        : 'bg-slate-50 border-slate-200 text-slate-600 hover:bg-slate-100'
                    }`}
                  >
                    <span className="flex items-center gap-1.5">
                      {lockTaxZero ? <Lock size={13} className="text-emerald-600" /> : <Unlock size={13} className="text-slate-400" />}
                      {lang === 'ar' ? 'تثبيت الضريبة 0%' : 'Lock Tax 0%'}
                    </span>
                    <span className={`px-2 py-0.5 rounded-full text-[10px] font-black ${
                      lockTaxZero ? 'bg-emerald-600 text-white' : 'bg-slate-200 text-slate-600'
                    }`}>
                      {lockTaxZero ? (lang === 'ar' ? 'مُفعّل' : 'ON') : (lang === 'ar' ? 'تفعيل' : 'OFF')}
                    </span>
                  </button>

                  {/* Split Payments List */}
                  {payments.length > 0 && (
                    <div className="space-y-1 pt-1 border-t border-slate-100">
                      <div className="text-[11px] font-black text-slate-500">{lang === 'ar' ? 'المدفوعات' : 'Payments Added'}</div>
                      <div className="space-y-1">
                        {payments.map((p, idx) => (
                          <div key={idx} className="flex justify-between items-center bg-green-50/50 p-1.5 rounded-lg text-xs border border-green-100/50">
                            <div className="flex items-center gap-1.5">
                              <CheckCircle2 size={14} className="text-green-500"/>
                              <span className="font-black">
                                {p.method === 'cash' ? (lang === 'ar' ? 'نقدي' : 'Cash') : 
                                 p.method === 'card' ? (lang === 'ar' ? 'فيزا' : 'Visa') : 
                                 p.method === 'bank' ? (lang === 'ar' ? 'تحويل' : 'Bank') : 
                                 p.method === 'vodafone' ? (lang === 'ar' ? 'فودافون' : 'Vodafone') : 'Insta'}
                              </span>
                            </div>
                            <div className="flex items-center gap-1.5">
                              <span className="font-black text-green-600 font-mono">{p.amount.toLocaleString()} {curr}</span>
                              <button onClick={() => removePayment(idx)} className="text-rose-400 hover:text-rose-600">
                                <XCircle size={15}/>
                              </button>
                            </div>
                          </div>
                        ))}
                      </div>
                    </div>
                  )}

                  <div className="flex items-center gap-1.5">
                    <button 
                      type="button"
                      onClick={() => setPaidAmount(remainingAmount > 0 ? remainingAmount.toString() : totalAmount.toString())}
                      className="flex-1 min-h-[34px] px-2.5 py-1.5 rounded-lg text-xs font-black transition-all bg-emerald-50 text-emerald-700 border border-emerald-200 hover:bg-emerald-100 active:scale-95 flex items-center justify-center gap-1.5 whitespace-nowrap"
                    >
                      <CheckCircle2 size={14}/>
                      {lang === 'ar' ? 'دفع كامل' : 'Pay Exact'}
                    </button>
                    <button 
                      type="button"
                      onClick={() => setShowNumpad(!showNumpad)}
                      className={`flex-1 min-h-[34px] px-2.5 py-1.5 rounded-lg text-xs font-black transition-all active:scale-95 flex items-center justify-center gap-1.5 whitespace-nowrap ${showNumpad ? 'bg-indigo-600 text-white shadow-sm' : 'bg-white text-indigo-600 border border-indigo-200 hover:bg-indigo-50'}`}
                    >
                      {showNumpad ? <Delete size={14}/> : <Hash size={14}/>}
                      {lang === 'ar' ? 'لوحة الدفع' : 'Pad'}
                    </button>
                  </div>

                  {/* NUMPAD & SPLIT PAYMENT METHODS (Conditional) */}
                  {showNumpad && (
                    <div className="space-y-2 bg-slate-50 p-2.5 rounded-xl border border-slate-200 animate-in slide-in-from-bottom-5 duration-300">
                      <div className="flex items-center gap-2">
                         <div className="flex-1 bg-white p-2 rounded-lg border border-green-500 flex justify-between items-center shadow-inner">
                            <span className="text-xs font-black text-slate-500">{lang === 'ar' ? 'المبلغ' : 'Amount'}</span>
                            <span className="text-lg font-black text-green-700 font-mono">{paidAmount || '0'}</span>
                         </div>
                      </div>

                      <div className="grid grid-cols-3 gap-1">
                        {[1, 2, 3, 4, 5, 6, 7, 8, 9, '.', 0].map(val => (
                          <button
                            type="button"
                            key={val}
                            onClick={() => {
                              if (val === '.') { if (!paidAmount.includes('.')) setPaidAmount(p => p + '.'); }
                              else { setPaidAmount(p => p + val); }
                            }}
                            className="bg-white p-2 rounded-lg font-black text-base border border-slate-200 hover:bg-slate-100 transition-all active:scale-90"
                          >
                            {val}
                          </button>
                        ))}
                        <button type="button" onClick={() => setPaidAmount(prev => prev.slice(0, -1))} className="bg-slate-200 p-2 rounded-lg flex items-center justify-center hover:bg-slate-300">
                          <Delete size={18}/>
                        </button>
                        <button type="button" onClick={() => setPaidAmount('')} className="bg-rose-100 text-rose-700 p-2 rounded-lg font-black text-xs hover:bg-rose-200 col-span-3">
                          {lang === 'ar' ? 'مسح' : 'CLS'}
                        </button>
                      </div>

                      <div className="grid grid-cols-3 sm:grid-cols-5 gap-1">
                         {[
                           { id: 'cash', labAr: 'نقدي', labEn: 'Cash', color: 'bg-green-600' },
                           { id: 'vodafone', labAr: 'فودافون', labEn: 'VF Cash', color: 'bg-rose-600' },
                           { id: 'instapay', labAr: 'انستا', labEn: 'Insta', color: 'bg-purple-600' },
                           { id: 'bank', labAr: 'بنك', labEn: 'Bank', color: 'bg-indigo-600' },
                           { id: 'card', labAr: 'فيزا', labEn: 'Visa', color: 'bg-blue-600' }
                         ].map(m => (
                           <button
                             type="button"
                             key={m.id}
                             onClick={() => addPayment(m.id)}
                             className={`p-1.5 rounded-lg text-white font-black text-xs shadow-sm transition-all active:scale-95 ${m.color}`}
                           >
                             {lang === 'ar' ? m.labAr : m.labEn}
                           </button>
                         ))}
                      </div>
                    </div>
                  )}

                  {/* Optional Hold / Reservation Note */}
                  <div>
                    <input
                      value={holdNote}
                      onChange={(e) => setHoldNote(e.target.value)}
                      placeholder={lang === 'ar' ? 'ملاحظة على الفاتورة (اختياري)...' : 'Invoice note (optional)...'}
                      className="w-full px-2.5 py-1.5 bg-slate-50 border border-slate-200 rounded-lg text-xs font-bold outline-none focus:border-indigo-400"
                    />
                  </div>
                </div>
              </div>

              {/* SLIM PINNED FOOTER: TOTAL + DIRECT SAVE & PRINT / QUICK SAVE */}
              <div className="shrink-0 px-2.5 py-2 pb-safe bg-white border-t border-slate-200 shadow-[0_-4px_12px_rgba(0,0,0,0.05)] space-y-1.5">
                <div className="flex items-center justify-between gap-2 px-0.5">
                  <div className="flex items-baseline gap-1.5 min-w-0">
                    <span className="text-[11px] font-black text-slate-500 whitespace-nowrap">{lang === 'ar' ? 'الإجمالي:' : 'Total:'}</span>
                    <span className="text-lg sm:text-xl font-black text-slate-900 font-mono leading-none tabular-nums">
                      {totalAmount.toLocaleString()} <span className="text-xs font-sans text-slate-500">{curr}</span>
                    </span>
                  </div>
                  <div className="flex items-baseline gap-1.5 min-w-0">
                    <span className="text-[11px] font-black text-slate-500 whitespace-nowrap">{lang === 'ar' ? 'المتبقي:' : 'Due:'}</span>
                    <span className={`text-base sm:text-lg font-black font-mono leading-none tabular-nums ${remainingAmount > 0 ? 'text-rose-600' : 'text-green-600'}`}>
                      {remainingAmount.toLocaleString()} <span className="text-xs font-sans">{curr}</span>
                    </span>
                  </div>
                </div>

                <div className="grid grid-cols-2 gap-1.5">
                  <button 
                    type="button"
                    disabled={savingInvoice}
                    onClick={handleDirectSaveAndPrint}
                    title={lang === 'ar' ? 'حفظ وطباعة مباشرة بدون تأكيد (F10 أو Ctrl+P)' : 'Save & Print immediately (F10 or Ctrl+P)'}
                    className="min-h-[38px] bg-emerald-600 hover:bg-emerald-700 text-white py-2 px-2.5 rounded-xl font-black text-xs sm:text-sm shadow-sm transition-all flex items-center justify-center gap-1.5 active:scale-95 disabled:opacity-50 whitespace-nowrap"
                  >
                    {savingInvoice ? (
                      <div className="w-4 h-4 border-2 border-white border-t-transparent rounded-full animate-spin" />
                    ) : (
                      <Printer size={15} />
                    )}
                    <span>{lang === 'ar' ? 'حفظ وطباعة' : 'Save & Print'}</span>
                    <kbd className="hidden xl:inline-block px-1.5 py-0.5 rounded bg-white/20 text-[10px] font-mono">F10</kbd>
                  </button>

                  <button 
                    type="button"
                    disabled={savingInvoice}
                    onClick={handleDirectQuickSave}
                    title={lang === 'ar' ? 'حفظ سريع بدون تأكيد أو طباعة (Ctrl+S)' : 'Quick Save without confirmation (Ctrl+S)'}
                    className="min-h-[38px] bg-teal-700 hover:bg-teal-800 text-white py-2 px-2.5 rounded-xl font-black text-xs sm:text-sm shadow-sm transition-all flex items-center justify-center gap-1.5 active:scale-95 disabled:opacity-50 whitespace-nowrap"
                  >
                    <Zap size={15} />
                    <span>{lang === 'ar' ? 'حفظ سريع' : 'Quick Save'}</span>
                    <kbd className="hidden xl:inline-block px-1.5 py-0.5 rounded bg-white/20 text-[10px] font-mono">Ctrl+S</kbd>
                  </button>
                </div>

                <div className="grid grid-cols-4 gap-1.5">
                  <button
                    type="button"
                    onClick={() => handleHoldInvoice(false, 'held')}
                    disabled={holding || selectedItems.length === 0}
                    className="min-h-[32px] py-1.5 px-1.5 rounded-lg bg-amber-500 hover:bg-amber-600 text-white font-black text-[11px] flex items-center justify-center gap-1 shadow-sm transition-all active:scale-95 disabled:opacity-50 whitespace-nowrap"
                  >
                    <Clock size={12} />
                    <span>{lang === 'ar' ? 'حجز' : 'Hold'}</span>
                  </button>
                  <button
                    type="button"
                    onClick={handleQuickPrint}
                    disabled={selectedItems.length === 0 && !lastSavedSale}
                    title={lang === 'ar' ? 'طباعة مباشرة على الطابعة' : 'Print directly'}
                    className="min-h-[32px] py-1.5 px-1.5 rounded-lg bg-blue-600 hover:bg-blue-700 text-white font-black text-[11px] flex items-center justify-center gap-1 shadow-sm transition-all active:scale-95 disabled:opacity-50 whitespace-nowrap"
                  >
                    <Printer size={12} />
                    <span>{lang === 'ar' ? 'طابعة' : 'Print'}</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => openPreviewForCart("80mm", false)}
                    disabled={selectedItems.length === 0}
                    className="min-h-[32px] py-1.5 px-1.5 rounded-lg bg-slate-900 hover:bg-black text-white font-black text-[11px] flex items-center justify-center gap-1 shadow-sm transition-all active:scale-95 disabled:opacity-50 whitespace-nowrap"
                  >
                    <Receipt size={12} />
                    <span>80mm</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => openPreviewForCart("a4", false)}
                    disabled={selectedItems.length === 0}
                    className="min-h-[32px] py-1.5 px-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white font-black text-[11px] flex items-center justify-center gap-1 shadow-sm transition-all active:scale-95 disabled:opacity-50 whitespace-nowrap"
                  >
                    <FileText size={12} />
                    <span>A4/PDF</span>
                  </button>
                </div>
              </div>
            </aside>
          </div>
        </Card>
      )}

      {/* Excel Workbook for Sales Invoices & Returns */}
      {!showForm && (
        salesTab === 'history' ? (
          <ErpExcelSheet
            lang={lang}
            titleAr="سجل فواتير المبيعات (صفحة إكسل)"
            titleEn="Sales Invoices Workbook (Excel)"
            subtitleAr="بحث متقدم برقم الفاتورة، العميل، الهاتف، الصنف، الكاشير، التاريخ، طريقة الدفع، ونطاق المبلغ"
            subtitleEn="Advanced search by invoice #, customer, phone, item name, payment method, date & amount"
            fileNamePrefix="sales_invoices"
            rows={filteredSales}
            searchValue={searchCustomer}
            onSearchChange={setSearchCustomer}
            searchMatcher={matchSaleQuery}
            searchPlaceholderAr="ابحث برقم الفاتورة، اسم العميل، الهاتف، اسم صنف داخل الفاتورة، أو الملاحظة..."
            searchPlaceholderEn="Search by invoice #, customer, phone, item name, cashier, or note..."
            filterPanel={
              <div className="space-y-2.5">
                <div className="flex flex-wrap items-center gap-1.5">
                  <span className="text-[11px] font-black text-slate-600 ml-1">
                    {lang === 'ar' ? 'فترة سريعة:' : 'Quick Range:'}
                  </span>
                  {[
                    { id: 'today', ar: 'اليوم', en: 'Today' },
                    { id: '7d', ar: 'آخر 7 أيام', en: 'Last 7D' },
                    { id: '30d', ar: 'آخر 30 يوم', en: 'Last 30D' },
                    { id: 'all', ar: 'كل الفترات', en: 'All Time' },
                  ].map((p) => (
                    <button
                      key={p.id}
                      type="button"
                      onClick={() => applySalesDatePreset(p.id as any)}
                      className="px-2.5 py-1 rounded-lg bg-white border border-slate-200 hover:border-[#107c41] hover:text-[#107c41] text-[11px] font-black text-slate-600 transition-colors"
                    >
                      {lang === 'ar' ? p.ar : p.en}
                    </button>
                  ))}
                  {(startDate || endDate || searchCustomer || paymentMethodFilter !== 'all' || minAmountFilter || maxAmountFilter) && (
                    <button
                      type="button"
                      onClick={() => {
                        setStartDate("");
                        setEndDate("");
                        setSearchCustomer("");
                        setPaymentMethodFilter("all");
                        setMinAmountFilter("");
                        setMaxAmountFilter("");
                      }}
                      className="px-2.5 py-1 rounded-lg bg-rose-50 border border-rose-200 text-rose-600 hover:bg-rose-100 text-[11px] font-black flex items-center gap-1"
                    >
                      <X size={12} />
                      {lang === 'ar' ? 'مسح الفلاتر' : 'Clear Filters'}
                    </button>
                  )}
                </div>

                <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-2">
                  <div className="space-y-0.5">
                    <label className="text-[10px] font-black text-slate-500">{t.fromDate}</label>
                    <input
                      type="date"
                      value={startDate}
                      onChange={(e) => setStartDate(e.target.value)}
                      className="w-full px-2.5 py-1.5 bg-white border border-slate-200 rounded-lg text-xs font-bold outline-none focus:border-[#107c41]"
                    />
                  </div>
                  <div className="space-y-0.5">
                    <label className="text-[10px] font-black text-slate-500">{t.toDate}</label>
                    <input
                      type="date"
                      value={endDate}
                      onChange={(e) => setEndDate(e.target.value)}
                      className="w-full px-2.5 py-1.5 bg-white border border-slate-200 rounded-lg text-xs font-bold outline-none focus:border-[#107c41]"
                    />
                  </div>
                  <div className="space-y-0.5">
                    <label className="text-[10px] font-black text-slate-500">{lang === 'ar' ? 'طريقة الدفع' : 'Payment'}</label>
                    <select
                      value={paymentMethodFilter}
                      onChange={(e) => setPaymentMethodFilter(e.target.value)}
                      className="w-full px-2.5 py-1.5 bg-white border border-slate-200 rounded-lg text-xs font-bold outline-none focus:border-[#107c41]"
                    >
                      <option value="all">{lang === 'ar' ? 'الكل' : 'All Methods'}</option>
                      <option value="cash">{lang === 'ar' ? 'نقدي' : 'Cash'}</option>
                      <option value="card">{lang === 'ar' ? 'بطاقة / فيزا' : 'Card'}</option>
                      <option value="bank">{lang === 'ar' ? 'تحويل بنكي' : 'Bank'}</option>
                      <option value="vodafone">{lang === 'ar' ? 'فودافون كاش' : 'Vodafone Cash'}</option>
                      <option value="instapay">{lang === 'ar' ? 'انستا باي' : 'InstaPay'}</option>
                      <option value="mixed">{lang === 'ar' ? 'دفع مختلط' : 'Mixed'}</option>
                    </select>
                  </div>
                  <div className="space-y-0.5">
                    <label className="text-[10px] font-black text-slate-500">{lang === 'ar' ? 'أقل مبلغ' : 'Min Total'}</label>
                    <input
                      type="number"
                      placeholder="0"
                      value={minAmountFilter}
                      onChange={(e) => setMinAmountFilter(e.target.value)}
                      className="w-full px-2.5 py-1.5 bg-white border border-slate-200 rounded-lg text-xs font-bold font-mono outline-none focus:border-[#107c41]"
                    />
                  </div>
                  <div className="space-y-0.5">
                    <label className="text-[10px] font-black text-slate-500">{lang === 'ar' ? 'أعلى مبلغ' : 'Max Total'}</label>
                    <input
                      type="number"
                      placeholder="∞"
                      value={maxAmountFilter}
                      onChange={(e) => setMaxAmountFilter(e.target.value)}
                      className="w-full px-2.5 py-1.5 bg-white border border-slate-200 rounded-lg text-xs font-bold font-mono outline-none focus:border-[#107c41]"
                    />
                  </div>
                </div>
              </div>
            }
            columns={[
              {
                id: 'invoiceNo',
                headerAr: 'رقم الفاتورة',
                headerEn: 'Invoice #',
                width: 'min-w-[115px]',
                exportValue: (s) => s.invoiceNo || s.id.slice(0, 6),
                render: (s) => (
                  <span className="font-mono text-xs font-black text-indigo-700 bg-indigo-50 px-2 py-0.5 rounded">
                    {s.invoiceNo || s.id.slice(0, 6)}
                  </span>
                ),
              },
              {
                id: 'createdAt',
                headerAr: 'التاريخ والوقت',
                headerEn: 'Date',
                width: 'min-w-[130px]',
                sortValue: (s) => s.createdAt?.toDate?.()?.getTime?.() || 0,
                exportValue: (s) =>
                  s.createdAt?.toDate ? s.createdAt.toDate().toLocaleString(lang === 'ar' ? 'ar-EG' : 'en-US') : '---',
                render: (s) => (
                  <span className="font-mono text-[11px] text-slate-500">
                    {s.createdAt?.toDate ? s.createdAt.toDate().toLocaleString(lang === 'ar' ? 'ar-EG' : 'en-US') : '...'}
                  </span>
                ),
              },
              {
                id: 'customerName',
                headerAr: 'اسم العميل',
                headerEn: 'Customer',
                width: 'min-w-[140px]',
                exportValue: (s) => s.customerName || (lang === 'ar' ? 'عميل نقدي' : 'Walk-in'),
                render: (s) => <span className="font-black text-slate-900">{s.customerName || (lang === 'ar' ? 'عميل نقدي' : 'Walk-in')}</span>,
              },
              {
                id: 'customerPhone',
                headerAr: 'الهاتف',
                headerEn: 'Phone',
                width: 'min-w-[115px]',
                exportValue: (s) => s.customerPhone || '',
                render: (s) => <span className="font-mono text-slate-500" dir="ltr">{s.customerPhone || '---'}</span>,
              },
              {
                id: 'items',
                headerAr: 'الأصناف',
                headerEn: 'Items',
                width: 'min-w-[190px]',
                exportValue: (s) =>
                  Array.isArray(s.items)
                    ? s.items.map((it: any) => `${it.name} (${it.quantity})`).join('، ')
                    : '',
                render: (s) => {
                  const list = Array.isArray(s.items) ? s.items : [];
                  return (
                    <span className="text-[11px] font-semibold text-slate-600 line-clamp-2 max-w-[210px] block">
                      {list.map((it: any) => `${it.name} ×${it.quantity}`).join(' · ') || '---'}
                    </span>
                  );
                },
              },
              {
                id: 'paymentMethod',
                headerAr: 'طريقة الدفع',
                headerEn: 'Payment',
                align: 'center',
                width: 'min-w-[105px]',
                exportValue: (s) => getPaymentMethodArabic(s.paymentMethod),
                render: (s) => (
                  <span className="px-2 py-0.5 rounded bg-slate-100 text-slate-700 text-[11px] font-black">
                    {getPaymentMethodArabic(s.paymentMethod)}
                  </span>
                ),
              },
              {
                id: 'total',
                headerAr: 'الإجمالي',
                headerEn: 'Total',
                align: 'center',
                sortValue: (s) => Number(s.total ?? s.amount ?? 0),
                exportValue: (s) => Number(s.total ?? s.amount ?? 0),
                render: (s) => (
                  <span className={`font-mono font-black ${s.status === 'returned' ? 'text-slate-400 line-through' : 'text-emerald-700'}`}>
                    {Number(s.total ?? s.amount ?? 0).toLocaleString()} {curr}
                  </span>
                ),
                footerSummary: (list) => (
                  <span className="font-mono text-[#107c41]">
                    {list.reduce((sum, r) => sum + (r.status === 'returned' ? 0 : Number(r.total ?? r.amount ?? 0)), 0).toLocaleString()} {curr}
                  </span>
                ),
              },
              {
                id: 'paidAmount',
                headerAr: 'المدفوع',
                headerEn: 'Paid',
                align: 'center',
                sortValue: (s) => Number(s.paidAmount ?? s.total ?? s.amount ?? 0),
                exportValue: (s) => Number(s.paidAmount ?? s.total ?? s.amount ?? 0),
                render: (s) => (
                  <span className="font-mono font-bold text-slate-700">
                    {Number(s.paidAmount ?? s.total ?? s.amount ?? 0).toLocaleString()}
                  </span>
                ),
                footerSummary: (list) => (
                  <span className="font-mono text-emerald-700">
                    {list.reduce((sum, r) => sum + (r.status === 'returned' ? 0 : Number(r.paidAmount ?? r.total ?? r.amount ?? 0)), 0).toLocaleString()} {curr}
                  </span>
                ),
              },
              {
                id: 'remainingAmount',
                headerAr: 'المتبقي',
                headerEn: 'Remaining',
                align: 'center',
                sortValue: (s) => Number(s.remainingAmount || 0),
                exportValue: (s) => Number(s.remainingAmount || 0),
                render: (s) => {
                  const rem = Number(s.remainingAmount || 0);
                  return (
                    <span className={`font-mono font-black ${rem > 0 ? 'text-rose-600' : 'text-slate-400'}`}>
                      {rem.toLocaleString()}
                    </span>
                  );
                },
                footerSummary: (list) => (
                  <span className="font-mono text-rose-600">
                    {list.reduce((sum, r) => sum + (r.status === 'returned' ? 0 : Number(r.remainingAmount || 0)), 0).toLocaleString()} {curr}
                  </span>
                ),
              },
              {
                id: 'status',
                headerAr: 'الحالة',
                headerEn: 'Status',
                align: 'center',
                width: 'min-w-[95px]',
                exportValue: (s) =>
                  s.status === 'returned'
                    ? (lang === 'ar' ? 'مرتجع' : 'Returned')
                    : Number(s.remainingAmount || 0) > 0
                      ? (lang === 'ar' ? 'متبقي آجل' : 'Remaining')
                      : (lang === 'ar' ? 'مدفوعة' : 'Paid'),
                render: (s) => (
                  <span className={`px-2 py-0.5 rounded text-[10px] font-black ${
                    s.status === 'returned'
                      ? 'bg-rose-100 text-rose-700'
                      : Number(s.remainingAmount || 0) > 0
                        ? 'bg-amber-100 text-amber-800'
                        : 'bg-emerald-100 text-emerald-700'
                  }`}>
                    {s.status === 'returned'
                      ? (lang === 'ar' ? 'مرتجع' : 'Returned')
                      : Number(s.remainingAmount || 0) > 0
                        ? (lang === 'ar' ? 'متبقي آجل' : 'Due')
                        : (lang === 'ar' ? 'مدفوعة' : 'Paid')}
                  </span>
                ),
              },
            ]}
            sheets={[
              { id: 'all', labelAr: 'جميع الفواتير', labelEn: 'All Invoices', filter: () => true },
              {
                id: 'paid',
                labelAr: 'المدفوعة بالكامل',
                labelEn: 'Fully Paid',
                filter: (s) => s.status !== 'returned' && Number(s.remainingAmount || 0) <= 0,
              },
              {
                id: 'due',
                labelAr: 'آجل / متبقي',
                labelEn: 'Unpaid / Partial',
                filter: (s) => s.status !== 'returned' && Number(s.remainingAmount || 0) > 0,
              },
              {
                id: 'returned',
                labelAr: 'المرتجعات',
                labelEn: 'Returned',
                filter: (s) => s.status === 'returned',
              },
            ]}
            actionsWidth="min-w-[235px]"
            renderActions={(sale) => (
              <div className="flex justify-center items-center gap-1">
                {sale.status !== 'returned' && (
                  <button
                    type="button"
                    onClick={() => handleEdit(sale)}
                    title={lang === 'ar' ? 'تعديل الفاتورة' : 'Edit Invoice'}
                    className="p-1.5 text-blue-600 bg-blue-50 hover:bg-blue-100 rounded-lg transition-all"
                  >
                    <Edit2 size={14}/>
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => openPreviewForSale(sale, "80mm", false)}
                  title={lang === 'ar' ? 'معاينة وطباعة 80 مم' : 'Preview & Print 80mm'}
                  className="p-1.5 text-emerald-600 bg-emerald-50 hover:bg-emerald-100 rounded-lg transition-all"
                >
                  <Receipt size={14}/>
                </button>
                <button
                  type="button"
                  onClick={() => openPreviewForSale(sale, "a4", false)}
                  title={lang === 'ar' ? 'معاينة وطباعة A4 وتحميل PDF' : 'Preview A4 & Download PDF'}
                  className="p-1.5 text-indigo-600 bg-indigo-50 hover:bg-indigo-100 rounded-lg transition-all"
                >
                  <FileText size={14}/>
                </button>
                <button
                  type="button"
                  onClick={() => openPreviewForSale(sale, "a4", true)}
                  title={lang === 'ar' ? 'إرسال الفاتورة للعميل' : 'Send to Customer'}
                  className="p-1.5 text-sky-600 bg-sky-50 hover:bg-sky-100 rounded-lg transition-all"
                >
                  <Send size={14}/>
                </button>
                {sale.status !== 'returned' && (
                  <button
                    type="button"
                    onClick={() => handleReturnSale(sale)}
                    title={lang === 'ar' ? 'مرتجع فاتورة للمخزون' : 'Return Invoice to Stock'}
                    className="p-1.5 text-amber-600 bg-amber-50 hover:bg-amber-100 rounded-lg transition-all"
                  >
                    <RefreshCcw size={14}/>
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => setSaleToDelete(sale)}
                  title={lang === 'ar' ? 'مسح الفاتورة واسترجاع الأصناف للمخزون' : 'Delete Invoice & Restore Stock'}
                  className="p-1.5 text-rose-600 bg-rose-50 hover:bg-rose-100 rounded-lg transition-all"
                >
                  <Trash2 size={14}/>
                </button>
              </div>
            )}
            emptyTextAr="لا توجد فواتير مطابقة لخيارات البحث"
            emptyTextEn="No matching sales invoices"
          />
        ) : (
          <ErpExcelSheet<any>
            lang={lang}
            titleAr="سجل مرتجعات المبيعات (صفحة إكسل)"
            titleEn="Sales Returns Workbook (Excel)"
            fileNamePrefix="sales_returns"
            rows={(returns || []) as any[]}
            columns={[
              {
                id: 'originalInvoiceNo',
                headerAr: 'رقم الفاتورة الأصلية',
                headerEn: 'Original Invoice #',
                exportValue: (r) => r.originalInvoiceNo || '',
                render: (r) => <span className="font-mono text-xs font-black text-rose-600">{r.originalInvoiceNo}</span>,
              },
              {
                id: 'customerName',
                headerAr: 'العميل',
                headerEn: 'Customer',
                exportValue: (r) => r.customerName || '',
                render: (r) => <span className="font-black text-slate-800">{r.customerName}</span>,
              },
              {
                id: 'date',
                headerAr: 'تاريخ المرتجع',
                headerEn: 'Return Date',
                sortValue: (r) => r.createdAt?.toDate?.()?.getTime?.() || 0,
                exportValue: (r) => r.createdAt?.toDate ? r.createdAt.toDate().toLocaleDateString() : '---',
                render: (r) => <span className="font-mono text-xs text-slate-500">{r.createdAt?.toDate ? r.createdAt.toDate().toLocaleDateString() : '...'}</span>,
              },
              {
                id: 'reason',
                headerAr: 'السبب',
                headerEn: 'Reason',
                exportValue: (r) => r.reason || '',
                render: (r) => <span className="text-xs text-slate-600">{r.reason || '---'}</span>,
              },
              {
                id: 'total',
                headerAr: 'قيمة المرتجع',
                headerEn: 'Return Total',
                align: 'center',
                sortValue: (r) => Number(r.total || 0),
                exportValue: (r) => Number(r.total || 0),
                render: (r) => <span className="font-mono font-black text-rose-600">{Number(r.total || 0).toLocaleString()} {curr}</span>,
                footerSummary: (list) => (
                  <span className="font-mono text-rose-600">
                    {list.reduce((s, r) => s + Number(r.total || 0), 0).toLocaleString()} {curr}
                  </span>
                ),
              },
            ]}
            sheets={[{ id: 'all', labelAr: 'جميع المرتجعات', labelEn: 'All Returns', filter: () => true }]}
            renderActions={(ret) => (
              <div className="flex justify-center gap-1">
                {returnConfirmDeleteId !== ret.id ? (
                  <button
                    type="button"
                    onClick={() => setReturnConfirmDeleteId(ret.id)}
                    className="p-1.5 text-rose-600 bg-rose-50 hover:bg-rose-100 rounded-lg"
                  >
                    <Trash2 size={14}/>
                  </button>
                ) : (
                  <button
                    type="button"
                    onClick={async () => {
                      try {
                        await deleteDoc(doc(db, "sales_returns", ret.id));
                        setReturnConfirmDeleteId(null);
                      } catch (err) {
                        handleFirestoreError(err, OperationType.DELETE, "sales_returns/" + ret.id);
                      }
                    }}
                    className="px-2 py-1 bg-rose-600 text-white rounded-lg text-[10px] font-black"
                  >
                    {lang === 'ar' ? 'تأكيد' : 'Confirm'}
                  </button>
                )}
              </div>
            )}
            emptyTextAr="لا توجد مرتجعات مسجلة"
            emptyTextEn="No returns recorded"
          />
        )
      )}

      {/* HIDDEN RENDER TARGETS */}
      <iframe ref={printFrameRef} style={{ position: 'fixed', right: 0, bottom: 0, width: 0, height: 0, border: 0, opacity: 0, pointerEvents: 'none' }} title="Print Frame" />
      <div className="hidden-invoices" style={{ position: 'absolute', top: '-9999px', left: '-9999px' }}>
        {sales.map((sale) => (
          <div key={`render-${sale.id}`} id={`invoice-render-${sale.id}`} style={{ width: '800px', padding: '40px', background: 'white', fontFamily: 'Arial', display: 'none' }} dir={lang === 'ar' ? 'rtl' : 'ltr'}>
             <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '40px', borderBottom: '2px solid #eee', paddingBottom: '20px' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '20px' }}>
                  {logo && (
                    <img 
                      src={`${logo}?t=${logoTimestamp}`} 
                      alt="Logo" 
                      style={{ height: '80px', width: 'auto', objectFit: 'contain' }} 
                    />
                  )}
                  <div>
                    <h1 style={{ fontSize: '30px', fontWeight: 'bold' }}>{companyName || (lang === 'ar' ? 'فاتورة مبيعات' : 'SALES INVOICE')}</h1>
                    <p style={{ color: '#666' }}>{sale.invoiceNo}</p>
                    {companyName && <p style={{ fontSize: '18px', fontWeight: 'bold', color: '#444' }}>{lang === 'ar' ? 'فاتورة مبيعات' : 'SALES INVOICE'}</p>}
                  </div>
                </div>
                <div style={{ textAlign: 'right' }}>
                  <h2 style={{ fontSize: '20px', fontWeight: 'bold' }}>INVOICE</h2>
                  <p>{sale.createdAt?.toDate ? sale.createdAt.toDate().toLocaleDateString() : ''}</p>
                </div>
             </div>

             <div style={{ marginBottom: '40px' }}>
                <p style={{ fontSize: '12px', color: '#999', textTransform: 'uppercase' }}>{lang === 'ar' ? 'العميل' : 'Bill To'}</p>
                <p style={{ fontSize: '18px', fontWeight: 'bold' }}>{sale.customerName}</p>
             </div>

             <table style={{ width: '100%', borderCollapse: 'collapse', marginBottom: '40px' }}>
                <thead>
                  <tr style={{ background: '#f9f9f9', textAlign: lang === 'ar' ? 'right' : 'left' }}>
                    <th style={{ padding: '12px', borderBottom: '2px solid #ddd' }}>{lang === 'ar' ? 'الوصف' : 'Description'}</th>
                    <th style={{ padding: '12px', borderBottom: '2px solid #ddd' }}>{lang === 'ar' ? 'الكمية' : 'Qty'}</th>
                    <th style={{ padding: '12px', borderBottom: '2px solid #ddd' }}>{lang === 'ar' ? 'السعر' : 'Price'}</th>
                    <th style={{ padding: '12px', borderBottom: '2px solid #ddd' }}>{lang === 'ar' ? 'الإجمالي' : 'Total'}</th>
                  </tr>
                </thead>
                <tbody>
                  {(sale.items || [{ name: 'Products', quantity: 1, price: sale.amount }]).map((item: any, idx: number) => (
                    <tr key={idx} style={{ borderBottom: '1px solid #eee' }}>
                      <td style={{ padding: '12px' }}>{item.name}</td>
                      <td style={{ padding: '12px' }}>{item.quantity}</td>
                      <td style={{ padding: '12px' }}>{item.price} {curr}</td>
                      <td style={{ padding: '12px', fontWeight: 'bold' }}>{item.price * item.quantity} {curr}</td>
                    </tr>
                  ))}
                </tbody>
             </table>

             <div style={{ marginLeft: lang === 'ar' ? '0' : 'auto', marginRight: lang === 'ar' ? 'auto' : '0', width: '350px', borderTop: '2px solid #333', paddingTop: '20px' }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', padding: '5px 0', fontSize: '16px' }}>
                  <span>{lang === 'ar' ? 'المجموع' : 'Subtotal'}:</span>
                  <span style={{ fontWeight: 'bold' }}>{(sale.subtotal || sale.amount).toFixed(2)} {curr}</span>
                </div>
                <div style={{ display: 'flex', justifyContent: 'space-between', padding: '5px 0', fontSize: '16px' }}>
                  <span>{lang === 'ar' ? 'الضريبة' : 'Tax'} ({sale.taxRate || 0}%):</span>
                  <span style={{ fontWeight: 'bold' }}>{((sale.subtotal || sale.amount) * (sale.taxRate || 0) / 100).toFixed(2)} {curr}</span>
                </div>
                <div style={{ display: 'flex', justifyContent: 'space-between', padding: '5px 0', fontSize: '16px', color: 'red' }}>
                  <span>{lang === 'ar' ? 'الخصم' : 'Discount'}:</span>
                  <span style={{ fontWeight: 'bold' }}>-{ (sale.discount || 0).toFixed(2) } {curr}</span>
                </div>
                <div style={{ display: 'flex', justifyContent: 'space-between', padding: '15px 0', fontSize: '24px', fontWeight: '900', borderTop: '2px solid #333', marginTop: '10px' }}>
                  <span>{lang === 'ar' ? 'الإجمالي النهائي' : 'GRAND TOTAL'}:</span>
                  <span>{(sale.total || sale.amount).toFixed(2)} {curr}</span>
                </div>
                <div style={{ display: 'flex', justifyContent: 'space-between', padding: '5px 0', fontSize: '16px', color: '#333' }}>
                  <span>{lang === 'ar' ? 'المدفوع' : 'Paid'}:</span>
                  <span style={{ fontWeight: 'bold' }}>{(sale.paidAmount || 0).toFixed(2)} {curr}</span>
                </div>
                <div style={{ display: 'flex', justifyContent: 'space-between', padding: '5px 0', fontSize: '18px', fontWeight: '900', color: sale.remainingAmount > 0 ? 'red' : 'green' }}>
                  <span>{lang === 'ar' ? 'المتبقي' : 'Balance'}:</span>
                  <span>{(sale.remainingAmount || 0).toFixed(2)} {curr}</span>
                </div>
             </div>

             <div style={{ marginTop: '60px', textAlign: 'center' }}>
                <div style={{ display: 'inline-block' }}>
                  <Barcode value={sale.invoiceNo} width={1.5} height={50} fontSize={10} />
                </div>
                <p style={{ fontSize: '10px', color: '#999', marginTop: '10px' }}>{lang === 'ar' ? 'شكراً لتعاملكم معنا' : 'Thank you for your business'}</p>
             </div>
          </div>
        ))}
      </div>

      {/* Unified Invoice Preview (80mm / A4 / PDF / Send to Customer) */}
      <DocumentPreviewModal
        isOpen={Boolean(previewInvoice)}
        onClose={() => setPreviewInvoice(null)}
        lang={lang}
        currency={curr}
        company={{
          name: companyName || settings?.companyName || "SAM ERP",
          logo: logo || settings?.logoPath || "",
          logoTimestamp,
          phone: settings?.phone,
          whatsapp: settings?.whatsapp,
          address: settings?.address,
          governorate: settings?.governorate,
          slogan: settings?.slogan,
        }}
        mode="invoice"
        invoice={previewInvoice}
        initialFormat={previewFormat}
        initialShowSend={previewShowSend}
      />

      {/* Confirm Save Invoice Modal */}
      {showConfirmSaveModal && (
        <div
          className="fixed inset-0 z-[130] bg-slate-950/70 backdrop-blur-sm flex items-center justify-center p-3 sm:p-4"
          dir={lang === 'ar' ? 'rtl' : 'ltr'}
          onClick={(e) => {
            if (e.target === e.currentTarget && !savingInvoice) setShowConfirmSaveModal(false);
          }}
        >
          <div className="bg-white rounded-3xl shadow-2xl max-w-md w-full max-h-[92dvh] overflow-y-auto border border-slate-100">
            <div className={`p-5 text-white flex items-center justify-between ${editingId ? 'bg-amber-600' : 'bg-emerald-600'}`}>
              <div className="flex items-center gap-3">
                <div className="w-10 h-10 rounded-xl bg-white/20 flex items-center justify-center">
                  <CheckCircle2 size={22} />
                </div>
                <div>
                  <h4 className="font-black text-base">
                    {editingId
                      ? (lang === 'ar' ? 'تأكيد حفظ تعديلات الفاتورة' : 'Confirm Save Invoice Changes')
                      : (lang === 'ar' ? 'تأكيد حفظ فاتورة المبيعات' : 'Confirm Save Sales Invoice')}
                  </h4>
                  <p className="text-xs text-white/85 font-semibold">
                    {customer.trim() || (lang === 'ar' ? 'عميل نقدي' : 'Cash Customer')}
                    {customerPhone.trim() ? ` — ${customerPhone.trim()}` : ''}
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => !savingInvoice && setShowConfirmSaveModal(false)}
                className="p-1.5 rounded-lg hover:bg-white/20 transition-all"
              >
                <X size={18} />
              </button>
            </div>

            <div className="p-5 space-y-4">
              {/* Compact Items List */}
              <div className="bg-slate-50 rounded-2xl p-3 border border-slate-200 max-h-44 overflow-y-scroll pos-scrollbar space-y-1.5">
                {selectedItems.map((it, idx) => (
                  <div key={idx} className="flex justify-between items-center text-xs">
                    <span className="font-bold text-slate-800 truncate flex-1">{it.name}</span>
                    <span className="font-mono text-[11px] text-slate-500 mx-2">
                      {it.quantity} × {Number(it.price || 0).toLocaleString()}
                    </span>
                    <span className="font-black font-mono text-slate-900">
                      {(Number(it.price || 0) * Number(it.quantity || 0)).toLocaleString()} {curr}
                    </span>
                  </div>
                ))}
              </div>

              {/* Financial Summary */}
              <div className="bg-emerald-50/50 rounded-2xl p-3.5 border border-emerald-100 space-y-1.5 text-xs">
                <div className="flex justify-between font-bold text-slate-600">
                  <span>{lang === 'ar' ? 'عدد الأصناف / القطع' : 'Items / Qty'}</span>
                  <span className="font-mono">
                    {selectedItems.length} / {selectedItems.reduce((s, i) => s + Number(i.quantity || 0), 0)}
                  </span>
                </div>
                <div className="flex justify-between font-bold text-slate-600">
                  <span>{lang === 'ar' ? 'المجموع الفرعي' : 'Subtotal'}</span>
                  <span className="font-mono">{calculateSubtotal().toLocaleString()} {curr}</span>
                </div>
                {discountVal > 0 && (
                  <div className="flex justify-between font-bold text-rose-600">
                    <span>{lang === 'ar' ? 'الخصم' : 'Discount'}</span>
                    <span className="font-mono">-{discountVal.toLocaleString()} {curr}</span>
                  </div>
                )}
                {taxRate > 0 && (
                  <div className="flex justify-between font-bold text-blue-600">
                    <span>{lang === 'ar' ? `الضريبة (${taxRate}%)` : `Tax (${taxRate}%)`}</span>
                    <span className="font-mono">{(calculateSubtotal() * (taxRate / 100)).toLocaleString()} {curr}</span>
                  </div>
                )}
                <div className="flex justify-between font-black text-base text-slate-900 pt-1.5 border-t border-emerald-200">
                  <span>{lang === 'ar' ? 'الإجمالي النهائي' : 'Grand Total'}</span>
                  <span className="font-mono text-emerald-700">{totalAmount.toLocaleString()} {curr}</span>
                </div>
                <div className="flex justify-between font-bold text-slate-600">
                  <span>{lang === 'ar' ? 'المدفوع' : 'Paid'}</span>
                  <span className="font-mono">{paidVal.toLocaleString()} {curr}</span>
                </div>
                <div className={`flex justify-between font-black ${remainingAmount > 0 ? 'text-rose-600' : 'text-emerald-600'}`}>
                  <span>{lang === 'ar' ? 'المتبقي' : 'Remaining'}</span>
                  <span className="font-mono">{remainingAmount.toLocaleString()} {curr}</span>
                </div>
              </div>

              {/* Confirmation Actions */}
              <div className="space-y-2 pt-1">
                <button
                  type="button"
                  disabled={savingInvoice}
                  onClick={async () => {
                    setSavingInvoice(true);
                    try {
                      const snapshotItems = [...selectedItems];
                      const res = await handleSaveSales();
                      if (res) {
                        setShowConfirmSaveModal(false);
                        if (snapshotItems.length > 0) {
                          openPreviewForCart("80mm", false, res);
                        }
                        clearSale();
                      } else {
                        setShowConfirmSaveModal(false);
                      }
                    } finally {
                      setSavingInvoice(false);
                    }
                  }}
                  className="w-full py-3 rounded-2xl bg-emerald-600 hover:bg-emerald-700 text-white font-black text-xs flex items-center justify-center gap-2 shadow-lg shadow-emerald-200 transition-all disabled:opacity-50"
                >
                  {savingInvoice ? (
                    <div className="w-4 h-4 border-2 border-white border-t-transparent rounded-full animate-spin" />
                  ) : (
                    <Receipt size={16} />
                  )}
                  {lang === 'ar' ? 'تأكيد الحفظ والمعاينة / الطباعة (80 مم)' : 'Confirm Save & Preview (80mm)'}
                </button>

                <div className="grid grid-cols-2 gap-2">
                  <button
                    type="button"
                    disabled={savingInvoice}
                    onClick={async () => {
                      setSavingInvoice(true);
                      try {
                        const res = await handleSaveSales();
                        if (res) {
                          setShowConfirmSaveModal(false);
                          clearSale();
                        } else {
                          setShowConfirmSaveModal(false);
                        }
                      } finally {
                        setSavingInvoice(false);
                      }
                    }}
                    className="py-2.5 rounded-xl bg-slate-900 hover:bg-black text-white font-black text-xs flex items-center justify-center gap-1.5 transition-all disabled:opacity-50"
                  >
                    <Save size={14} />
                    {lang === 'ar' ? 'تأكيد الحفظ فقط' : 'Confirm & Save Only'}
                  </button>
                  <button
                    type="button"
                    disabled={savingInvoice}
                    onClick={() => setShowConfirmSaveModal(false)}
                    className="py-2.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 font-black text-xs transition-all"
                  >
                    {lang === 'ar' ? 'مراجعة / إلغاء' : 'Cancel / Review'}
                  </button>
                </div>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Delete Invoice & Restore Inventory Confirmation Modal */}
      {saleToDelete && (
        <div
          className="fixed inset-0 z-[130] bg-slate-950/70 backdrop-blur-sm flex items-center justify-center p-3 sm:p-4"
          dir={lang === 'ar' ? 'rtl' : 'ltr'}
          onClick={(e) => {
            if (e.target === e.currentTarget && !deletingSale) setSaleToDelete(null);
          }}
        >
          <div className="bg-white rounded-3xl shadow-2xl max-w-md w-full max-h-[92dvh] overflow-y-auto border border-slate-100">
            <div className="p-5 bg-rose-600 text-white flex items-center gap-3">
              <div className="w-10 h-10 rounded-xl bg-white/20 flex items-center justify-center">
                <AlertTriangle size={22} />
              </div>
              <div>
                <h4 className="font-black text-base">
                  {lang === 'ar' ? 'مسح الفاتورة واسترجاع الأصناف للمخزون' : 'Delete Invoice & Restore Stock'}
                </h4>
                <p className="text-xs text-rose-100 font-semibold">
                  {saleToDelete.invoiceNo || saleToDelete.id} — {saleToDelete.customerName}
                </p>
              </div>
            </div>
            <div className="p-5 space-y-4">
              <p className="text-sm text-slate-700 font-bold leading-relaxed">
                {saleToDelete.status === 'returned'
                  ? (lang === 'ar'
                      ? 'سيتم مسح سجل هذه الفاتورة نهائياً (الأصناف مسترجعة للمخزون مسبقاً).'
                      : 'This invoice record will be permanently deleted (items were already restored).')
                  : (lang === 'ar'
                      ? 'سيتم مسح هذه الفاتورة نهائياً وإعادة كميات جميع الأصناف التالية تلقائياً إلى المخزون:'
                      : 'This invoice will be deleted and all item quantities below will be automatically restored to inventory:')}
              </p>

              {saleToDelete.status !== 'returned' && Array.isArray(saleToDelete.items) && saleToDelete.items.length > 0 && (
                <div className="bg-slate-50 rounded-2xl p-3 border border-slate-200 max-h-44 overflow-y-scroll pos-scrollbar space-y-1.5">
                  {saleToDelete.items.map((it: any, idx: number) => (
                    <div key={idx} className="flex justify-between items-center text-xs">
                      <span className="font-bold text-slate-800">{it.name}</span>
                      <span className="px-2 py-0.5 rounded-lg bg-emerald-100 text-emerald-800 font-black font-mono">
                        +{it.quantity}
                      </span>
                    </div>
                  ))}
                </div>
              )}

              <div className="flex items-center justify-end gap-2 pt-2 border-t border-slate-100">
                <button
                  type="button"
                  onClick={() => setSaleToDelete(null)}
                  disabled={deletingSale}
                  className="px-4 py-2.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-black"
                >
                  {lang === 'ar' ? 'إلغاء' : 'Cancel'}
                </button>
                <button
                  type="button"
                  onClick={confirmDeleteSaleWithRestore}
                  disabled={deletingSale}
                  className="px-5 py-2.5 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-xs font-black flex items-center gap-2 shadow-lg shadow-rose-200 disabled:opacity-50"
                >
                  {deletingSale ? (
                    <div className="w-4 h-4 border-2 border-white border-t-transparent rounded-full animate-spin" />
                  ) : (
                    <Trash2 size={15} />
                  )}
                  {lang === 'ar' ? 'تأكيد المسح واسترجاع المخزون' : 'Delete & Restore Stock'}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </Card>
  );
});

const SuppliersView = memo(({ lang, currency }: { lang: 'ar' | 'en', currency?: string }) => {
  const curr = currency || "EGP";
  const [suppliers, setSuppliers] = useState<any[]>([]);
  const [purchases, setPurchases] = useState<any[]>([]);
  const [supplierPayments, setSupplierPayments] = useState<any[]>([]);
  const [showAdd, setShowAdd] = useState(false);
  const [showPaymentModal, setShowPaymentModal] = useState<any>(null);
  const [paymentAmount, setPaymentAmount] = useState("");
  const [paymentNote, setPaymentNote] = useState("");
  const [newSupplierName, setNewSupplierName] = useState("");
  const [newSupplierPhone, setNewSupplierPhone] = useState("");
  const [newSupplierAddress, setNewSupplierAddress] = useState("");
  const [openingBalance, setOpeningBalance] = useState("0");
  const [balanceType, setBalanceType] = useState<'credit' | 'debit'>('credit');
  const [selectedSupplierForStatement, setSelectedSupplierForStatement] = useState<any>(null);
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);
  const [feedback, setFeedback] = useState<{ type: 'success' | 'error'; text: string } | null>(null);

  // Quick-add row inside Excel sheet
  const [quickName, setQuickName] = useState("");
  const [quickPhone, setQuickPhone] = useState("");
  const [quickAddress, setQuickAddress] = useState("");
  const [quickOpening, setQuickOpening] = useState("0");

  useEffect(() => {
    const unsubSuppliers = onSnapshot(collection(db, "suppliers"), (snapshot) => {
      setSuppliers(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    }, (err) => handleFirestoreError(err, OperationType.GET, "suppliers"));

    const unsubPurchases = onSnapshot(collection(db, "purchases"), (snapshot) => {
      setPurchases(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });

    const unsubPayments = onSnapshot(collection(db, "supplierPayments"), (snapshot) => {
      setSupplierPayments(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });

    return () => { unsubSuppliers(); unsubPurchases(); unsubPayments(); };
  }, []);

  const handleAddSupplier = async () => {
    if (!newSupplierName.trim()) return;
    setFeedback(null);
    try {
      await addDoc(collection(db, "suppliers"), {
        name: newSupplierName.trim().slice(0, 100),
        phone: newSupplierPhone.trim().slice(0, 30),
        address: newSupplierAddress.trim(),
        openingBalance: parseFloat(openingBalance) || 0,
        balanceType: balanceType,
        createdAt: serverTimestamp()
      });
      setNewSupplierName("");
      setNewSupplierPhone("");
      setNewSupplierAddress("");
      setOpeningBalance("0");
      setBalanceType('credit');
      setShowAdd(false);
      setFeedback({ type: 'success', text: lang === 'ar' ? 'تمت إضافة المورد بنجاح' : 'Supplier added successfully' });
    } catch (err) {
      handleFirestoreError(err, OperationType.CREATE, "suppliers");
    }
  };

  const handleQuickAddSupplier = async () => {
    if (!quickName.trim()) return;
    setFeedback(null);
    try {
      await addDoc(collection(db, "suppliers"), {
        name: quickName.trim().slice(0, 100),
        phone: quickPhone.trim().slice(0, 30),
        address: quickAddress.trim(),
        openingBalance: parseFloat(quickOpening) || 0,
        balanceType: 'credit',
        createdAt: serverTimestamp(),
      });
      setQuickName("");
      setQuickPhone("");
      setQuickAddress("");
      setQuickOpening("0");
      setFeedback({ type: 'success', text: lang === 'ar' ? 'تمت إضافة المورد مباشرة في الجدول' : 'Supplier added to sheet' });
    } catch (err) {
      handleFirestoreError(err, OperationType.CREATE, "suppliers");
    }
  };

  const getSupplierStats = (supplier: any) => {
    const supplierPurchases = purchases.filter(p => p.supplierName === supplier.name && p.status !== 'returned');
    const supplierExtraPayments = supplierPayments.filter(p => p.supplierId === supplier.id || p.supplierName === supplier.name);

    const totalPurchased = supplierPurchases.reduce((sum, p) => sum + Number(p.total || p.amount || 0), 0);
    const totalPaidInPurchases = supplierPurchases.reduce((sum, p) => sum + Number(p.paidAmount || 0), 0);
    const totalExtraPayments = supplierExtraPayments.reduce((sum, p) => sum + Number(p.amount || 0), 0);
    const totalPaid = totalPaidInPurchases + totalExtraPayments;

    let balance = Number(supplier.openingBalance || 0) * (supplier.balanceType === 'debit' ? -1 : 1);
    balance += (totalPurchased - totalPaid);

    return {
      totalPurchased,
      totalPaid,
      totalExtraPayments,
      balance,
      balanceLabel: balance > 0
        ? (lang === 'ar' ? 'دائن (له رصيد)' : 'Credit')
        : balance < 0
          ? (lang === 'ar' ? 'مدين (عليه رصيد)' : 'Debit')
          : (lang === 'ar' ? 'متزن' : 'Settled')
    };
  };

  const enrichedSuppliers = useMemo(() => {
    return suppliers.map((s) => ({
      ...s,
      ...getSupplierStats(s),
    }));
  }, [suppliers, purchases, supplierPayments, lang]);

  const handleRecordPayment = async () => {
    if (!showPaymentModal || !paymentAmount) return;
    const amt = parseFloat(paymentAmount);
    if (!amt || amt <= 0) return;
    setFeedback(null);
    try {
      await addDoc(collection(db, "supplierPayments"), {
        supplierId: showPaymentModal.id,
        supplierName: showPaymentModal.name,
        amount: amt,
        date: new Date().toISOString().split('T')[0],
        paymentMethod: 'cash',
        note: paymentNote.trim(),
        createdAt: serverTimestamp()
      });
      setShowPaymentModal(null);
      setPaymentAmount("");
      setPaymentNote("");
      setFeedback({ type: 'success', text: lang === 'ar' ? 'تم تسجيل دفعة السداد للمورد بنجاح' : 'Supplier payment recorded successfully' });
    } catch (err) {
      handleFirestoreError(err, OperationType.CREATE, "supplierPayments");
    }
  };

  const handleDeleteSupplier = async (id: string) => {
    setFeedback(null);
    try {
      await deleteDoc(doc(db, "suppliers", id));
      setConfirmDeleteId(null);
      setFeedback({ type: 'success', text: lang === 'ar' ? 'تم حذف المورد بنجاح' : 'Supplier deleted' });
    } catch (err) {
      handleFirestoreError(err, OperationType.DELETE, "suppliers/" + id);
    }
  };

  const handleSupplierCellSave = async (row: any, colId: string, val: string) => {
    const update: Record<string, any> = {};
    if (colId === 'name') {
      if (!val.trim()) throw new Error(lang === 'ar' ? 'اسم المورد مطلوب' : 'Supplier name is required');
      update.name = val.trim().slice(0, 100);
    } else if (colId === 'phone') {
      update.phone = val.trim().slice(0, 30);
    } else if (colId === 'address') {
      update.address = val.trim();
    } else if (colId === 'openingBalance') {
      update.openingBalance = parseFloat(val) || 0;
    } else if (colId === 'balanceType') {
      update.balanceType = val === 'debit' ? 'debit' : 'credit';
    }
    await updateDoc(doc(db, "suppliers", row.id), update);
  };

  const handleImportSuppliers = async (rows: Record<string, any>[]) => {
    let added = 0;
    for (const r of rows) {
      const name = String(r['اسم المورد'] || r['المورد'] || r['Supplier'] || r['Name'] || r['name'] || '').trim();
      if (!name) continue;
      const phone = String(r['الهاتف'] || r['رقم الهاتف'] || r['Phone'] || r['phone'] || '').trim().slice(0, 30);
      const address = String(r['العنوان'] || r['Address'] || r['address'] || '').trim();
      const opening = parseFloat(String(r['الرصيد الافتتاحي'] || r['Opening Balance'] || r['openingBalance'] || '0')) || 0;
      await addDoc(collection(db, "suppliers"), {
        name: name.slice(0, 100),
        phone,
        address,
        openingBalance: opening,
        balanceType: 'credit',
        createdAt: serverTimestamp(),
      });
      added++;
    }
    return added;
  };

  return (
    <div className="space-y-5">
      {feedback && (
        <div className={`p-3.5 rounded-2xl text-xs font-bold flex items-center justify-between border ${
          feedback.type === 'success' ? 'bg-emerald-50 text-emerald-800 border-emerald-200' : 'bg-rose-50 text-rose-700 border-rose-200'
        }`}>
          <span className="flex items-center gap-2">
            {feedback.type === 'success' ? <CheckCircle2 size={16} /> : <AlertTriangle size={16} />}
            {feedback.text}
          </span>
          <button type="button" onClick={() => setFeedback(null)}><X size={14} /></button>
        </div>
      )}

      {showAdd && (
        <Card className="p-5 sm:p-6 bg-white border border-slate-200 shadow-md rounded-3xl">
           <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-4">
              <div className="space-y-1.5">
                 <label className="text-xs font-black text-slate-500">{lang === 'ar' ? 'اسم المورد' : 'Supplier Name'}</label>
                 <input 
                   value={newSupplierName}
                   onChange={e => setNewSupplierName(e.target.value)}
                   className="w-full px-3.5 py-2.5 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold outline-none focus:border-[#107c41]"
                   placeholder={lang === 'ar' ? "مثال: شركة النصر" : "e.g. Al-Nasr Co."}
                 />
              </div>
              <div className="space-y-1.5">
                 <label className="text-xs font-black text-slate-500">{lang === 'ar' ? 'رقم الهاتف' : 'Phone'}</label>
                 <input 
                   value={newSupplierPhone}
                   onChange={e => setNewSupplierPhone(e.target.value)}
                   className="w-full px-3.5 py-2.5 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold outline-none focus:border-[#107c41]"
                   placeholder="01xxxxxxxxx"
                 />
              </div>
              <div className="space-y-1.5 md:col-span-2">
                 <label className="text-xs font-black text-slate-500">{lang === 'ar' ? 'العنوان' : 'Address'}</label>
                 <input 
                   value={newSupplierAddress}
                   onChange={e => setNewSupplierAddress(e.target.value)}
                   className="w-full px-3.5 py-2.5 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold outline-none focus:border-[#107c41]"
                   placeholder={lang === 'ar' ? "العنوان بالتفصيل" : "Detailed Address"}
                 />
              </div>
              <div className="space-y-1.5">
                 <label className="text-xs font-black text-slate-500">{lang === 'ar' ? 'الرصيد الافتتاحي' : 'Opening Balance'}</label>
                 <input 
                   type="number"
                   value={openingBalance}
                   onChange={e => setOpeningBalance(e.target.value)}
                   className="w-full px-3.5 py-2.5 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold font-mono outline-none focus:border-[#107c41]"
                 />
              </div>
              <div className="space-y-1.5">
                 <label className="text-xs font-black text-slate-500">{lang === 'ar' ? 'نوع الرصيد' : 'Balance Type'}</label>
                 <select 
                   value={balanceType}
                   onChange={e => setBalanceType(e.target.value as any)}
                   className="w-full px-3.5 py-2.5 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold outline-none focus:border-[#107c41]"
                 >
                   <option value="credit">{lang === 'ar' ? 'دائن (له أموال)' : 'Credit (Owed)'}</option>
                   <option value="debit">{lang === 'ar' ? 'مدين (عليه أموال)' : 'Debit (Owes Us)'}</option>
                 </select>
              </div>
           </div>
           <div className="flex gap-2 mt-5">
             <button
               type="button"
               onClick={() => setShowAdd(false)}
               className="px-5 py-3 rounded-xl bg-slate-100 text-slate-700 font-black text-xs"
             >
               {lang === 'ar' ? 'إلغاء' : 'Cancel'}
             </button>
             <button 
               type="button"
               onClick={handleAddSupplier}
               className="flex-1 bg-[#107c41] text-white py-3 rounded-xl font-black text-xs hover:bg-emerald-800 transition-all shadow-md flex items-center justify-center gap-2"
             >
               <Save size={16}/>
               {lang === 'ar' ? 'حفظ المورد' : 'Save Supplier'}
             </button>
           </div>
        </Card>
      )}

      {/* SUPPLIERS EXCEL WORKBOOK */}
      <ErpExcelSheet
        lang={lang}
        titleAr="سجل الموردين وحساباتهم (صفحات إكسل)"
        titleEn="Suppliers Directory & Balances (Excel)"
        subtitleAr="اضغط مرتين على أي خلية للتعديل الفوري · أضف مورداً من الصف السفلي أو استورد وصدّر ملفات إكسل"
        subtitleEn="Double-click cells to edit inline · Quick-add at bottom or import/export Excel"
        fileNamePrefix="suppliers_directory"
        rows={enrichedSuppliers}
        onCellSave={handleSupplierCellSave}
        onImportRows={handleImportSuppliers}
        toolbarExtra={
          <button
            type="button"
            onClick={() => setShowAdd(!showAdd)}
            className="min-h-[36px] px-3 py-1.5 rounded-lg bg-white/15 hover:bg-white/25 border border-white/25 text-white text-xs font-black flex items-center gap-1.5"
          >
            <PlusCircle size={14} />
            {showAdd ? (lang === 'ar' ? 'إغلاق النموذج' : 'Close Form') : (lang === 'ar' ? 'مورد جديد' : 'New Supplier')}
          </button>
        }
        columns={[
          {
            id: 'name',
            headerAr: 'اسم المورد',
            headerEn: 'Supplier Name',
            width: 'min-w-[170px]',
            editable: true,
            editType: 'text',
            exportValue: (s) => s.name || '',
            render: (s) => <span className="font-black text-slate-900">{s.name}</span>,
          },
          {
            id: 'phone',
            headerAr: 'رقم الهاتف',
            headerEn: 'Phone',
            width: 'min-w-[125px]',
            editable: true,
            editType: 'text',
            exportValue: (s) => s.phone || '',
            render: (s) => <span className="font-mono text-slate-600" dir="ltr">{s.phone || '---'}</span>,
          },
          {
            id: 'address',
            headerAr: 'العنوان',
            headerEn: 'Address',
            width: 'min-w-[160px]',
            editable: true,
            editType: 'text',
            exportValue: (s) => s.address || '',
            render: (s) => <span className="text-slate-600 text-xs">{s.address || '---'}</span>,
          },
          {
            id: 'openingBalance',
            headerAr: 'رصيد افتتاحي',
            headerEn: 'Opening Bal.',
            align: 'center',
            editable: true,
            editType: 'number',
            getEditValue: (s) => Number(s.openingBalance || 0),
            sortValue: (s) => Number(s.openingBalance || 0),
            exportValue: (s) => Number(s.openingBalance || 0),
            render: (s) => <span className="font-mono text-slate-600">{Number(s.openingBalance || 0).toLocaleString()}</span>,
          },
          {
            id: 'totalPurchased',
            headerAr: 'إجمالي المشتريات',
            headerEn: 'Total Purchases',
            align: 'center',
            sortValue: (s) => Number(s.totalPurchased || 0),
            exportValue: (s) => Number(s.totalPurchased || 0),
            render: (s) => <span className="font-mono font-bold text-amber-700">{Number(s.totalPurchased || 0).toLocaleString()}</span>,
            footerSummary: (list) => (
              <span className="font-mono text-amber-700">
                {list.reduce((sum, r) => sum + Number(r.totalPurchased || 0), 0).toLocaleString()} {curr}
              </span>
            ),
          },
          {
            id: 'totalPaid',
            headerAr: 'إجمالي المدفوع',
            headerEn: 'Total Paid',
            align: 'center',
            sortValue: (s) => Number(s.totalPaid || 0),
            exportValue: (s) => Number(s.totalPaid || 0),
            render: (s) => <span className="font-mono font-bold text-emerald-700">{Number(s.totalPaid || 0).toLocaleString()}</span>,
            footerSummary: (list) => (
              <span className="font-mono text-emerald-700">
                {list.reduce((sum, r) => sum + Number(r.totalPaid || 0), 0).toLocaleString()} {curr}
              </span>
            ),
          },
          {
            id: 'balance',
            headerAr: 'الرصيد الحالي',
            headerEn: 'Current Balance',
            align: 'center',
            sortValue: (s) => Number(s.balance || 0),
            exportValue: (s) => Number(s.balance || 0),
            render: (s) => (
              <span className={`font-mono font-black ${s.balance > 0 ? 'text-rose-600' : s.balance < 0 ? 'text-emerald-700' : 'text-slate-400'}`}>
                {Math.abs(Number(s.balance || 0)).toLocaleString()} {curr}
              </span>
            ),
            footerSummary: (list) => (
              <span className="font-mono text-rose-700">
                {list.reduce((sum, r) => sum + Number(r.balance || 0), 0).toLocaleString()} {curr}
              </span>
            ),
          },
          {
            id: 'balanceStatus',
            headerAr: 'الحالة',
            headerEn: 'Status',
            align: 'center',
            width: 'min-w-[110px]',
            exportValue: (s) => s.balanceLabel,
            render: (s) => (
              <span className={`px-2 py-0.5 rounded text-[10px] font-black ${
                s.balance > 0 ? 'bg-rose-100 text-rose-700' : s.balance < 0 ? 'bg-emerald-100 text-emerald-700' : 'bg-slate-100 text-slate-600'
              }`}>
                {s.balanceLabel}
              </span>
            ),
          },
        ]}
        sheets={[
          { id: 'all', labelAr: 'جميع الموردين', labelEn: 'All Suppliers', filter: () => true },
          { id: 'credit', labelAr: 'دائن (لهم رصيد)', labelEn: 'Credit (Owed)', filter: (s) => Number(s.balance || 0) > 0 },
          { id: 'debit', labelAr: 'مدين (عليهم رصيد)', labelEn: 'Debit', filter: (s) => Number(s.balance || 0) < 0 },
          { id: 'settled', labelAr: 'أرصدة متزنة', labelEn: 'Settled', filter: (s) => Number(s.balance || 0) === 0 },
        ]}
        quickAddRow={
          <tr className="bg-emerald-50/60 border-t-2 border-emerald-200">
            <td className="py-2 px-1 text-center font-black text-[#107c41] border-x border-slate-300 sticky right-0 rtl:right-0 ltr:left-0 bg-emerald-100">+</td>
            <td className="p-1.5 border-x border-slate-200">
              <input
                value={quickName}
                onChange={(e) => setQuickName(e.target.value)}
                onKeyDown={(e) => e.key === 'Enter' && handleQuickAddSupplier()}
                placeholder={lang === 'ar' ? '+ اسم مورد جديد...' : '+ New supplier name...'}
                className="w-full px-2 py-1.5 bg-white border border-emerald-300 rounded text-xs font-bold outline-none"
              />
            </td>
            <td className="p-1.5 border-x border-slate-200">
              <input
                value={quickPhone}
                onChange={(e) => setQuickPhone(e.target.value)}
                onKeyDown={(e) => e.key === 'Enter' && handleQuickAddSupplier()}
                placeholder="01xxxxxxxxx"
                className="w-full px-2 py-1.5 bg-white border border-emerald-200 rounded text-xs font-mono outline-none"
              />
            </td>
            <td className="p-1.5 border-x border-slate-200">
              <input
                value={quickAddress}
                onChange={(e) => setQuickAddress(e.target.value)}
                onKeyDown={(e) => e.key === 'Enter' && handleQuickAddSupplier()}
                placeholder={lang === 'ar' ? 'العنوان...' : 'Address...'}
                className="w-full px-2 py-1.5 bg-white border border-emerald-200 rounded text-xs outline-none"
              />
            </td>
            <td className="p-1.5 border-x border-slate-200">
              <input
                type="number"
                value={quickOpening}
                onChange={(e) => setQuickOpening(e.target.value)}
                onKeyDown={(e) => e.key === 'Enter' && handleQuickAddSupplier()}
                className="w-full px-2 py-1.5 bg-white border border-emerald-200 rounded text-xs font-mono text-center outline-none"
              />
            </td>
            <td colSpan={4} className="p-1.5 border-x border-slate-200 text-slate-400 text-[11px] font-bold text-center">
              {lang === 'ar' ? 'أدخل بيانات المورد واضغط إضافة سريعة' : 'Enter supplier details and click Quick Add'}
            </td>
            <td className="p-1.5 border-x border-slate-200 text-center">
              <button
                type="button"
                disabled={!quickName.trim()}
                onClick={handleQuickAddSupplier}
                className="px-3 py-1.5 rounded-lg bg-[#107c41] hover:bg-emerald-800 text-white text-[11px] font-black disabled:opacity-40"
              >
                {lang === 'ar' ? '+ إضافة' : '+ Add'}
              </button>
            </td>
          </tr>
        }
        actionsWidth="min-w-[200px]"
        renderActions={(s) => (
          <div className="flex items-center justify-center gap-1">
            <button
              type="button"
              onClick={() => setShowPaymentModal(s)}
              className="px-2.5 py-1.5 bg-emerald-50 text-emerald-700 hover:bg-emerald-600 hover:text-white rounded-lg text-[11px] font-black flex items-center gap-1 transition-colors"
            >
              <DollarSign size={12}/>
              {lang === 'ar' ? 'سداد' : 'Pay'}
            </button>
            <button
              type="button"
              onClick={() => setSelectedSupplierForStatement(s)}
              className="px-2.5 py-1.5 bg-indigo-50 text-indigo-700 hover:bg-indigo-600 hover:text-white rounded-lg text-[11px] font-black flex items-center gap-1 transition-colors"
            >
              <FileText size={12}/>
              {lang === 'ar' ? 'كشف' : 'Stmt'}
            </button>
            {confirmDeleteId !== s.id ? (
              <button
                type="button"
                onClick={() => setConfirmDeleteId(s.id)}
                className="p-1.5 bg-rose-50 text-rose-600 hover:bg-rose-100 rounded-lg"
                title={lang === 'ar' ? 'حذف المورد' : 'Delete'}
              >
                <Trash2 size={13}/>
              </button>
            ) : (
              <button
                type="button"
                onClick={() => handleDeleteSupplier(s.id)}
                className="px-2 py-1.5 bg-rose-600 text-white rounded-lg text-[10px] font-black"
              >
                {lang === 'ar' ? 'تأكيد' : 'Yes'}
              </button>
            )}
          </div>
        )}
        emptyTextAr="لا يوجد موردون مسجلون حالياً"
        emptyTextEn="No suppliers found"
      />

      {/* SUPPLIER STATEMENT MODAL */}
      {selectedSupplierForStatement && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-[100] flex items-center justify-center p-3 sm:p-4 overflow-y-auto">
          <Card className="w-full max-w-4xl bg-white shadow-2xl animate-in zoom-in-95 duration-200 max-h-[92dvh] flex flex-col">
            <div className="p-4 border-b flex justify-between items-center shrink-0">
               <h3 className="font-black text-slate-800 flex items-center gap-2 uppercase tracking-tight">
                  <FileText className="text-indigo-600" size={20}/>
                  {lang === 'ar' ? `كشف حساب : ${selectedSupplierForStatement.name}` : `Statement: ${selectedSupplierForStatement.name}`}
               </h3>
               <button 
                 onClick={() => setSelectedSupplierForStatement(null)}
                 className="min-w-[40px] min-h-[40px] p-2 hover:bg-slate-100 rounded-full transition-all text-slate-400 flex items-center justify-center"
               >
                  <X size={20}/>
               </button>
            </div>
            
            <div className="p-4 sm:p-6 overflow-y-auto flex-1 space-y-6">
               {/* Summary Stats */}
               <div className="grid grid-cols-2 md:grid-cols-4 gap-3 sm:gap-4">
                  <div className="bg-slate-50 p-4 rounded-xl border border-slate-100">
                     <p className="text-[9px] font-black text-slate-400 uppercase mb-1">{lang === 'ar' ? 'الرصيد الافتتاحي' : 'Opening Bal'}</p>
                     <p className="text-sm font-black text-slate-800">
                        {selectedSupplierForStatement.openingBalance?.toLocaleString()} {curr} 
                        <span className="text-[8px] bg-slate-200 px-1 rounded ml-1 uppercase">
                          {selectedSupplierForStatement.balanceType === 'credit' ? (lang === 'ar' ? 'دائن' : 'CR') : (lang === 'ar' ? 'مدين' : 'DR')}
                        </span>
                     </p>
                  </div>
                  <div className="bg-indigo-50 p-4 rounded-xl border border-indigo-100">
                     <p className="text-[9px] font-black text-indigo-400 uppercase mb-1">{lang === 'ar' ? 'إجمالي المشتريات' : 'Total Purchases'}</p>
                     <p className="text-sm font-black text-indigo-700">
                        {purchases.filter(p => p.supplierName === selectedSupplierForStatement.name).reduce((sum, p) => sum + (p.total || 0), 0).toLocaleString()} {curr}
                     </p>
                  </div>
                  <div className="bg-green-50 p-4 rounded-xl border border-green-100">
                     <p className="text-[9px] font-black text-green-400 uppercase mb-1">{lang === 'ar' ? 'إجمالي المدفوعات' : 'Total Paid'}</p>
                     <p className="text-sm font-black text-green-700">
                        {purchases.filter(p => p.supplierName === selectedSupplierForStatement.name).reduce((sum, p) => sum + (p.paidAmount || 0), 0).toLocaleString()} {curr}
                     </p>
                  </div>
                  <div className="bg-slate-900 p-4 rounded-xl shadow-lg shadow-slate-200">
                     <p className="text-[9px] font-black text-slate-400 uppercase mb-1">{lang === 'ar' ? 'الرصيد الحالي' : 'Current Net'}</p>
                     <p className={`text-sm font-black ${getSupplierStats(selectedSupplierForStatement).balance > 0 ? 'text-rose-400' : 'text-emerald-400'}`}>
                        {Math.abs(getSupplierStats(selectedSupplierForStatement).balance).toLocaleString()} {curr}
                        <span className="text-[8px] px-1 rounded ml-1 uppercase bg-white/10">
                           {getSupplierStats(selectedSupplierForStatement).balanceLabel}
                        </span>
                     </p>
                  </div>
               </div>

               {/* Transaction History Table */}
               <div className="space-y-3">
                  <h4 className="text-xs font-black text-slate-500 uppercase tracking-widest">{lang === 'ar' ? 'سجل العمليات' : 'Transaction History'}</h4>
                  <div className="border rounded-xl overflow-x-auto">
                    <table className="w-full text-xs text-start">
                      <thead className="bg-slate-50 text-slate-400 uppercase font-black">
                        <tr>
                          <th className="p-3">{lang === 'ar' ? 'التاريخ' : 'Date'}</th>
                          <th className="p-3">{lang === 'ar' ? 'البيان' : 'Description'}</th>
                          <th className="p-3">{lang === 'ar' ? 'مدين (له)' : 'Debit (In)'}</th>
                          <th className="p-3">{lang === 'ar' ? 'دائن (عليه)' : 'Credit (Out)'}</th>
                          <th className="p-3">{lang === 'ar' ? 'الرصيد' : 'Balance'}</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-50">
                        {/* Opening Balance Row */}
                        <tr className="bg-indigo-50/30">
                          <td className="p-3 text-slate-400">{new Date(selectedSupplierForStatement.createdAt?.seconds * 1000).toLocaleDateString()}</td>
                          <td className="p-3 font-bold">{lang === 'ar' ? 'رصيد افتتاحي' : 'Opening Balance'}</td>
                          <td className="p-3">{selectedSupplierForStatement.balanceType === 'debit' ? selectedSupplierForStatement.openingBalance?.toLocaleString() : '-'}</td>
                          <td className="p-3">{selectedSupplierForStatement.balanceType === 'credit' ? selectedSupplierForStatement.openingBalance?.toLocaleString() : '-'}</td>
                          <td className="p-3 font-black">
                            {selectedSupplierForStatement.openingBalance?.toLocaleString()} 
                            <span className="text-[8px] ml-1 uppercase opacity-50">
                              {selectedSupplierForStatement.balanceType === 'credit' ? (lang === 'ar' ? 'دائن' : 'CR') : (lang === 'ar' ? 'مدين' : 'DR')}
                            </span>
                          </td>
                        </tr>
                        {/* Purchases & Payments Rows */}
                        {[
                          ...purchases
                            .filter(p => p.supplierName === selectedSupplierForStatement.name)
                            .map(p => ({ ...p, type: 'purchase' })),
                          ...supplierPayments
                            .filter(p => p.supplierName === selectedSupplierForStatement.name)
                            .map(p => ({ ...p, type: 'payment' }))
                        ]
                          .sort((a, b) => (a.createdAt?.seconds || 0) - (b.createdAt?.seconds || 0))
                          .map((item, idx) => {
                            const isPurchase = item.type === 'purchase';
                            return (
                              <tr key={item.id} className={!isPurchase ? 'bg-green-50/20' : ''}>
                                <td className="p-3 text-slate-400">{new Date(item.createdAt?.seconds * 1000).toLocaleDateString()}</td>
                                <td className="p-3">
                                  <div className="flex flex-col">
                                    <span className="font-bold">
                                      {isPurchase ? (lang === 'ar' ? 'فاتورة مشتريات' : 'Purchase Invoice') : (lang === 'ar' ? 'سداد نقدي' : 'Cash Payment')}
                                    </span>
                                    <span className="text-[9px] text-slate-400">
                                      {isPurchase ? `#${item.orderNo}` : (item.note || '-')}
                                    </span>
                                  </div>
                                </td>
                                <td className="p-3 font-bold text-green-600">{!isPurchase ? item.amount?.toLocaleString() : '-'}</td>
                                <td className="p-3 font-bold text-rose-600">{isPurchase ? item.total?.toLocaleString() : '-'}</td>
                                <td className="p-3 text-slate-300">-</td>
                              </tr>
                            );
                          })}
                        {/* If we had payments, we'd add them here too */}
                      </tbody>
                    </table>
                  </div>
               </div>
            </div>
            
            <div className="p-4 border-t bg-slate-50 shrink-0 flex justify-end">
               <button 
                 onClick={() => window.print()}
                 className="flex items-center gap-2 bg-indigo-600 text-white px-6 py-2 rounded-lg text-sm font-black shadow-lg hover:bg-indigo-700 transition-all"
               >
                 <Printer size={18}/>
                 {lang === 'ar' ? 'طباعة كشف الحساب' : 'Print Statement'}
               </button>
            </div>
          </Card>
        </div>
      )}

      {/* RECORD PAYMENT MODAL */}
      {showPaymentModal && (
        <div className="fixed inset-0 bg-slate-900/40 backdrop-blur-sm z-[70] flex items-center justify-center p-4">
          <Card className="w-full max-w-md bg-white shadow-2xl animate-in zoom-in-95 duration-200">
             <div className="p-4 border-b flex justify-between items-center">
                <h3 className="font-black text-slate-800 flex items-center gap-2">
                   <DollarSign className="text-green-600" size={20}/>
                   {lang === 'ar' ? `تسجيل دفعة : ${showPaymentModal.name}` : `Record Payment: ${showPaymentModal.name}`}
                </h3>
                <button onClick={() => setShowPaymentModal(null)} className="p-1 hover:bg-slate-100 rounded-full transition-all text-slate-400">
                   <X size={20}/>
                </button>
             </div>
             <div className="p-6 space-y-4">
                <div className="space-y-1">
                   <label className="text-[10px] font-black text-slate-400 uppercase">{lang === 'ar' ? 'المبلغ' : 'Amount'}</label>
                   <input 
                     type="number"
                     value={paymentAmount}
                     onChange={e => setPaymentAmount(e.target.value)}
                     className="w-full p-3 border rounded-xl text-lg font-black focus:ring-2 focus:ring-green-500 outline-none"
                     placeholder="0.00"
                   />
                </div>
                <div className="space-y-1">
                   <label className="text-[10px] font-black text-slate-400 uppercase">{lang === 'ar' ? 'ملاحظات' : 'Notes'}</label>
                   <textarea 
                     value={paymentNote}
                     onChange={e => setPaymentNote(e.target.value)}
                     className="w-full p-3 border rounded-xl text-sm focus:ring-2 focus:ring-green-500 outline-none min-h-[80px]"
                     placeholder={lang === 'ar' ? "مثال: سداد جزء من الحساب" : "e.g. Partial payment"}
                   />
                </div>
                <button 
                  onClick={handleRecordPayment}
                  className="w-full bg-green-600 text-white p-4 rounded-xl font-black shadow-lg shadow-green-100 hover:bg-green-700 transition-all flex items-center justify-center gap-2"
                >
                  <Save size={18}/>
                  {lang === 'ar' ? 'تأكيد السداد' : 'Confirm Payment'}
                </button>
             </div>
          </Card>
        </div>
      )}
    </div>
  );
});
const CustomersView = memo(({ lang, currency }: { lang: 'ar' | 'en', currency?: string }) => {
  const t = translations[lang];
  const curr = currency || "EGP";
  const [customers, setCustomers] = useState<any[]>([]);
  const [sales, setSales] = useState<any[]>([]);
  const [customerPayments, setCustomerPayments] = useState<any[]>([]);
  const [showAdd, setShowAdd] = useState(false);
  const [editingId, setEditingId] = useState<string | null>(null);

  const [searchTerm, setSearchTerm] = useState("");
  const [newCustomerName, setNewCustomerName] = useState("");
  const [newCustomerPhone, setNewCustomerPhone] = useState("");
  const [newCustomerCountry, setNewCustomerCountry] = useState("Egypt");
  const [newCustomerProvince, setNewCustomerProvince] = useState("");
  const [newCustomerCity, setNewCustomerCity] = useState("");
  const [newCustomerStreet, setNewCustomerStreet] = useState("");
  const [openingBalance, setOpeningBalance] = useState("0");
  const [balanceType, setBalanceType] = useState<'credit' | 'debit'>('debit');
  const [selectedCustomerForStatement, setSelectedCustomerForStatement] = useState<any>(null);
  const [showPaymentModal, setShowPaymentModal] = useState<any>(null);
  const [paymentAmount, setPaymentAmount] = useState("");
  const [paymentNote, setPaymentNote] = useState("");
  const [customerFeedback, setCustomerFeedback] = useState<{ type: 'success' | 'error'; message: string } | null>(null);
  const [customerToDelete, setCustomerToDelete] = useState<any>(null);

  useEffect(() => {
    const unsubCustomers = onSnapshot(collection(db, "customers"), (snapshot) => {
      setCustomers(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    }, (error) => {
      handleFirestoreError(error, OperationType.LIST, "customers");
    });
    const unsubSales = onSnapshot(collection(db, "sales"), (snapshot) => {
      setSales(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });
    const unsubPayments = onSnapshot(collection(db, "customerPayments"), (snapshot) => {
      setCustomerPayments(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });
    return () => { unsubCustomers(); unsubSales(); unsubPayments(); };
  }, []);

  const getCustomerStats = useCallback((customer: any) => {
    const custSales = sales.filter(s => s.customerName === customer.name);
    const custPayments = customerPayments.filter(p => p.customerName === customer.name || p.customerId === customer.id);
    
    const totalSales = custSales.reduce((sum, s) => sum + (s.total || s.amount || 0), 0);
    const totalPaidInSales = custSales.reduce((sum, s) => sum + (s.paidAmount || 0), 0);
    const totalExtraPayments = custPayments.reduce((sum, p) => sum + (p.amount || 0), 0);
    
    const totalPaid = totalPaidInSales + totalExtraPayments;
    
    let balance = (customer.openingBalance || 0) * (customer.balanceType === 'debit' ? 1 : -1);
    balance += (totalSales - totalPaid);
    
    return {
      totalSales,
      totalPaid,
      balance,
      balanceLabel: balance > 0 ? (lang === 'ar' ? 'مدين' : 'Debit') : (lang === 'ar' ? 'دائن' : 'Credit')
    };
  }, [sales, customerPayments, lang]);

  const handleAddCustomer = async () => {
    if (!newCustomerName.trim()) {
      setCustomerFeedback({
        type: 'error',
        message: lang === 'ar' ? 'برجاء إدخال اسم العميل' : 'Please enter customer name'
      });
      return;
    }
    const customerData = {
      name: newCustomerName.trim().slice(0, 100),
      phone: newCustomerPhone.trim().slice(0, 30),
      country: (newCustomerCountry.trim() || "Egypt").slice(0, 100),
      province: newCustomerProvince.trim().slice(0, 100),
      city: newCustomerCity.trim().slice(0, 100),
      street: newCustomerStreet.trim().slice(0, 200),
      openingBalance: parseFloat(openingBalance) || 0,
      balanceType,
      updatedAt: serverTimestamp()
    };
    try {
      if (editingId) {
        await updateDoc(doc(db, "customers", editingId), customerData);
        setCustomerFeedback({
          type: 'success',
          message: lang === 'ar' ? `تم تحديث بيانات العميل "${customerData.name}" بنجاح` : `Updated "${customerData.name}" successfully`
        });
      } else {
        await addDoc(collection(db, "customers"), { ...customerData, createdAt: serverTimestamp() });
        setCustomerFeedback({
          type: 'success',
          message: lang === 'ar' ? `تمت إضافة العميل "${customerData.name}" بنجاح` : `Added "${customerData.name}" successfully`
        });
      }
      resetForm();
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, "customers");
    }
  };

  const handleUpdateCustomerCell = useCallback(async (customerId: string, field: string, value: any) => {
    try {
      await updateDoc(doc(db, "customers", customerId), {
        [field]: value,
        updatedAt: serverTimestamp(),
      });
    } catch (err) {
      handleFirestoreError(err, OperationType.UPDATE, `customers/${customerId}`);
      throw err;
    }
  }, []);

  const handleQuickAddCustomerRow = useCallback(async (row: {
    name: string;
    phone: string;
    country: string;
    province: string;
    city: string;
    street: string;
    openingBalance: number;
    balanceType: 'debit' | 'credit';
  }) => {
    try {
      await addDoc(collection(db, "customers"), {
        name: row.name.trim().slice(0, 100),
        phone: row.phone.trim().slice(0, 30),
        country: (row.country.trim() || "Egypt").slice(0, 100),
        province: row.province.trim().slice(0, 100),
        city: row.city.trim().slice(0, 100),
        street: row.street.trim().slice(0, 200),
        openingBalance: Number(row.openingBalance) || 0,
        balanceType: row.balanceType === 'credit' ? 'credit' : 'debit',
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    } catch (err) {
      handleFirestoreError(err, OperationType.CREATE, "customers");
      throw err;
    }
  }, []);

  const handleBulkImportCustomers = useCallback(async (rows: Array<{
    name: string;
    phone: string;
    country: string;
    province: string;
    city: string;
    street: string;
    openingBalance: number;
    balanceType: 'debit' | 'credit';
  }>) => {
    let added = 0;
    try {
      const chunkSize = 400;
      for (let i = 0; i < rows.length; i += chunkSize) {
        const chunk = rows.slice(i, i + chunkSize);
        const batch = writeBatch(db);
        for (const r of chunk) {
          const ref = doc(collection(db, "customers"));
          batch.set(ref, {
            name: r.name.trim().slice(0, 100),
            phone: r.phone.trim().slice(0, 30),
            country: (r.country.trim() || "Egypt").slice(0, 100),
            province: r.province.trim().slice(0, 100),
            city: r.city.trim().slice(0, 100),
            street: r.street.trim().slice(0, 200),
            openingBalance: Number(r.openingBalance) || 0,
            balanceType: r.balanceType === 'credit' ? 'credit' : 'debit',
            createdAt: serverTimestamp(),
            updatedAt: serverTimestamp(),
          });
          added++;
        }
        await batch.commit();
      }
      return added;
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, "customers");
      throw err;
    }
  }, []);

  const resetForm = () => {
    setNewCustomerName("");
    setNewCustomerPhone("");
    setNewCustomerCountry("Egypt");
    setNewCustomerProvince("");
    setNewCustomerCity("");
    setNewCustomerStreet("");
    setOpeningBalance("0");
    setBalanceType('debit');
    setEditingId(null);
    setShowAdd(false);
  };

  const handleEditClick = (c: any) => {
    setEditingId(c.id);
    setNewCustomerName(c.name || "");
    setNewCustomerPhone(c.phone || "");
    setNewCustomerCountry(c.country || "Egypt");
    setNewCustomerProvince(c.province || "");
    setNewCustomerCity(c.city || "");
    setNewCustomerStreet(c.street || "");
    setOpeningBalance(c.openingBalance?.toString() || "0");
    setBalanceType(c.balanceType || 'debit');
    setShowAdd(true);
  };

  const confirmDeleteCustomer = async () => {
    if (!customerToDelete) return;
    const target = customerToDelete;
    setCustomerToDelete(null);
    try {
      await deleteDoc(doc(db, "customers", target.id));
      setCustomerFeedback({
        type: 'success',
        message: lang === 'ar' ? `تم حذف العميل "${target.name}" بنجاح` : `Deleted customer "${target.name}"`
      });
    } catch (err) {
      handleFirestoreError(err, OperationType.DELETE, "customers/" + target.id);
    }
  };

  const handleRecordPayment = async () => {
    if (!showPaymentModal || !paymentAmount) return;
    try {
      await addDoc(collection(db, "customerPayments"), {
        customerId: showPaymentModal.id,
        customerName: showPaymentModal.name,
        amount: parseFloat(paymentAmount) || 0,
        date: new Date().toISOString().split('T')[0],
        paymentMethod: 'cash',
        note: paymentNote.trim(),
        createdAt: serverTimestamp()
      });
      const paidForName = showPaymentModal.name;
      const paidValStr = Number(paymentAmount).toLocaleString();
      setShowPaymentModal(null);
      setPaymentAmount("");
      setPaymentNote("");
      setCustomerFeedback({
        type: 'success',
        message: lang === 'ar'
          ? `تم تسجيل تحصيل ${paidValStr} ${curr} من العميل "${paidForName}" بنجاح`
          : `Recorded payment of ${paidValStr} ${curr} from "${paidForName}"`
      });
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, "customerPayments");
    }
  };

  return (
    <div className="space-y-8 animate-in fade-in slide-in-from-bottom-4 duration-700">
      {/* STATS SUMMARY CARDS */}
      <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
        <Card className="p-8 bg-white border-none shadow-[0_20px_50px_rgba(0,0,0,0.04)] rounded-[2.5rem] relative overflow-hidden group">
          <div className="absolute top-0 right-0 w-32 h-32 bg-rose-50 rounded-bl-full -mr-10 -mt-10 opacity-50 group-hover:scale-110 transition-transform duration-700"></div>
          <div className="flex justify-between items-start relative z-10">
            <div>
              <p className="text-[10px] font-black text-rose-400 uppercase tracking-widest mb-2">{lang === 'ar' ? 'إجمالي مديونيات العملاء' : 'Total Customer Debt'}</p>
              <h4 className="text-3xl font-black text-slate-800 tracking-tight">
                {customers.reduce((sum, c) => {
                  const b = getCustomerStats(c).balance;
                  return sum + (b > 0 ? b : 0);
                }, 0).toLocaleString()} <span className="text-xs font-bold text-slate-300 ml-1">{curr}</span>
              </h4>
              <p className="text-[10px] font-bold text-slate-400 mt-2 flex items-center gap-1">
                 <TrendingUp size={12} className="text-rose-500"/>
                 {lang === 'ar' ? 'الأرصدة المستحقة للتحصيل' : 'Outstanding receivables'}
              </p>
            </div>
            <div className="w-12 h-12 bg-rose-50 rounded-2xl flex items-center justify-center text-rose-600 shadow-inner">
              <TrendingUp size={24}/>
            </div>
          </div>
        </Card>

        <Card className="p-8 bg-white border-none shadow-[0_20px_50px_rgba(0,0,0,0.04)] rounded-[2.5rem] relative overflow-hidden group">
          <div className="absolute top-0 right-0 w-32 h-32 bg-emerald-50 rounded-bl-full -mr-10 -mt-10 opacity-50 group-hover:scale-110 transition-transform duration-700"></div>
          <div className="flex justify-between items-start relative z-10">
            <div>
              <p className="text-[10px] font-black text-emerald-400 uppercase tracking-widest mb-2">{lang === 'ar' ? 'أرصدة عملاء (دائنة)' : 'Customer Credits'}</p>
              <h4 className="text-3xl font-black text-slate-800 tracking-tight">
                {customers.reduce((sum, c) => {
                  const b = getCustomerStats(c).balance;
                  return sum + (b < 0 ? Math.abs(b) : 0);
                }, 0).toLocaleString()} <span className="text-xs font-bold text-slate-300 ml-1">{curr}</span>
              </h4>
              <p className="text-[10px] font-bold text-slate-400 mt-2 flex items-center gap-1">
                 <CheckCircle2 size={12} className="text-emerald-500"/>
                 {lang === 'ar' ? 'دفعات مقدمة / أرصدة مستحقة' : 'Advance payments / Overpaid'}
              </p>
            </div>
            <div className="w-12 h-12 bg-emerald-50 rounded-2xl flex items-center justify-center text-emerald-600 shadow-inner">
              <DollarSign size={24}/>
            </div>
          </div>
        </Card>

        <Card className="p-8 bg-white border-none shadow-[0_20px_50px_rgba(0,0,0,0.04)] rounded-[2.5rem] relative overflow-hidden group">
          <div className="absolute top-0 right-0 w-32 h-32 bg-indigo-50 rounded-bl-full -mr-10 -mt-10 opacity-50 group-hover:scale-110 transition-transform duration-700"></div>
          <div className="flex justify-between items-start relative z-10">
            <div>
              <p className="text-[10px] font-black text-indigo-400 uppercase tracking-widest mb-2">{lang === 'ar' ? 'قاعدة العملاء' : 'Customer Base'}</p>
              <h4 className="text-3xl font-black text-slate-800 tracking-tight">
                {customers.length}
              </h4>
              <p className="text-[10px] font-bold text-slate-400 mt-2">{lang === 'ar' ? 'إجمالي العملاء المسجلين' : 'Total registered customers'}</p>
            </div>
            <div className="w-12 h-12 bg-indigo-50 rounded-2xl flex items-center justify-center text-indigo-600 shadow-inner">
              <UsersIcon size={24}/>
            </div>
          </div>
        </Card>
      </div>

      <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-6 bg-white/50 backdrop-blur-xl p-6 rounded-[2rem] border border-white shadow-sm">
         <div className="flex-1 w-full md:w-auto">
            <h3 className="font-black text-3xl text-slate-900 tracking-tight flex items-center gap-3">
               <div className="w-2 h-8 bg-indigo-600 rounded-full shadow-[0_0_15px_rgba(79,70,229,0.3)]"></div>
               {lang === 'ar' ? 'إدارة العملاء' : 'Customer CRM'}
            </h3>
            <div className="mt-4 relative w-full md:w-96 group">
                <Search size={18} className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400 group-focus-within:text-indigo-600 transition-colors"/>
                <input 
                  value={searchTerm}
                  onChange={e => setSearchTerm(e.target.value)}
                  className="w-full pl-12 pr-4 py-3.5 bg-white border border-slate-100 rounded-2xl text-sm font-bold focus:ring-4 focus:ring-indigo-100 transition-all outline-none"
                  placeholder={lang === 'ar' ? 'بحث باسم العميل...' : 'Search customers...'}
                />
            </div>
         </div>
         <button 
           onClick={() => { if (showAdd) resetForm(); else setShowAdd(true); }}
           className={`${showAdd ? 'bg-slate-900' : 'bg-indigo-600 shadow-indigo-100 shadow-xl'} text-white px-8 py-4 rounded-2xl font-black transition-all hover:opacity-90 active:scale-95 flex items-center gap-2`}
         >
           {showAdd ? (lang === 'ar' ? 'إغلاق' : 'Close') : (
              <><PlusCircle size={18}/> {lang === 'ar' ? 'إضافة عميل جديد' : 'Add Customer'}</>
           )}
         </button>
      </div>

      {showAdd && (
        <Card className="p-8 bg-white/80 backdrop-blur-xl border-none shadow-[0_20px_50px_rgba(0,0,0,0.04)] rounded-[2.5rem] animate-in zoom-in-95 duration-500">
           <h4 className="font-black text-xl text-slate-900 mb-6 flex items-center gap-2">
              <div className="w-1.5 h-6 bg-indigo-200 rounded-full"></div>
              {editingId ? (lang === 'ar' ? 'تعديل بيانات العميل' : 'Edit Customer Information') : (lang === 'ar' ? 'بيانات العميل الجديد' : 'New Customer Entry')}
           </h4>
           <div className="grid grid-cols-1 md:grid-cols-4 gap-6">
              <div className="space-y-2">
                 <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">{lang === 'ar' ? 'اسم العميل' : 'Customer Name'}</label>
                 <input 
                   value={newCustomerName}
                   onChange={e => setNewCustomerName(e.target.value)}
                   className="w-full px-4 py-3.5 bg-slate-50 border border-slate-100 rounded-2xl text-sm font-bold focus:ring-4 focus:ring-indigo-100 transition-all outline-none"
                   placeholder={lang === 'ar' ? "مثال: أحمد محمد" : "e.g. Ahmed Mohamed"}
                 />
              </div>
              <div className="space-y-2">
                 <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">{lang === 'ar' ? 'رقم الهاتف' : 'Phone'}</label>
                 <input 
                   value={newCustomerPhone}
                   onChange={e => setNewCustomerPhone(e.target.value)}
                   className="w-full px-4 py-3.5 bg-slate-50 border border-slate-100 rounded-2xl text-sm font-bold focus:ring-4 focus:ring-indigo-100 transition-all outline-none"
                   placeholder="01xxxxxxxxx"
                 />
              </div>
              <div className="space-y-2">
                 <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">{lang === 'ar' ? 'البلد' : 'Country'}</label>
                 <input 
                   value={newCustomerCountry}
                   onChange={e => setNewCustomerCountry(e.target.value)}
                   className="w-full px-4 py-3.5 bg-slate-50 border border-slate-100 rounded-2xl text-sm font-bold focus:ring-4 focus:ring-indigo-100 transition-all outline-none"
                 />
              </div>
              <div className="space-y-2">
                 <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">{lang === 'ar' ? 'المحافظة' : 'Province'}</label>
                 <input 
                   value={newCustomerProvince}
                   onChange={e => setNewCustomerProvince(e.target.value)}
                   className="w-full px-4 py-3.5 bg-slate-50 border border-slate-100 rounded-2xl text-sm font-bold focus:ring-4 focus:ring-indigo-100 transition-all outline-none"
                 />
              </div>
              <div className="space-y-2">
                 <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">{lang === 'ar' ? 'الرصيد الافتتاحي' : 'Opening Bal'}</label>
                 <input 
                   type="number"
                   value={openingBalance}
                   onChange={e => setOpeningBalance(e.target.value)}
                   className="w-full px-4 py-3.5 bg-slate-50 border border-slate-100 rounded-2xl text-sm font-bold focus:ring-4 focus:ring-indigo-100 transition-all outline-none"
                 />
              </div>
              <div className="space-y-2">
                 <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">{lang === 'ar' ? 'نوع الرصيد' : 'Bal Type'}</label>
                 <select 
                   value={balanceType}
                   onChange={e => setBalanceType(e.target.value as any)}
                   className="w-full px-4 py-3.5 bg-slate-50 border border-slate-100 rounded-2xl text-sm font-bold focus:ring-4 focus:ring-indigo-100 transition-all outline-none"
                 >
                   <option value="debit">{lang === 'ar' ? 'مدين (عليه)' : 'Debit (Owes Us)'}</option>
                   <option value="credit">{lang === 'ar' ? 'دائن (له)' : 'Credit (Owes Him)'}</option>
                 </select>
              </div>
              <div className="space-y-2 md:col-span-2">
                 <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">{lang === 'ar' ? 'العنوان بالتفصيل' : 'Full Address'}</label>
                 <input 
                    value={newCustomerStreet}
                    onChange={e => setNewCustomerStreet(e.target.value)}
                    className="w-full px-4 py-3.5 bg-slate-50 border border-slate-100 rounded-2xl text-sm font-bold focus:ring-4 focus:ring-indigo-100 transition-all outline-none"
                    placeholder={lang === 'ar' ? "الشارع / رقم المنزل..." : "Street / House number..."}
                  />
               </div>
            </div>
            <div className="flex gap-4 mt-8">
             <button 
                  onClick={handleAddCustomer}
                  className="flex-1 bg-slate-900 text-white p-5 rounded-2xl font-black hover:bg-slate-800 transition-all shadow-xl shadow-slate-200 flex items-center justify-center gap-3"
                >
                  <Save size={20}/>
                  {editingId ? (lang === 'ar' ? 'تحديث البيانات' : 'Update Record') : (lang === 'ar' ? 'حفظ العميل' : 'Save Record')}
                </button>
                {editingId && (
                  <button 
                    onClick={resetForm}
                    className="px-8 py-5 bg-slate-100 text-slate-600 rounded-2xl font-bold hover:bg-slate-200 transition-all"
                  >
                    {lang === 'ar' ? 'إلغاء' : 'Cancel'}
                  </button>
                )}
            </div>
         </Card>
       )}

      {customerFeedback && (
        <div className={`p-3.5 rounded-2xl text-xs font-bold flex items-center justify-between gap-2 ${customerFeedback.type === 'success' ? 'bg-emerald-50 text-emerald-700 border border-emerald-200' : 'bg-rose-50 text-rose-700 border border-rose-200'}`}>
          <span className="flex items-center gap-2">
            {customerFeedback.type === 'success' ? <CheckCircle2 size={16} /> : <AlertTriangle size={16} />}
            {customerFeedback.message}
          </span>
          <button type="button" onClick={() => setCustomerFeedback(null)} className="opacity-60 hover:opacity-100">
            <X size={14} />
          </button>
        </div>
      )}

      {/* EXCEL WORKBOOK SHEETS VIEW FOR CUSTOMERS */}
      <CustomersExcelSheet
        customers={customers}
        lang={lang}
        currency={curr}
        getCustomerStats={getCustomerStats}
        onUpdateCustomerCell={handleUpdateCustomerCell}
        onQuickAddRow={handleQuickAddCustomerRow}
        onBulkImport={handleBulkImportCustomers}
        onOpenStatement={(c) => setSelectedCustomerForStatement(c)}
        onOpenPayment={(c) => setShowPaymentModal(c)}
        onOpenFullEdit={handleEditClick}
        onRequestDelete={(c) => setCustomerToDelete(c)}
        searchTerm={searchTerm}
        onSearchTermChange={setSearchTerm}
      />

        {selectedCustomerForStatement && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-[100] flex items-center justify-center p-3 sm:p-4 overflow-y-auto">
          <Card className="w-full max-w-4xl bg-white shadow-2xl animate-in zoom-in-95 duration-200 max-h-[92dvh] flex flex-col">
            <div className="p-4 border-b flex justify-between items-center shrink-0">
               <h3 className="font-black text-slate-800 flex items-center gap-2 uppercase tracking-tight">
                  <FileText className="text-indigo-600" size={20}/>
                  {lang === 'ar' ? `كشف حساب : ${selectedCustomerForStatement.name}` : `Statement: ${selectedCustomerForStatement.name}`}
               </h3>
               <button 
                 onClick={() => setSelectedCustomerForStatement(null)}
                 className="min-w-[40px] min-h-[40px] p-2 hover:bg-slate-100 rounded-full transition-all text-slate-400 flex items-center justify-center"
               >
                  <X size={20}/>
               </button>
            </div>
            
            <div className="p-4 sm:p-6 overflow-y-auto flex-1 space-y-6">
               {/* Summary Stats */}
               <div className="grid grid-cols-2 md:grid-cols-4 gap-3 sm:gap-4">
                  <div className="bg-slate-50 p-4 rounded-xl border border-slate-100">
                     <p className="text-[9px] font-black text-slate-400 uppercase mb-1">{lang === 'ar' ? 'الرصيد الافتتاحي' : 'Opening Bal'}</p>
                     <p className="text-sm font-black text-slate-800">
                        {selectedCustomerForStatement.openingBalance?.toLocaleString()} {curr} 
                        <span className="text-[8px] bg-slate-200 px-1 rounded ml-1 uppercase">
                          {selectedCustomerForStatement.balanceType === 'debit' ? (lang === 'ar' ? 'مدين' : 'DR') : (lang === 'ar' ? 'دائن' : 'CR')}
                        </span>
                     </p>
                  </div>
                  <div className="bg-indigo-50 p-4 rounded-xl border border-indigo-100">
                     <p className="text-[9px] font-black text-indigo-400 uppercase mb-1">{lang === 'ar' ? 'إجمالي المبيعات' : 'Total Sales'}</p>
                     <p className="text-sm font-black text-indigo-700">
                        {sales.filter(s => s.customerName === selectedCustomerForStatement.name).reduce((sum, s) => sum + (s.total || s.amount || 0), 0).toLocaleString()} {curr}
                     </p>
                  </div>
                  <div className="bg-green-50 p-4 rounded-xl border border-green-100">
                     <p className="text-[9px] font-black text-green-400 uppercase mb-1">{lang === 'ar' ? 'إجمالي المحصل' : 'Total Collected'}</p>
                     <p className="text-sm font-black text-green-700">
                        {getCustomerStats(selectedCustomerForStatement).totalPaid.toLocaleString()} {curr}
                     </p>
                  </div>
                  <div className="bg-slate-900 p-4 rounded-xl shadow-lg shadow-slate-200">
                     <p className="text-[9px] font-black text-slate-400 uppercase mb-1">{lang === 'ar' ? 'الباقي على العميل' : 'Balance Due'}</p>
                     <p className={`text-sm font-black ${getCustomerStats(selectedCustomerForStatement).balance > 0 ? 'text-rose-400' : 'text-emerald-400'}`}>
                        {Math.abs(getCustomerStats(selectedCustomerForStatement).balance).toLocaleString()} {curr}
                        <span className="text-[8px] px-1 rounded ml-1 uppercase bg-white/10">
                           {getCustomerStats(selectedCustomerForStatement).balanceLabel}
                        </span>
                     </p>
                  </div>
               </div>

               {/* Transaction History Table */}
               <div className="space-y-3">
                  <h4 className="text-xs font-black text-slate-500 uppercase tracking-widest">{lang === 'ar' ? 'سجل العمليات' : 'Transaction History'}</h4>
                  <div className="border rounded-xl overflow-x-auto">
                    <table className="w-full text-xs text-start">
                      <thead className="bg-slate-50 text-slate-400 uppercase font-black">
                        <tr>
                          <th className="p-3">{lang === 'ar' ? 'التاريخ' : 'Date'}</th>
                          <th className="p-3">{lang === 'ar' ? 'البيان' : 'Description'}</th>
                          <th className="p-3">{lang === 'ar' ? 'مدين (عليه)' : 'Debit (Out)'}</th>
                          <th className="p-3">{lang === 'ar' ? 'دائن (له)' : 'Credit (In)'}</th>
                          <th className="p-3">{lang === 'ar' ? 'الرصيد' : 'Balance'}</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-50">
                        {/* Opening Balance Row */}
                        <tr className="bg-indigo-50/30">
                          <td className="p-3 text-slate-400">{selectedCustomerForStatement.createdAt ? new Date(selectedCustomerForStatement.createdAt?.seconds * 1000).toLocaleDateString() : '-'}</td>
                          <td className="p-3 font-bold">{lang === 'ar' ? 'رصيد افتتاحي' : 'Opening Balance'}</td>
                          <td className="p-3 font-bold text-rose-600">{selectedCustomerForStatement.balanceType === 'debit' ? selectedCustomerForStatement.openingBalance?.toLocaleString() : '-'}</td>
                          <td className="p-3 font-bold text-green-600">{selectedCustomerForStatement.balanceType === 'credit' ? selectedCustomerForStatement.openingBalance?.toLocaleString() : '-'}</td>
                          <td className="p-3 font-black">
                            {selectedCustomerForStatement.openingBalance?.toLocaleString()} 
                            <span className="text-[8px] ml-1 uppercase opacity-50">
                              {selectedCustomerForStatement.balanceType === 'debit' ? (lang === 'ar' ? 'مدين' : 'DR') : (lang === 'ar' ? 'دائن' : 'CR')}
                            </span>
                          </td>
                        </tr>
                        {/* Sales & Payments Rows */}
                        {(() => {
                          let runningBalance = (selectedCustomerForStatement.openingBalance || 0) * (selectedCustomerForStatement.balanceType === 'debit' ? 1 : -1);
                          return [
                            ...sales
                              .filter(s => s.customerName === selectedCustomerForStatement.name)
                              .map(s => ({ ...s, type: 'sale' })),
                            ...customerPayments
                              .filter(p => p.customerName === selectedCustomerForStatement.name)
                              .map(p => ({ ...p, type: 'payment' }))
                          ]
                            .sort((a, b) => (a.createdAt?.seconds || 0) - (b.createdAt?.seconds || 0))
                            .map((item, idx) => {
                              const isSale = item.type === 'sale';
                              const amount = (item.total || item.amount || 0);
                              if (isSale) runningBalance += amount;
                              else runningBalance -= amount;

                              return (
                                <tr key={item.id} className={!isSale ? 'bg-green-50/20' : ''}>
                                  <td className="p-3 text-slate-400">{new Date(item.createdAt?.seconds * 1000).toLocaleDateString()}</td>
                                  <td className="p-3">
                                    <div className="flex flex-col">
                                      <span className="font-bold">
                                        {isSale ? (lang === 'ar' ? 'فاتورة مبيعات' : 'Sales Invoice') : (lang === 'ar' ? 'تحصيل نقدي' : 'Cash Receipt')}
                                      </span>
                                      <span className="text-[9px] text-slate-400">
                                        {isSale ? `#${item.invoiceNo || item.id.slice(-6)}` : (item.note || '-')}
                                      </span>
                                    </div>
                                  </td>
                                  <td className="p-3 font-bold text-rose-600">{isSale ? amount.toLocaleString() : '-'}</td>
                                  <td className="p-3 font-bold text-green-600">{!isSale ? amount.toLocaleString() : '-'}</td>
                                  <td className="p-3 font-black">
                                    {Math.abs(runningBalance).toLocaleString()}
                                    <span className="text-[8px] ml-1 uppercase opacity-50">
                                      {runningBalance >= 0 ? (lang === 'ar' ? 'مدين' : 'DR') : (lang === 'ar' ? 'دائن' : 'CR')}
                                    </span>
                                  </td>
                                </tr>
                              );
                            });
                        })()}
                      </tbody>
                    </table>
                  </div>
               </div>
            </div>
            
            <div className="p-4 border-t bg-slate-50 shrink-0 flex justify-end">
               <button 
                 onClick={() => window.print()}
                 className="flex items-center gap-2 bg-indigo-600 text-white px-6 py-2 rounded-lg text-sm font-black shadow-lg hover:bg-indigo-700 transition-all"
               >
                 <Printer size={18}/>
                 {lang === 'ar' ? 'طباعة كشف الحساب' : 'Print Statement'}
               </button>
            </div>
          </Card>
        </div>
      )}

      {/* RECORD CUSTOMER PAYMENT MODAL */}
      {showPaymentModal && (
        <div className="fixed inset-0 bg-slate-900/40 backdrop-blur-sm z-[70] flex items-center justify-center p-4">
          <Card className="w-full max-w-md bg-white shadow-2xl animate-in zoom-in-95 duration-200">
             <div className="p-4 border-b flex justify-between items-center">
                <h3 className="font-black text-slate-800 flex items-center gap-2">
                   <DollarSign className="text-green-600" size={20}/>
                   {lang === 'ar' ? `تحصيل من : ${showPaymentModal.name}` : `Collect from: ${showPaymentModal.name}`}
                </h3>
                <button onClick={() => setShowPaymentModal(null)} className="p-1 hover:bg-slate-100 rounded-full transition-all text-slate-400">
                   <X size={20}/>
                </button>
             </div>
             <div className="p-6 space-y-4">
                <div className="space-y-1">
                   <label className="text-[10px] font-black text-slate-400 uppercase">{lang === 'ar' ? 'المبلغ المحصل' : 'Amount Collected'}</label>
                   <input 
                     type="number"
                     value={paymentAmount}
                     onChange={e => setPaymentAmount(e.target.value)}
                     className="w-full p-3 border rounded-xl text-lg font-black focus:ring-2 focus:ring-green-500 outline-none"
                     placeholder="0.00"
                   />
                </div>
                <div className="space-y-1">
                   <label className="text-[10px] font-black text-slate-400 uppercase">{lang === 'ar' ? 'ملاحظات' : 'Notes'}</label>
                   <textarea 
                     value={paymentNote}
                     onChange={e => setPaymentNote(e.target.value)}
                     className="w-full p-3 border rounded-xl text-sm focus:ring-2 focus:ring-green-500 outline-none min-h-[80px]"
                     placeholder={lang === 'ar' ? "مثال: سداد جزء من المديونية" : "e.g. Partial debt payment"}
                   />
                </div>
                <button 
                  onClick={handleRecordPayment}
                  className="w-full bg-green-600 text-white p-4 rounded-xl font-black shadow-lg shadow-green-100 hover:bg-green-700 transition-all flex items-center justify-center gap-2"
                >
                  <Save size={18}/>
                  {lang === 'ar' ? 'تأكيد التحصيل' : 'Confirm Collection'}
                </button>
             </div>
          </Card>
        </div>
      )}

      {/* DELETE CUSTOMER CONFIRM MODAL */}
      {customerToDelete && (
        <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-sm z-[80] flex items-center justify-center p-4">
          <Card className="w-full max-w-md bg-white shadow-2xl p-6 space-y-4">
            <div className="flex items-center gap-3">
              <div className="w-11 h-11 rounded-2xl bg-rose-50 text-rose-600 flex items-center justify-center shrink-0">
                <Trash2 size={22} />
              </div>
              <div>
                <h4 className="font-black text-slate-900 text-base">
                  {lang === 'ar' ? 'تأكيد حذف العميل' : 'Confirm Delete Customer'}
                </h4>
                <p className="text-xs text-slate-500 font-bold mt-0.5">
                  {lang === 'ar'
                    ? `هل أنت متأكد من حذف العميل "${customerToDelete.name}"؟`
                    : `Are you sure you want to delete "${customerToDelete.name}"?`}
                </p>
              </div>
            </div>
            <div className="flex items-center justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setCustomerToDelete(null)}
                className="px-4 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-black"
              >
                {lang === 'ar' ? 'إلغاء' : 'Cancel'}
              </button>
              <button
                type="button"
                onClick={confirmDeleteCustomer}
                className="px-5 py-2 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-xs font-black shadow-md"
              >
                {lang === 'ar' ? 'تأكيد الحذف' : 'Delete'}
              </button>
            </div>
          </Card>
        </div>
      )}
    </div>
  );
});

const PurchasesView = memo(({ lang, currency }: { lang: 'ar' | 'en', currency?: string }) => {
  const t = translations[lang];
  const curr = currency || "EGP";
  const [purchases, setPurchases] = useState<any[]>([]);
  const [products, setProducts] = useState<any[]>([]);
  const [suppliers, setSuppliers] = useState<any[]>([]);
  const [customers, setCustomers] = useState<any[]>([]);
  const [categories, setCategories] = useState<any[]>([]);
  const [safes, setSafes] = useState<any[]>([]);
  const [selectedSafeId, setSelectedSafeId] = useState<string>("");
  const [selectedCategory, setSelectedCategory] = useState<string>("all");
  const [productSearch, setProductSearch] = useState("");
  const [showForm, setShowForm] = useState(false);
  const [editingId, setEditingId] = useState<string | null>(null);
  const [originalEditingItems, setOriginalEditingItems] = useState<any[]>([]);
  const [purchaseFeedback, setPurchaseFeedback] = useState<{ type: 'success' | 'error'; message: string } | null>(null);
  const [savingQuickCustomer, setSavingQuickCustomer] = useState<boolean>(false);
  const [purchaseSearch, setPurchaseSearch] = useState("");
  const [purchaseStartDate, setPurchaseStartDate] = useState("");
  const [purchaseEndDate, setPurchaseEndDate] = useState("");
  const [purchaseConfirmDeleteId, setPurchaseConfirmDeleteId] = useState<string | null>(null);
  const [isMaximized, setIsMaximized] = useState<boolean>(false);
  const [soundEnabled, setSoundEnabled] = useState<boolean>(() => {
    try {
      return localStorage.getItem('purchases_sound_enabled') !== 'false';
    } catch {
      return true;
    }
  });
  const audioCtxRef = useRef<AudioContext | null>(null);

  const playItemSound = useCallback((kind: 'add' | 'step' = 'add') => {
    if (!soundEnabled) return;
    try {
      const AudioCtx = window.AudioContext || (window as any).webkitAudioContext;
      if (!AudioCtx) return;
      if (!audioCtxRef.current) {
        audioCtxRef.current = new AudioCtx();
      }
      const ctx = audioCtxRef.current;
      if (ctx.state === 'suspended') {
        ctx.resume().catch(() => {});
      }
      const now = ctx.currentTime;
      const osc = ctx.createOscillator();
      const gain = ctx.createGain();
      osc.type = 'sine';
      if (kind === 'add') {
        osc.frequency.setValueAtTime(880, now);
        osc.frequency.exponentialRampToValueAtTime(1174.66, now + 0.065);
        gain.gain.setValueAtTime(0.001, now);
        gain.gain.linearRampToValueAtTime(0.14, now + 0.012);
        gain.gain.exponentialRampToValueAtTime(0.001, now + 0.14);
        osc.connect(gain);
        gain.connect(ctx.destination);
        osc.start(now);
        osc.stop(now + 0.15);
      } else {
        osc.frequency.setValueAtTime(660, now);
        gain.gain.setValueAtTime(0.001, now);
        gain.gain.linearRampToValueAtTime(0.08, now + 0.01);
        gain.gain.exponentialRampToValueAtTime(0.001, now + 0.08);
        osc.connect(gain);
        gain.connect(ctx.destination);
        osc.start(now);
        osc.stop(now + 0.09);
      }
    } catch {
      // Ignore audio errors on restricted environments
    }
  }, [soundEnabled]);

  useEffect(() => {
    try {
      localStorage.setItem('purchases_sound_enabled', String(soundEnabled));
    } catch {
      // ignore storage errors
    }
  }, [soundEnabled]);

  useEffect(() => {
    if (!isMaximized) return;
    const prevOverflow = document.body.style.overflow;
    document.body.style.overflow = 'hidden';
    const handleEsc = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setIsMaximized(false);
    };
    window.addEventListener('keydown', handleEsc);
    return () => {
      document.body.style.overflow = prevOverflow;
      window.removeEventListener('keydown', handleEsc);
    };
  }, [isMaximized]);

  // Form fields
  const [supplier, setSupplier] = useState("");
  const [supplierPhone, setSupplierPhone] = useState("");
  const [linkedCustomerName, setLinkedCustomerName] = useState("");
  const [linkedCustomerPhone, setLinkedCustomerPhone] = useState("");
  const [selectedItems, setSelectedItems] = useState<any[]>([]);
  const [taxRate, setTaxRate] = useState<string>("0");
  const [discount, setDiscount] = useState<string>("0");
  const [paidAmount, setPaidAmount] = useState<string>("0");
  const [status, setStatus] = useState<'received' | 'returned'>('received');

  const taxVal = parseFloat(taxRate) || 0;
  const discountVal = parseFloat(discount) || 0;
  const paidVal = parseFloat(paidAmount) || 0;

  useEffect(() => {
    const q = query(collection(db, "purchases"), orderBy("createdAt", "desc"));
    const unsubscribe = onSnapshot(q, (snapshot) => {
      setPurchases(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    }, (error) => {
      handleFirestoreError(error, OperationType.LIST, "purchases");
    });

    const qProd = query(collection(db, "products"), orderBy("name", "asc"));
    const unsubProd = onSnapshot(qProd, (snapshot) => {
      setProducts(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });

    const unsubSupp = onSnapshot(collection(db, "suppliers"), (snapshot) => {
      setSuppliers(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    }, (error) => handleFirestoreError(error, OperationType.GET, "suppliers"));

    const unsubCust = onSnapshot(collection(db, "customers"), (snapshot) => {
      setCustomers(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });

    const unsubCats = onSnapshot(collection(db, "categories"), (snapshot) => {
      setCategories(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });
    
    const unsubSafes = onSnapshot(collection(db, "safes"), (snapshot) => {
      setSafes(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });

    return () => { unsubscribe(); unsubProd(); unsubSupp(); unsubCust(); unsubCats(); unsubSafes(); };
  }, []);

  const calculateSubtotal = () => selectedItems.reduce((sum, item) => sum + (item.price * item.quantity), 0);
  const calculateTotal = () => {
    const sub = calculateSubtotal();
    const withTax = sub + (sub * (taxVal / 100));
    return withTax - discountVal;
  };

  const [productQtyInputs, setProductQtyInputs] = useState<Record<string, string>>({});
  const [cartQtyDrafts, setCartQtyDrafts] = useState<Record<string, string>>({});

  const handleAddItem = (productId: string, qtyToAdd: number = 1) => {
    const prod = products.find(p => p.id === productId);
    if (!prod) return;
    const validQty = Math.max(0.01, Number(qtyToAdd) || 1);
    playItemSound('add');
    setSelectedItems(prev => {
      const existing = prev.find(item => item.productId === productId);
      if (existing) {
        return prev.map(item =>
          item.productId === productId ? { ...item, quantity: Number((Number(item.quantity || 0) + validQty).toFixed(4)) } : item
        );
      }
      return [...prev, { productId, name: prod.name, price: prod.purchasePrice || 0, quantity: validQty }];
    });
    setCartQtyDrafts(prev => {
      if (!(productId in prev)) return prev;
      const next = { ...prev };
      delete next[productId];
      return next;
    });
    setProductQtyInputs(prev => {
      if (!(productId in prev)) return prev;
      const next = { ...prev };
      delete next[productId];
      return next;
    });
  };

  const handleUpdateItemQty = (productId: string, newQty: number) => {
    const validQty = Math.max(0.01, Number(newQty) || 1);
    setSelectedItems(prev => prev.map(i => i.productId === productId ? { ...i, quantity: validQty } : i));
    setCartQtyDrafts(prev => {
      if (!(productId in prev)) return prev;
      const next = { ...prev };
      delete next[productId];
      return next;
    });
  };

  const handleRemoveItem = (productId: string) => {
    setSelectedItems(selectedItems.filter(item => item.productId !== productId));
    setCartQtyDrafts(prev => {
      if (!(productId in prev)) return prev;
      const next = { ...prev };
      delete next[productId];
      return next;
    });
  };

  const handleEditPurchase = (purchase: any) => {
    const clonedItems = (purchase.items || []).map((i: any) => ({ ...i }));
    const matchedSupp = suppliers.find(s => s.name?.trim().toLowerCase() === (purchase.supplierName || "").trim().toLowerCase());
    setEditingId(purchase.id);
    setOriginalEditingItems(clonedItems);
    setSupplier(purchase.supplierName || "");
    setSupplierPhone(purchase.supplierPhone || matchedSupp?.phone || "");
    setLinkedCustomerName(purchase.customerName || "");
    setLinkedCustomerPhone(purchase.customerPhone || "");
    setSelectedItems(clonedItems);
    setTaxRate((purchase.taxRate ?? 0).toString());
    setDiscount((purchase.discount ?? 0).toString());
    setPaidAmount((purchase.paidAmount ?? 0).toString());
    setSelectedSafeId(purchase.safeId || "");
    setStatus(purchase.status === 'returned' ? 'returned' : 'received');
    setShowForm(true);
    setPurchaseFeedback({
      type: 'success',
      message: lang === 'ar' ? `جاري تعديل فاتورة المشتريات ${purchase.orderNo || ""}` : `Editing purchase invoice ${purchase.orderNo || ""}`
    });
  };

  const resetForm = () => {
    setEditingId(null);
    setOriginalEditingItems([]);
    setSupplier("");
    setSupplierPhone("");
    setLinkedCustomerName("");
    setLinkedCustomerPhone("");
    setSelectedItems([]);
    setProductQtyInputs({});
    setCartQtyDrafts({});
    setTaxRate("0");
    setDiscount("0");
    setPaidAmount("0");
    setStatus('received');
    setShowForm(false);
  };

  const handleQuickAddCustomerInPurchase = async () => {
    const trimmedName = linkedCustomerName.trim();
    const trimmedPhone = linkedCustomerPhone.trim().slice(0, 30);
    if (!trimmedName) {
      setPurchaseFeedback({
        type: 'error',
        message: lang === 'ar' ? "برجاء إدخال اسم العميل أولاً" : "Please enter customer name first"
      });
      return;
    }
    setSavingQuickCustomer(true);
    setPurchaseFeedback(null);
    try {
      const existing = customers.find(c => c.name?.trim().toLowerCase() === trimmedName.toLowerCase());
      if (existing) {
        if (trimmedPhone && existing.phone !== trimmedPhone) {
          await updateDoc(doc(db, "customers", existing.id), {
            phone: trimmedPhone,
            updatedAt: serverTimestamp(),
          });
          setPurchaseFeedback({
            type: 'success',
            message: lang === 'ar' ? `تم تحديث رقم هاتف العميل "${trimmedName}" في قسم العملاء` : `Updated customer "${trimmedName}" in Customers`
          });
        } else {
          setPurchaseFeedback({
            type: 'success',
            message: lang === 'ar' ? `العميل "${trimmedName}" موجود بالفعل في قسم العملاء` : `Customer "${trimmedName}" already exists in Customers`
          });
        }
      } else {
        await addDoc(collection(db, "customers"), {
          name: trimmedName.slice(0, 100),
          phone: trimmedPhone,
          createdAt: serverTimestamp(),
        });
        setPurchaseFeedback({
          type: 'success',
          message: lang === 'ar' ? `تمت إضافة العميل "${trimmedName}" إلى قسم العملاء بنجاح` : `Customer "${trimmedName}" added to Customers`
        });
      }
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, "customers");
    } finally {
      setSavingQuickCustomer(false);
    }
  };

  const handleDeletePurchase = async (id: string) => {
    if (!window.confirm(lang === 'ar' ? 'هل أنت متأكد من حذف هذه الفاتورة؟' : 'Are you sure you want to delete this invoice?')) return;
    try {
      await deleteDoc(doc(db, "purchases", id));
      setPurchaseFeedback({
        type: 'success',
        message: lang === 'ar' ? "تم حذف فاتورة المشتريات بنجاح" : "Purchase invoice deleted successfully"
      });
    } catch (err: any) {
      handleFirestoreError(err, OperationType.DELETE, "purchases/" + id);
    }
  };

  const handleSavePurchase = async () => {
    if (!supplier.trim() || selectedItems.length === 0) {
      setPurchaseFeedback({
        type: 'error',
        message: lang === 'ar' ? "برجاء إدخال اسم المورد واختيار أصناف" : "Please enter supplier name and select items"
      });
      return;
    }
    
    const total = calculateTotal();
    const remaining = total - paidVal;
    const trimmedSupplierPhone = supplierPhone.trim().slice(0, 30);
    const trimmedCustName = linkedCustomerName.trim().slice(0, 100);
    const trimmedCustPhone = linkedCustomerPhone.trim().slice(0, 30);
    
    try {
      // AUTO-ADD OR UPDATE SUPPLIER
      const existingSupplier = suppliers.find(s => s.name?.trim().toLowerCase() === supplier.trim().toLowerCase());
      if (!existingSupplier) {
        await addDoc(collection(db, "suppliers"), {
          name: supplier.trim().slice(0, 100),
          phone: trimmedSupplierPhone,
          createdAt: serverTimestamp()
        });
      } else if (trimmedSupplierPhone && !existingSupplier.phone) {
        await updateDoc(doc(db, "suppliers", existingSupplier.id), {
          phone: trimmedSupplierPhone
        });
      }

      // AUTO-ADD OR UPDATE LINKED CUSTOMER TO CUSTOMERS SECTION IF PROVIDED
      if (trimmedCustName) {
        const existingCustomer = customers.find(c => c.name?.trim().toLowerCase() === trimmedCustName.toLowerCase());
        if (!existingCustomer) {
          await addDoc(collection(db, "customers"), {
            name: trimmedCustName,
            phone: trimmedCustPhone,
            createdAt: serverTimestamp()
          });
        } else if (trimmedCustPhone && !existingCustomer.phone) {
          await updateDoc(doc(db, "customers", existingCustomer.id), {
            phone: trimmedCustPhone,
            updatedAt: serverTimestamp()
          });
        }
      }

      const existingPurchaseSnap = editingId ? await getDoc(doc(db, "purchases", editingId)) : null;
      const orderNo = editingId
        ? (existingPurchaseSnap?.data()?.orderNo || `PUR-${Date.now().toString().slice(-6)}`)
        : `PUR-${Date.now().toString().slice(-6)}`;

      const purchaseData = {
        orderNo,
        supplierName: supplier.trim(),
        supplierPhone: trimmedSupplierPhone,
        customerName: trimmedCustName,
        customerPhone: trimmedCustPhone,
        items: selectedItems,
        subtotal: calculateSubtotal() || 0,
        taxRate: taxVal || 0,
        discount: discountVal || 0,
        total: total || 0,
        amount: total || 0, // For compatibility with summary
        paidAmount: paidVal || 0,
        remainingAmount: remaining || 0,
        status: status || 'received',
        safeId: selectedSafeId,
        updatedAt: serverTimestamp(),
        createdBy: auth.currentUser?.uid || ''
      };

      if (editingId) {
        await updateDoc(doc(db, "purchases", editingId), purchaseData);
        // Reconcile stock deltas on edit
        const origMap = new Map<string, number>();
        for (const it of originalEditingItems) {
          if (it.productId) origMap.set(it.productId, (origMap.get(it.productId) || 0) + Number(it.quantity || 0));
        }
        const newMap = new Map<string, number>();
        for (const it of selectedItems) {
          if (it.productId) newMap.set(it.productId, (newMap.get(it.productId) || 0) + Number(it.quantity || 0));
        }
        const allIds = new Set<string>([...origMap.keys(), ...newMap.keys()]);
        for (const prodId of allIds) {
          const delta = (newMap.get(prodId) || 0) - (origMap.get(prodId) || 0);
          if (delta !== 0) {
            const prodRef = doc(db, "products", prodId);
            const snap = await getDoc(prodRef);
            if (snap.exists()) {
              await updateDoc(prodRef, { quantity: increment(delta) });
            }
          }
        }
      } else {
        await addDoc(collection(db, "purchases"), { 
          ...purchaseData,
          createdAt: serverTimestamp() 
        });

        // INCREASE STOCK
        for (const item of selectedItems) {
          const prodRef = doc(db, "products", item.productId);
          const prodDoc = products.find(p => p.id === item.productId);
          if (prodDoc) {
            await updateDoc(prodRef, {
              quantity: increment(item.quantity)
            });
          }
        }
      }
      resetForm();
      setPurchaseFeedback({
        type: 'success',
        message: editingId
          ? (lang === 'ar' ? `تم تحديث فاتورة المشتريات ${orderNo} بنجاح` : `Purchase invoice ${orderNo} updated successfully`)
          : (lang === 'ar' ? `تم حفظ فاتورة المشتريات ${orderNo} بنجاح` : `Purchase invoice ${orderNo} saved successfully`)
      });
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, "purchases");
    }
  };

  const handleReturnAction = async (purchase: any) => {
    if (purchase.status === 'returned') {
      alert(lang === 'ar' ? "هذه الفاتورة مرتجعة بالفعل" : "This invoice is already returned");
      return;
    }
    if (!window.confirm(lang === 'ar' ? 'هل تريد تسجيل مرتجع لهذه الفاتورة؟ سيتم خصم الكميات من المخزن.' : 'Return items? Stock will be decreased.')) return;
    
    try {
      const batch = writeBatch(db);
      
      // Update purchase status
      batch.update(doc(db, "purchases", purchase.id), { 
        status: 'returned', 
        updatedAt: serverTimestamp() 
      });
      
      // DECREASE STOCK ON RETURN (Items going back to supplier)
      if (purchase.items && Array.isArray(purchase.items)) {
        for (const item of purchase.items) {
          if (item.productId) {
            batch.update(doc(db, "products", item.productId), {
              quantity: increment(-(item.quantity || 0))
            });
          }
        }
      }

      // Add return record
      const returnRef = doc(collection(db, "returns"));
      batch.set(returnRef, {
        purchaseId: purchase.id,
        orderNo: purchase.orderNo,
        amount: purchase.total || purchase.amount || 0,
        type: 'purchase',
        createdAt: serverTimestamp(),
        supplierName: purchase.supplierName
      });

      await batch.commit();
      alert(lang === 'ar' ? "تم تسجيل المرتجع بنجاح" : "Return processed successfully");
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, "purchases/return");
    }
  };

  return (
    <Card className={isMaximized
      ? "fixed inset-0 z-[90] w-screen h-[100dvh] rounded-none border-0 bg-slate-50 overflow-y-auto p-3 sm:p-5 m-0 shadow-none"
      : "p-4 border-2 border-slate-100"
    }>
      <div className="flex flex-wrap justify-between items-center gap-2 mb-4">
        <h3 className="font-bold text-lg flex items-center gap-2 text-amber-700">
          <ShoppingCart size={20}/> {t.purchases}
        </h3>
        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() => setSoundEnabled(prev => !prev)}
            title={soundEnabled
              ? (lang === 'ar' ? 'كتم صوت اختيار الصنف' : 'Mute item selection sound')
              : (lang === 'ar' ? 'تشغيل صوت اختيار الصنف' : 'Enable item selection sound')}
            className={`px-3 py-2.5 rounded-xl text-xs font-black flex items-center gap-1.5 border transition-all whitespace-nowrap active:scale-95 ${
              soundEnabled
                ? 'bg-emerald-50 text-emerald-700 border-emerald-200 hover:bg-emerald-100'
                : 'bg-slate-100 text-slate-500 border-slate-200 hover:bg-slate-200'
            }`}
          >
            {soundEnabled ? <Volume2 size={16}/> : <VolumeX size={16}/>}
            <span className="hidden sm:inline">
              {soundEnabled
                ? (lang === 'ar' ? 'الصوت مفعّل' : 'Sound On')
                : (lang === 'ar' ? 'الصوت مكتوم' : 'Muted')}
            </span>
          </button>
          <button
            type="button"
            onClick={() => setIsMaximized(prev => !prev)}
            title={isMaximized
              ? (lang === 'ar' ? 'تصغير شاشة المشتريات (Esc)' : 'Restore Purchases View (Esc)')
              : (lang === 'ar' ? 'تكبير شاشة المشتريات' : 'Maximize Purchases View')}
            className={`px-3 py-2.5 rounded-xl text-xs font-black flex items-center gap-1.5 border transition-all whitespace-nowrap active:scale-95 ${
              isMaximized
                ? 'bg-slate-900 text-white border-slate-900 hover:bg-slate-800'
                : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-100'
            }`}
          >
            {isMaximized ? <Minimize2 size={16}/> : <Maximize2 size={16}/>}
            <span>
              {isMaximized
                ? (lang === 'ar' ? 'تصغير الشاشة' : 'Restore')
                : (lang === 'ar' ? 'تكبير الشاشة' : 'Maximize')}
            </span>
          </button>
          <button 
            onClick={() => {
              if (showForm) resetForm();
              else setShowForm(true);
            }}
            className="bg-amber-600 text-white px-4 py-2.5 rounded-xl text-sm font-black flex items-center gap-2 hover:bg-amber-700 transition-all shadow-md active:scale-95 whitespace-nowrap"
          >
            {showForm ? (lang === 'ar' ? 'إغلاق' : 'Close') : (
              <> <ShoppingCart size={16}/> {t.newOrder} </>
            )}
          </button>
        </div>
      </div>

      {purchaseFeedback && (
        <div className={`mb-4 p-3.5 rounded-xl text-xs font-bold flex items-center justify-between gap-2 ${purchaseFeedback.type === 'success' ? 'bg-emerald-50 text-emerald-700 border border-emerald-200' : 'bg-rose-50 text-rose-700 border border-rose-200'}`}>
          <div className="flex items-center gap-2">
            {purchaseFeedback.type === 'success' ? <CheckCircle2 size={16}/> : <AlertTriangle size={16}/>}
            <span>{purchaseFeedback.message}</span>
          </div>
          <button type="button" onClick={() => setPurchaseFeedback(null)} className="opacity-60 hover:opacity-100">
            <X size={14}/>
          </button>
        </div>
      )}

      {showForm && (
        <Card className={`mb-4 bg-white border border-amber-200 shadow-sm animate-in fade-in slide-in-from-top-4 duration-300 ${isMaximized ? 'p-2.5 sm:p-3' : 'p-2.5 sm:p-4'}`}>
          {/* TOP HORIZONTAL SPLIT: CATEGORIES + PRODUCTS (RIGHT in RTL) | ENLARGED ITEMS CART (LEFT in RTL) */}
          <div className="flex flex-col lg:flex-row gap-2.5 items-stretch mb-3">
            {/* COMPACT CATEGORIES + PRODUCTS PANEL (Start side = Right in Arabic RTL) */}
            <div className="flex-1 min-w-0 flex flex-col md:flex-row rounded-xl border border-slate-200 bg-white overflow-hidden">
              {/* COMPACT CATEGORIES RAIL */}
              <div className="w-full md:w-24 lg:w-[104px] bg-slate-50 border-b md:border-b-0 md:border-e border-slate-200 flex md:flex-col overflow-x-auto md:overflow-y-auto scrollbar-hide p-1.5 gap-1 shrink-0 md:max-h-[430px]">
                <button 
                  type="button"
                  onClick={() => setSelectedCategory("all")}
                  className={`px-2 py-1.5 rounded-lg text-center transition-all shrink-0 whitespace-nowrap ${selectedCategory === 'all' ? 'bg-amber-600 text-white shadow-sm' : 'bg-white text-slate-600 border border-slate-200 hover:bg-slate-100'}`}
                >
                  <div className="text-[10px] font-black">{lang === 'ar' ? 'الكل' : 'All'}</div>
                </button>
                {categories.map(cat => (
                  <button 
                    type="button"
                    key={cat.id}
                    onClick={() => setSelectedCategory(cat.name)}
                    className={`px-2 py-1.5 rounded-lg text-center transition-all shrink-0 whitespace-nowrap ${selectedCategory === cat.name ? 'bg-amber-600 text-white shadow-sm' : 'bg-white text-slate-600 border border-slate-200 hover:bg-slate-100'}`}
                  >
                    <div className="text-[10px] font-black truncate max-w-[84px]">{cat.name}</div>
                  </button>
                ))}
              </div>

              {/* COMPACT PRODUCTS SEARCH & LIST */}
              <div className="flex-1 min-w-0 p-2 flex flex-col gap-1.5 bg-slate-50/50">
                <div className="relative">
                  <Search size={13} className="absolute top-1/2 -translate-y-1/2 start-2.5 text-slate-400 pointer-events-none" />
                  <input 
                    value={productSearch}
                    onChange={(e) => setProductSearch(e.target.value)}
                    className="w-full ps-8 pe-2.5 py-1.5 border border-slate-200 rounded-lg text-xs bg-white focus:ring-2 focus:ring-amber-200 focus:border-amber-500 outline-none"
                    placeholder={lang === 'ar' ? "ابحث باسم الصنف أو الباركود..." : "Search by name or barcode..."}
                  />
                </div>
                <div className={`bg-white rounded-lg border border-slate-200 overflow-x-auto overflow-y-auto ${isMaximized ? 'max-h-[400px] lg:max-h-[calc(100dvh-250px)]' : 'max-h-[340px]'}`}>
                  <table className="w-full text-xs text-start">
                    <thead className="bg-slate-50 text-slate-500 font-bold text-[10px] sticky top-0 z-10 border-b border-slate-200">
                      <tr>
                        <th className="px-2 py-1.5 text-start">{lang === 'ar' ? 'الصنف' : 'Product'}</th>
                        <th className="px-1.5 py-1.5 text-center whitespace-nowrap">{lang === 'ar' ? 'المخزون' : 'Stock'}</th>
                        <th className="px-1.5 py-1.5 text-end whitespace-nowrap">{lang === 'ar' ? 'السعر' : 'Price'}</th>
                        <th className="px-1.5 py-1.5 text-center whitespace-nowrap w-28">{lang === 'ar' ? 'الكمية / إضافة' : 'Qty / Add'}</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {products
                        .filter(p => {
                          const matchCat = selectedCategory === 'all' || p.categoryName === selectedCategory || p.category === selectedCategory;
                          const q = productSearch.trim().toLowerCase();
                          const matchQ = !q || String(p.name || '').toLowerCase().includes(q) || String(p.barcode || '').toLowerCase().includes(q);
                          return matchCat && matchQ;
                        })
                        .map(p => {
                          const inCart = selectedItems.find(it => it.productId === p.id);
                          const draftQtyStr = productQtyInputs[p.id] ?? '';
                          const parsedQty = parseFloat(draftQtyStr);
                          const qtyToSubmit = !isNaN(parsedQty) && parsedQty > 0 ? parsedQty : 1;
                          return (
                            <tr
                              key={p.id}
                              onClick={() => handleAddItem(p.id, qtyToSubmit)}
                              className={`cursor-pointer transition-colors ${inCart ? 'bg-amber-50/70 hover:bg-amber-100/70' : 'hover:bg-slate-50'}`}
                            >
                              <td className="px-2 py-1.5 font-black text-slate-800">
                                <div className="flex items-center gap-1.5">
                                  <span className="truncate">{p.name}</span>
                                  {inCart && (
                                    <span className="px-1 py-0.5 rounded bg-amber-600 text-white text-[9px] font-black tabular-nums shrink-0 leading-none">
                                      ×{inCart.quantity}
                                    </span>
                                  )}
                                </div>
                              </td>
                              <td className="px-1.5 py-1.5 text-center font-mono text-[11px] text-slate-500 tabular-nums">
                                {p.quantity ?? 0}
                              </td>
                              <td className="px-1.5 py-1.5 text-end font-bold text-amber-700 font-mono whitespace-nowrap tabular-nums text-[11px]">
                                {Number(p.purchasePrice || 0).toLocaleString()}
                              </td>
                              <td className="px-1.5 py-1 text-end" onClick={(e) => e.stopPropagation()}>
                                <div className="flex items-center justify-end gap-1">
                                  <input
                                    type="number"
                                    min="0.01"
                                    step="any"
                                    inputMode="decimal"
                                    value={draftQtyStr}
                                    onChange={(e) => {
                                      const val = e.target.value;
                                      setProductQtyInputs(prev => ({ ...prev, [p.id]: val }));
                                    }}
                                    onFocus={(e) => e.target.select()}
                                    onKeyDown={(e) => {
                                      if (e.key === 'Enter') {
                                        e.preventDefault();
                                        handleAddItem(p.id, qtyToSubmit);
                                      }
                                    }}
                                    placeholder="1"
                                    aria-label={lang === 'ar' ? `كمية ${p.name}` : `Quantity for ${p.name}`}
                                    className="w-12 px-1 py-0.5 text-center font-mono text-[11px] font-black bg-white border border-slate-300 rounded outline-none focus:border-amber-500 focus:ring-1 focus:ring-amber-200 tabular-nums"
                                  />
                                  <button
                                    type="button"
                                    onClick={() => handleAddItem(p.id, qtyToSubmit)}
                                    className="bg-amber-600 hover:bg-amber-700 text-white px-2 py-1 rounded-md text-[10px] font-black whitespace-nowrap active:scale-95 transition-all"
                                  >
                                    + {lang === 'ar' ? 'إضافة' : 'Add'}
                                  </button>
                                </div>
                              </td>
                            </tr>
                          );
                        })}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>

            {/* ENLARGED TOP-LEFT ITEMS CART (End side = Left / الشمال in Arabic RTL) */}
            <div className="order-first lg:order-none w-full lg:w-[440px] xl:w-[500px] 2xl:w-[540px] shrink-0 flex flex-col rounded-2xl border-2 border-amber-200 bg-white overflow-hidden">
              <div className="bg-amber-50/90 border-b border-amber-200 px-3.5 py-2.5 flex items-center justify-between gap-2">
                <div className="flex items-center gap-2 min-w-0">
                  <ShoppingCart size={17} className="text-amber-700 shrink-0" />
                  <h4 className="font-black text-sm text-amber-900 whitespace-nowrap">
                    {lang === 'ar' ? 'سلة الأصناف' : 'Items Cart'}
                  </h4>
                  <span className="px-2 py-0.5 rounded-lg bg-amber-600 text-white text-xs font-black tabular-nums">
                    {selectedItems.reduce((sum, it) => sum + (Number(it.quantity) || 0), 0)}
                  </span>
                </div>
                {selectedItems.length > 0 && (
                  <button
                    type="button"
                    onClick={() => setSelectedItems([])}
                    className="px-2.5 py-1 rounded-lg bg-rose-50 hover:bg-rose-100 text-rose-600 border border-rose-200 text-[11px] font-black whitespace-nowrap transition-colors"
                  >
                    {lang === 'ar' ? 'تفريغ' : 'Clear'}
                  </button>
                )}
              </div>

              {/* CART ITEMS LIST */}
              <div className={`flex-1 overflow-y-auto p-2.5 space-y-2 bg-slate-50/40 ${isMaximized ? 'max-h-[300px] lg:max-h-[calc(100dvh-370px)]' : 'max-h-[280px] lg:max-h-[340px]'}`}>
                {selectedItems.length === 0 ? (
                  <div className="h-full min-h-[140px] flex flex-col items-center justify-center text-center p-4 text-slate-400">
                    <ShoppingCart size={28} className="opacity-30 mb-1.5" />
                    <p className="text-xs font-bold">
                      {lang === 'ar' ? 'اضغط على أي صنف لإضافته إلى السلة' : 'Click any item to add it to the cart'}
                    </p>
                  </div>
                ) : (
                  selectedItems.map((item) => (
                    <div key={item.productId} className="flex items-center justify-between gap-2.5 bg-white px-3 py-2.5 rounded-xl border border-slate-200">
                      <div className="min-w-0 flex-1">
                        <p className="font-black text-[13px] text-slate-800 truncate">{item.name}</p>
                        <div className="flex items-center gap-1.5 mt-1">
                          <input 
                            type="number"
                            value={item.price}
                            onChange={(e) => {
                              const price = parseFloat(e.target.value) || 0;
                              setSelectedItems(prev => prev.map(i => i.productId === item.productId ? { ...i, price } : i));
                            }}
                            className="text-xs font-mono font-bold text-amber-700 bg-amber-50/70 border border-amber-200/80 rounded-md px-2 py-1 outline-none focus:border-amber-500 w-20 tabular-nums"
                          />
                          <span className="text-[11px] text-slate-400 font-bold whitespace-nowrap">× {item.quantity} =</span>
                          <span className="text-xs font-mono font-black text-slate-900 tabular-nums whitespace-nowrap">
                            {(item.price * item.quantity).toLocaleString()} {curr}
                          </span>
                        </div>
                      </div>
                      <div className="flex items-center gap-1.5 shrink-0">
                        <div className="flex items-center gap-1 bg-slate-100 rounded-lg p-1 border border-slate-200">
                          <button
                            type="button"
                            onClick={() => {
                              playItemSound('step');
                              handleUpdateItemQty(item.productId, Math.max(1, Number(item.quantity || 1) - 1));
                            }}
                            className="w-7 h-7 flex items-center justify-center bg-white rounded-md font-black text-slate-700 hover:bg-slate-50 text-sm"
                          >-</button>
                          <input
                            type="number"
                            min="0.01"
                            step="any"
                            inputMode="decimal"
                            value={item.productId in cartQtyDrafts ? cartQtyDrafts[item.productId] : String(item.quantity)}
                            onChange={(e) => {
                              const raw = e.target.value;
                              setCartQtyDrafts(prev => ({ ...prev, [item.productId]: raw }));
                              const parsed = parseFloat(raw);
                              if (!isNaN(parsed) && parsed > 0) {
                                setSelectedItems(prev => prev.map(i => i.productId === item.productId ? { ...i, quantity: parsed } : i));
                              }
                            }}
                            onFocus={(e) => e.target.select()}
                            onBlur={() => {
                              const raw = cartQtyDrafts[item.productId];
                              if (raw === undefined) return;
                              const parsed = parseFloat(raw);
                              if (!isNaN(parsed) && parsed > 0) {
                                handleUpdateItemQty(item.productId, parsed);
                              } else {
                                setCartQtyDrafts(prev => {
                                  const next = { ...prev };
                                  delete next[item.productId];
                                  return next;
                                });
                              }
                            }}
                            aria-label={lang === 'ar' ? `تعديل كمية ${item.name}` : `Edit quantity for ${item.name}`}
                            className="w-14 px-1.5 py-1 text-center font-black text-sm bg-white border border-amber-300 rounded-md outline-none focus:border-amber-500 font-mono tabular-nums"
                          />
                          <button
                            type="button"
                            onClick={() => {
                              playItemSound('step');
                              handleUpdateItemQty(item.productId, Number(item.quantity || 0) + 1);
                            }}
                            className="w-7 h-7 flex items-center justify-center bg-white rounded-md font-black text-slate-700 hover:bg-slate-50 text-sm"
                          >+</button>
                        </div>
                        <button
                          type="button"
                          onClick={() => handleRemoveItem(item.productId)}
                          className="p-1.5 text-rose-400 hover:text-rose-600 hover:bg-rose-50 rounded-lg transition-colors"
                          title={lang === 'ar' ? 'حذف' : 'Remove'}
                        >
                          <Trash2 size={16}/>
                        </button>
                      </div>
                    </div>
                  ))
                )}
              </div>

              {/* CART TOTAL & QUICK ACTIONS */}
              <div className="border-t border-amber-200 bg-amber-50/70 p-3 space-y-2">
                <div className="flex items-center justify-between gap-2">
                  <div>
                    <p className="text-[11px] font-bold text-amber-700">{lang === 'ar' ? 'إجمالي الفاتورة' : 'Invoice Total'}</p>
                    <p className="text-2xl font-black text-amber-900 font-mono tabular-nums leading-tight">
                      {calculateTotal().toLocaleString()} <span className="text-xs font-bold">{curr}</span>
                    </p>
                  </div>
                  <div className="text-end">
                    <p className="text-[11px] font-bold text-slate-500">{lang === 'ar' ? 'المتبقي للمورد' : 'Remaining'}</p>
                    <p className={`text-sm font-black font-mono tabular-nums ${(calculateTotal() - paidVal) > 0 ? 'text-rose-600' : 'text-emerald-700'}`}>
                      {(calculateTotal() - paidVal).toLocaleString()} {curr}
                    </p>
                  </div>
                </div>
                <div className="flex gap-2">
                  <button 
                    type="button"
                    onClick={resetForm}
                    className="px-4 py-2.5 bg-white border border-slate-200 text-slate-700 rounded-xl font-black text-xs hover:bg-slate-100 transition-all whitespace-nowrap"
                  >
                    {lang === 'ar' ? 'إلغاء' : 'Cancel'}
                  </button>
                  <button 
                    type="button"
                    onClick={handleSavePurchase}
                    className="flex-1 px-4 py-2.5 bg-amber-600 text-white rounded-xl font-black text-xs hover:bg-amber-700 transition-all active:scale-[0.98] whitespace-nowrap shadow-sm"
                  >
                    {editingId ? (lang === 'ar' ? 'حفظ تعديلات الفاتورة' : 'Save Changes') : t.addPurchase}
                  </button>
                </div>
              </div>
            </div>
          </div>

          {/* COMPACT SUPPLIER & PAYMENT INPUTS STRIP */}
          <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2 p-2 rounded-xl bg-slate-50 border border-slate-200">
            <div className="space-y-0.5">
              <label className="text-[10px] font-black text-slate-500 block">{t.supplier}</label>
              <input 
                value={supplier} 
                onChange={e => {
                  const val = e.target.value;
                  setSupplier(val);
                  const matched = suppliers.find(s => s.name?.trim().toLowerCase() === val.trim().toLowerCase());
                  if (matched?.phone) setSupplierPhone(matched.phone);
                }}
                list="suppliers-list"
                className="w-full px-2 py-1.5 border border-slate-200 rounded-lg text-xs bg-white focus:ring-1 focus:ring-amber-300 focus:border-amber-500 outline-none" 
                placeholder={lang === 'ar' ? "اسم المورد" : "Supplier Name"}
              />
              <datalist id="suppliers-list">
                {suppliers.map(s => (
                  <option key={s.id} value={s.name} />
                ))}
              </datalist>
            </div>
            <div className="space-y-0.5">
              <label className="text-[10px] font-black text-slate-500 block">{lang === 'ar' ? 'هاتف المورد' : 'Supplier Phone'}</label>
              <input 
                type="tel"
                dir="ltr"
                value={supplierPhone}
                onChange={e => setSupplierPhone(e.target.value)}
                className="w-full px-2 py-1.5 border border-slate-200 rounded-lg text-xs bg-white focus:ring-1 focus:ring-amber-300 focus:border-amber-500 outline-none"
                placeholder={lang === 'ar' ? "رقم الهاتف" : "Phone"}
              />
            </div>
            <div className="space-y-0.5">
              <label className="text-[10px] font-black text-slate-500 block">{lang === 'ar' ? 'الخزنة' : 'Safe'}</label>
              <select
                value={selectedSafeId}
                onChange={(e) => setSelectedSafeId(e.target.value)}
                className="w-full px-2 py-1.5 border border-slate-200 rounded-lg text-xs bg-white outline-none focus:border-amber-500 font-bold"
              >
                <option value="">{lang === 'ar' ? 'اختر خزنة' : 'Select Safe'}</option>
                {safes.map(s => <option key={s.id} value={s.name}>{s.name}</option>)}
              </select>
            </div>
            <div className="space-y-0.5">
              <label className="text-[10px] font-black text-slate-500 block">{lang === 'ar' ? 'الضريبة %' : 'Tax %'}</label>
              <input 
                type="number"
                value={taxRate}
                onChange={(e) => setTaxRate(e.target.value)}
                className="w-full px-2 py-1.5 border border-slate-200 rounded-lg text-xs bg-white outline-none focus:border-amber-500 font-mono tabular-nums"
              />
            </div>
            <div className="space-y-0.5">
              <label className="text-[10px] font-black text-slate-500 block">{lang === 'ar' ? 'خصم' : 'Discount'}</label>
              <input 
                type="number"
                value={discount}
                onChange={(e) => setDiscount(e.target.value)}
                className="w-full px-2 py-1.5 border border-slate-200 rounded-lg text-xs bg-white outline-none focus:border-amber-500 font-mono tabular-nums"
              />
            </div>
            <div className="space-y-0.5">
              <label className="text-[10px] font-black text-amber-700 block">{lang === 'ar' ? 'المدفوع' : 'Paid'}</label>
              <input 
                type="number"
                value={paidAmount}
                onChange={(e) => setPaidAmount(e.target.value)}
                className="w-full px-2 py-1.5 border border-amber-300 rounded-lg text-xs font-black bg-amber-50 focus:bg-white outline-none focus:border-amber-500 font-mono tabular-nums"
                placeholder="0.00"
              />
            </div>
          </div>
        </Card>
      )}

      <ErpExcelSheet<any>
        lang={lang}
        titleAr="سجل فواتير المشتريات (صفحة إكسل)"
        titleEn="Purchase Invoices Workbook (Excel)"
        subtitleAr="ابحث برقم الفاتورة، المورد، الهاتف، العميل المرتبط، الصنف، أو التاريخ مع تصدير وطباعة إكسل"
        subtitleEn="Search by order #, supplier, phone, customer, item name, or date with Excel export & print"
        fileNamePrefix="purchase_invoices"
        rows={(purchases as any[]).filter((p) => {
          const d = p.createdAt?.toDate ? p.createdAt.toDate() : null;
          if (purchaseStartDate) {
            const s = new Date(purchaseStartDate);
            s.setHours(0, 0, 0, 0);
            if (!d || d < s) return false;
          }
          if (purchaseEndDate) {
            const e = new Date(purchaseEndDate);
            e.setHours(23, 59, 59, 999);
            if (!d || d > e) return false;
          }
          return true;
        })}
        searchValue={purchaseSearch}
        onSearchChange={setPurchaseSearch}
        searchPlaceholderAr="ابحث برقم أمر الشراء، اسم المورد، الهاتف، العميل، أو اسم الصنف..."
        searchPlaceholderEn="Search by order #, supplier, phone, customer, or item name..."
        searchMatcher={(p, q) => {
          const itemHit = Array.isArray(p.items) && p.items.some((it: any) => String(it.name || '').toLowerCase().includes(q));
          return (
            String(p.orderNo || '').toLowerCase().includes(q) ||
            String(p.supplierName || '').toLowerCase().includes(q) ||
            String(p.supplierPhone || '').toLowerCase().includes(q) ||
            String(p.customerName || '').toLowerCase().includes(q) ||
            String(p.customerPhone || '').toLowerCase().includes(q) ||
            String(p.safeId || '').toLowerCase().includes(q) ||
            itemHit
          );
        }}
        filterPanel={
          <div className="flex flex-wrap items-end gap-2">
            <div className="space-y-0.5">
              <label className="text-[10px] font-black text-slate-500">{lang === 'ar' ? 'من تاريخ' : 'From Date'}</label>
              <input
                type="date"
                value={purchaseStartDate}
                onChange={(e) => setPurchaseStartDate(e.target.value)}
                className="px-2.5 py-1.5 bg-white border border-slate-200 rounded-lg text-xs font-bold outline-none focus:border-[#107c41]"
              />
            </div>
            <div className="space-y-0.5">
              <label className="text-[10px] font-black text-slate-500">{lang === 'ar' ? 'إلى تاريخ' : 'To Date'}</label>
              <input
                type="date"
                value={purchaseEndDate}
                onChange={(e) => setPurchaseEndDate(e.target.value)}
                className="px-2.5 py-1.5 bg-white border border-slate-200 rounded-lg text-xs font-bold outline-none focus:border-[#107c41]"
              />
            </div>
            {(purchaseStartDate || purchaseEndDate || purchaseSearch) && (
              <button
                type="button"
                onClick={() => {
                  setPurchaseStartDate("");
                  setPurchaseEndDate("");
                  setPurchaseSearch("");
                }}
                className="px-3 py-1.5 rounded-lg bg-rose-50 border border-rose-200 text-rose-600 text-xs font-black flex items-center gap-1"
              >
                <X size={13} />
                {lang === 'ar' ? 'مسح' : 'Clear'}
              </button>
            )}
          </div>
        }
        columns={[
          {
            id: 'orderNo',
            headerAr: 'رقم الفاتورة',
            headerEn: 'Order #',
            width: 'min-w-[115px]',
            exportValue: (p) => p.orderNo || p.id.slice(0, 6),
            render: (p) => (
              <span className="font-mono text-xs text-amber-700 font-black bg-amber-50 px-2 py-0.5 rounded">
                {p.orderNo || p.id.slice(0, 6)}
              </span>
            ),
          },
          {
            id: 'date',
            headerAr: 'التاريخ',
            headerEn: 'Date',
            width: 'min-w-[115px]',
            sortValue: (p) => p.createdAt?.toDate?.()?.getTime?.() || 0,
            exportValue: (p) => p.createdAt?.toDate ? p.createdAt.toDate().toLocaleDateString() : '---',
            render: (p) => (
              <span className="font-mono text-[11px] text-slate-500">
                {p.createdAt?.toDate ? p.createdAt.toDate().toLocaleDateString() : '...'}
              </span>
            ),
          },
          {
            id: 'supplierName',
            headerAr: 'المورد',
            headerEn: 'Supplier',
            width: 'min-w-[145px]',
            exportValue: (p) => p.supplierName || '',
            render: (p) => (
              <div>
                <div className="font-black text-slate-900">{p.supplierName || '---'}</div>
                {p.supplierPhone && <div className="text-[10px] font-mono text-slate-400" dir="ltr">{p.supplierPhone}</div>}
              </div>
            ),
          },
          {
            id: 'customerName',
            headerAr: 'العميل المرتبط',
            headerEn: 'Linked Customer',
            width: 'min-w-[130px]',
            exportValue: (p) => p.customerName ? `${p.customerName}${p.customerPhone ? ` (${p.customerPhone})` : ''}` : '',
            render: (p) => p.customerName ? (
              <span className="text-xs font-bold text-emerald-700">
                {p.customerName}{p.customerPhone ? ` (${p.customerPhone})` : ''}
              </span>
            ) : <span className="text-slate-300">---</span>,
          },
          {
            id: 'items',
            headerAr: 'الأصناف',
            headerEn: 'Items',
            width: 'min-w-[180px]',
            exportValue: (p) =>
              Array.isArray(p.items) ? p.items.map((it: any) => `${it.name} (${it.quantity})`).join('، ') : '',
            render: (p) => {
              const list = Array.isArray(p.items) ? p.items : [];
              return (
                <span className="text-[11px] text-slate-600 font-semibold line-clamp-2 max-w-[200px] block">
                  {list.map((it: any) => `${it.name} ×${it.quantity}`).join(' · ') || '---'}
                </span>
              );
            },
          },
          {
            id: 'total',
            headerAr: 'الإجمالي',
            headerEn: 'Total',
            align: 'center',
            sortValue: (p) => Number(p.total ?? p.amount ?? 0),
            exportValue: (p) => Number(p.total ?? p.amount ?? 0),
            render: (p) => (
              <span className={`font-mono font-black ${p.status === 'returned' ? 'text-slate-400 line-through' : 'text-amber-800'}`}>
                {Number(p.total ?? p.amount ?? 0).toLocaleString()} {curr}
              </span>
            ),
            footerSummary: (list) => (
              <span className="font-mono text-amber-800">
                {list.reduce((s, r) => s + (r.status === 'returned' ? 0 : Number(r.total ?? r.amount ?? 0)), 0).toLocaleString()} {curr}
              </span>
            ),
          },
          {
            id: 'paidAmount',
            headerAr: 'المدفوع',
            headerEn: 'Paid',
            align: 'center',
            sortValue: (p) => Number(p.paidAmount || 0),
            exportValue: (p) => Number(p.paidAmount || 0),
            render: (p) => <span className="font-mono font-bold text-emerald-700">{Number(p.paidAmount || 0).toLocaleString()}</span>,
            footerSummary: (list) => (
              <span className="font-mono text-emerald-700">
                {list.reduce((s, r) => s + (r.status === 'returned' ? 0 : Number(r.paidAmount || 0)), 0).toLocaleString()} {curr}
              </span>
            ),
          },
          {
            id: 'remainingAmount',
            headerAr: 'المتبقي للمورد',
            headerEn: 'Remaining',
            align: 'center',
            sortValue: (p) => Number(p.remainingAmount || 0),
            exportValue: (p) => Number(p.remainingAmount || 0),
            render: (p) => {
              const rem = Number(p.remainingAmount || 0);
              return <span className={`font-mono font-black ${rem > 0 ? 'text-rose-600' : 'text-slate-400'}`}>{rem.toLocaleString()}</span>;
            },
            footerSummary: (list) => (
              <span className="font-mono text-rose-600">
                {list.reduce((s, r) => s + (r.status === 'returned' ? 0 : Number(r.remainingAmount || 0)), 0).toLocaleString()} {curr}
              </span>
            ),
          },
          {
            id: 'status',
            headerAr: 'الحالة',
            headerEn: 'Status',
            align: 'center',
            width: 'min-w-[95px]',
            exportValue: (p) =>
              p.status === 'received'
                ? (lang === 'ar' ? 'مستلم' : 'Received')
                : p.status === 'returned'
                  ? (lang === 'ar' ? 'مرتجع' : 'Returned')
                  : (lang === 'ar' ? 'معلق' : 'Pending'),
            render: (p) => (
              <span className={`px-2 py-0.5 rounded text-[10px] font-black ${
                p.status === 'received' ? 'bg-emerald-100 text-emerald-700' :
                p.status === 'returned' ? 'bg-rose-100 text-rose-700' : 'bg-amber-100 text-amber-700'
              }`}>
                {lang === 'ar'
                  ? (p.status === 'received' ? 'مستلم' : p.status === 'returned' ? 'مرتجع' : 'معلق')
                  : p.status || 'pending'}
              </span>
            ),
          },
        ]}
        sheets={[
          { id: 'all', labelAr: 'جميع المشتريات', labelEn: 'All Purchases', filter: () => true },
          { id: 'received', labelAr: 'المستلمة', labelEn: 'Received', filter: (p) => p.status === 'received' },
          { id: 'debt', labelAr: 'عليها متبقي للمورد', labelEn: 'Has Balance', filter: (p) => p.status !== 'returned' && Number(p.remainingAmount || 0) > 0 },
          { id: 'returned', labelAr: 'المرتجعات', labelEn: 'Returned', filter: (p) => p.status === 'returned' },
        ]}
        renderActions={(purchase) => (
          <div className="flex justify-center items-center gap-1">
            {purchase.status !== 'returned' && (
              <button
                type="button"
                onClick={() => handleEditPurchase(purchase)}
                className="p-1.5 text-blue-600 bg-blue-50 hover:bg-blue-100 rounded-lg"
                title={lang === 'ar' ? 'تعديل فاتورة المشتريات' : 'Edit Purchase Invoice'}
              >
                <Edit2 size={14}/>
              </button>
            )}
            {purchase.status !== 'returned' && (
              <button
                type="button"
                onClick={() => handleReturnAction(purchase)}
                className="p-1.5 text-amber-600 bg-amber-50 hover:bg-amber-100 rounded-lg"
                title={lang === 'ar' ? 'مرتجع للمورد' : 'Return'}
              >
                <RefreshCcw size={14}/>
              </button>
            )}
            {purchaseConfirmDeleteId !== purchase.id ? (
              <button
                type="button"
                onClick={() => setPurchaseConfirmDeleteId(purchase.id)}
                className="p-1.5 text-rose-600 bg-rose-50 hover:bg-rose-100 rounded-lg"
                title={t.delete}
              >
                <Trash2 size={14}/>
              </button>
            ) : (
              <button
                type="button"
                onClick={async () => {
                  try {
                    await deleteDoc(doc(db, "purchases", purchase.id));
                    setPurchaseConfirmDeleteId(null);
                    setPurchaseFeedback({
                      type: 'success',
                      message: lang === 'ar' ? 'تم حذف فاتورة المشتريات بنجاح' : 'Purchase invoice deleted'
                    });
                  } catch (err) {
                    handleFirestoreError(err, OperationType.DELETE, "purchases/" + purchase.id);
                  }
                }}
                className="px-2 py-1 bg-rose-600 text-white rounded-lg text-[10px] font-black"
              >
                {lang === 'ar' ? 'تأكيد' : 'Yes'}
              </button>
            )}
          </div>
        )}
        emptyTextAr="لا توجد فواتير مشتريات حالياً"
        emptyTextEn="No purchases found"
      />
    </Card>
  );
});

const ExpensesView = memo(({ lang, currency }: { lang: 'ar' | 'en', currency?: string }) => {
  const curr = currency || "EGP";
  const [expenses, setExpenses] = useState<any[]>([]);
  const [searchTerm, setSearchTerm] = useState("");
  const [filterCategory, setFilterCategory] = useState("all");
  const expenseCategories = useMemo(
    () =>
      lang === 'ar'
        ? ["إيجار", "رواتب", "كهرباء ومياه", "إعلانات", "صيانة", "نقل وشحن", "مشتريات نثرية", "أخرى"]
        : ["Rent", "Salaries", "Utilities", "Advertising", "Maintenance", "Shipping", "Office", "Others"],
    [lang]
  );

  const [showForm, setShowForm] = useState(false);
  const [category, setCategory] = useState(expenseCategories[0]);
  const [amount, setAmount] = useState("");
  const [date, setDate] = useState(new Date().toISOString().split('T')[0]);
  const [description, setDescription] = useState("");
  const [loading, setLoading] = useState(false);
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);
  const [feedback, setFeedback] = useState<{ type: 'success' | 'error'; text: string } | null>(null);

  // Quick-add row states inside Excel sheet
  const [quickDate, setQuickDate] = useState(new Date().toISOString().split('T')[0]);
  const [quickCat, setQuickCat] = useState(expenseCategories[0]);
  const [quickDesc, setQuickDesc] = useState("");
  const [quickAmt, setQuickAmt] = useState("");

  useEffect(() => {
    const q = query(collection(db, "expenses"), orderBy("date", "desc"));
    const unsubscribe = onSnapshot(q, (snapshot) => {
      setExpenses(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    }, (error) => {
      handleFirestoreError(error, OperationType.GET, "expenses");
    });
    return () => unsubscribe();
  }, []);

  const categoryFilteredExpenses = useMemo(() => {
    return expenses.filter(exp => filterCategory === "all" || exp.category === filterCategory);
  }, [expenses, filterCategory]);

  const stats = useMemo(() => {
    const now = new Date();
    const currentMonth = now.getMonth();
    const currentYear = now.getFullYear();
    const todayStr = now.toISOString().split('T')[0];

    const todayTotal = expenses
      .filter(e => e.date === todayStr)
      .reduce((sum, e) => sum + Number(e.amount || 0), 0);

    const thisMonthTotal = expenses
      .filter(e => {
        const d = new Date(e.date);
        return d.getMonth() === currentMonth && d.getFullYear() === currentYear;
      })
      .reduce((sum, e) => sum + Number(e.amount || 0), 0);

    const lastMonthTotal = expenses
      .filter(e => {
        const d = new Date(e.date);
        let lm = currentMonth - 1;
        let ly = currentYear;
        if (lm < 0) { lm = 11; ly--; }
        return d.getMonth() === lm && d.getFullYear() === ly;
      })
      .reduce((sum, e) => sum + Number(e.amount || 0), 0);

    return { todayTotal, thisMonthTotal, lastMonthTotal };
  }, [expenses]);

  const handleAddExpense = async (e: React.FormEvent) => {
    e.preventDefault();
    const cleanAmount = parseFloat(amount);
    if (!amount || cleanAmount <= 0) return;

    setLoading(true);
    setFeedback(null);
    try {
      await addDoc(collection(db, "expenses"), {
        category,
        amount: cleanAmount,
        date,
        description: description.trim().slice(0, 500),
        createdAt: serverTimestamp()
      });

      setAmount("");
      setDescription("");
      setDate(new Date().toISOString().split('T')[0]);
      setShowForm(false);
      setFeedback({ type: 'success', text: lang === 'ar' ? 'تم تسجيل المصروف بنجاح' : 'Expense recorded successfully' });
    } catch (err) {
      handleFirestoreError(err, OperationType.CREATE, "expenses");
    } finally {
      setLoading(false);
    }
  };

  const handleQuickAddExpense = async () => {
    const cleanAmt = parseFloat(quickAmt);
    if (!cleanAmt || cleanAmt <= 0) return;
    setFeedback(null);
    try {
      await addDoc(collection(db, "expenses"), {
        category: quickCat || expenseCategories[0],
        amount: cleanAmt,
        date: quickDate || new Date().toISOString().split('T')[0],
        description: quickDesc.trim().slice(0, 500),
        createdAt: serverTimestamp(),
      });
      setQuickDesc("");
      setQuickAmt("");
      setFeedback({ type: 'success', text: lang === 'ar' ? 'تمت إضافة المصروف مباشرة في الجدول' : 'Expense added to sheet' });
    } catch (err) {
      handleFirestoreError(err, OperationType.CREATE, "expenses");
    }
  };

  const handleExpenseCellSave = async (row: any, colId: string, val: string) => {
    const update: Record<string, any> = {};
    if (colId === 'date') {
      update.date = val || row.date;
    } else if (colId === 'category') {
      update.category = val || row.category;
    } else if (colId === 'description') {
      update.description = val.trim().slice(0, 500);
    } else if (colId === 'amount') {
      const n = parseFloat(val);
      if (Number.isNaN(n) || n <= 0) throw new Error(lang === 'ar' ? 'المبلغ يجب أن يكون أكبر من صفر' : 'Amount must be > 0');
      update.amount = n;
    }
    await updateDoc(doc(db, "expenses", row.id), update);
  };

  const handleDeleteExpense = async (id: string) => {
    setFeedback(null);
    try {
      await deleteDoc(doc(db, "expenses", id));
      setConfirmDeleteId(null);
      setFeedback({ type: 'success', text: lang === 'ar' ? 'تم حذف المصروف بنجاح' : 'Expense deleted' });
    } catch (err) {
      handleFirestoreError(err, OperationType.DELETE, "expenses/" + id);
    }
  };

  const todayStr = new Date().toISOString().split('T')[0];
  const nowMonth = new Date().getMonth();
  const nowYear = new Date().getFullYear();

  return (
    <div className="space-y-5">
      {/* STATS CARDS */}
      <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
        <Card className="p-5 bg-white border border-slate-200 rounded-2xl shadow-xs">
          <p className="text-[11px] font-black text-slate-400">{lang === 'ar' ? 'مصروفات اليوم' : "Today's Expenses"}</p>
          <p className="text-2xl font-black text-rose-600 font-mono mt-1">
            {stats.todayTotal.toLocaleString()} <span className="text-xs font-bold">{curr}</span>
          </p>
        </Card>
        <Card className="p-5 bg-gradient-to-br from-white to-rose-50 border border-rose-100 rounded-2xl shadow-xs">
          <p className="text-[11px] font-black text-rose-500">{lang === 'ar' ? 'مصروفات الشهر الحالي' : 'Current Month'}</p>
          <p className="text-2xl font-black text-slate-900 font-mono mt-1">
            {stats.thisMonthTotal.toLocaleString()} <span className="text-xs font-bold">{curr}</span>
          </p>
          <span className={`text-[10px] font-bold px-2 py-0.5 rounded-full inline-block mt-1 ${stats.thisMonthTotal > stats.lastMonthTotal ? 'bg-rose-100 text-rose-700' : 'bg-emerald-100 text-emerald-700'}`}>
            {stats.thisMonthTotal > stats.lastMonthTotal ? (lang === 'ar' ? 'أعلى من الشهر الماضي' : 'Higher than last month') : (lang === 'ar' ? 'أقل من الشهر الماضي' : 'Lower than last month')}
          </span>
        </Card>
        <Card className="p-5 bg-white border border-slate-200 rounded-2xl shadow-xs">
          <p className="text-[11px] font-black text-slate-400">{lang === 'ar' ? 'مصروفات الشهر الماضي' : 'Last Month'}</p>
          <p className="text-2xl font-black text-slate-600 font-mono mt-1">
            {stats.lastMonthTotal.toLocaleString()} <span className="text-xs font-bold">{curr}</span>
          </p>
        </Card>
      </div>

      {feedback && (
        <div className={`p-3.5 rounded-2xl text-xs font-bold flex items-center justify-between border ${
          feedback.type === 'success' ? 'bg-emerald-50 text-emerald-800 border-emerald-200' : 'bg-rose-50 text-rose-700 border-rose-200'
        }`}>
          <span className="flex items-center gap-2">
            {feedback.type === 'success' ? <CheckCircle2 size={16} /> : <AlertTriangle size={16} />}
            {feedback.text}
          </span>
          <button type="button" onClick={() => setFeedback(null)}><X size={14} /></button>
        </div>
      )}

      {showForm && (
        <Card className="p-5 sm:p-6 bg-white border border-rose-200 shadow-md rounded-3xl">
           <h4 className="text-xs font-black text-rose-600 mb-4 flex items-center gap-2">
             <Plus size={18}/>
             {lang === 'ar' ? 'تسجيل مصروف جديد' : 'New Expense Details'}
           </h4>
           <form onSubmit={handleAddExpense} className="space-y-4">
              <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                <div className="space-y-1">
                  <label className="text-xs font-black text-slate-500">{lang === 'ar' ? 'الفئة' : 'Category'}</label>
                  <select 
                    value={category}
                    onChange={e => setCategory(e.target.value)}
                    className="w-full px-3.5 py-2.5 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold outline-none focus:border-[#107c41]"
                  >
                    {expenseCategories.map(cat => <option key={cat} value={cat}>{cat}</option>)}
                  </select>
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-black text-slate-500">{lang === 'ar' ? 'المبلغ' : 'Amount'}</label>
                  <input 
                    type="number"
                    step="0.01"
                    required
                    value={amount}
                    onChange={e => setAmount(e.target.value)}
                    className="w-full px-3.5 py-2.5 bg-slate-50 border border-slate-200 rounded-xl text-base font-black font-mono outline-none focus:border-[#107c41]"
                    placeholder="0.00"
                  />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-black text-slate-500">{lang === 'ar' ? 'التاريخ' : 'Date'}</label>
                  <input 
                    type="date"
                    required
                    value={date}
                    onChange={e => setDate(e.target.value)}
                    className="w-full px-3.5 py-2.5 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold outline-none focus:border-[#107c41]"
                  />
                </div>
              </div>
              <div className="space-y-1">
                <label className="text-xs font-black text-slate-500">{lang === 'ar' ? 'الوصف / البيان' : 'Description / Notes'}</label>
                <input 
                  value={description}
                  onChange={e => setDescription(e.target.value)}
                  className="w-full px-3.5 py-2.5 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold outline-none focus:border-[#107c41]"
                  placeholder={lang === 'ar' ? "تفاصيل المصروف..." : "Expense details..."}
                />
              </div>
              <div className="flex gap-2">
                <button type="button" onClick={() => setShowForm(false)} className="px-5 py-3 rounded-xl bg-slate-100 text-slate-700 text-xs font-black">
                  {lang === 'ar' ? 'إلغاء' : 'Cancel'}
                </button>
                <button 
                  type="submit" 
                  disabled={loading}
                  className="flex-1 bg-rose-600 text-white py-3 rounded-xl text-xs font-black hover:bg-rose-700 transition-all shadow-md disabled:opacity-50 flex items-center justify-center gap-2"
                >
                  <Save size={16}/>
                  {loading ? (lang === 'ar' ? 'جاري الحفظ...' : 'Saving...') : (lang === 'ar' ? 'حفظ المصروف' : 'Save Expense')}
                </button>
              </div>
           </form>
        </Card>
      )}

      {/* EXPENSES EXCEL WORKBOOK */}
      <ErpExcelSheet
        lang={lang}
        titleAr="سجل المصروفات اليومية (صفحة إكسل)"
        titleEn="Expenses Ledger Workbook (Excel)"
        subtitleAr="اضغط مرتين على أي خلية للتعديل الفوري · أضف مصروفاً جديداً مباشرة من الصف السفلي أو صدّر إلى إكسل"
        subtitleEn="Double-click cells to edit inline · Quick-add at bottom or export to Excel"
        fileNamePrefix="expenses_ledger"
        rows={categoryFilteredExpenses}
        searchValue={searchTerm}
        onSearchChange={setSearchTerm}
        searchPlaceholderAr="ابحث في المصروفات بالتصنيف أو الوصف أو التاريخ..."
        searchPlaceholderEn="Search expenses by category, description, or date..."
        onCellSave={handleExpenseCellSave}
        toolbarExtra={
          <button
            type="button"
            onClick={() => setShowForm(!showForm)}
            className="min-h-[36px] px-3 py-1.5 rounded-lg bg-white/15 hover:bg-white/25 border border-white/25 text-white text-xs font-black flex items-center gap-1.5"
          >
            <Plus size={14} />
            {showForm ? (lang === 'ar' ? 'إغلاق' : 'Close') : (lang === 'ar' ? 'إضافة مصروف' : 'New Expense')}
          </button>
        }
        filterPanel={
          <div className="flex flex-wrap items-center gap-2">
            <span className="text-[11px] font-black text-slate-600">
              {lang === 'ar' ? 'تصفية حسب الفئة:' : 'Category Filter:'}
            </span>
            <select
              value={filterCategory}
              onChange={(e) => setFilterCategory(e.target.value)}
              className="px-3 py-1.5 bg-white border border-slate-200 rounded-lg text-xs font-bold outline-none focus:border-[#107c41]"
            >
              <option value="all">{lang === 'ar' ? 'كل التصنيفات' : 'All Categories'}</option>
              {expenseCategories.map((cat) => (
                <option key={cat} value={cat}>{cat}</option>
              ))}
            </select>
            {filterCategory !== 'all' && (
              <button
                type="button"
                onClick={() => setFilterCategory('all')}
                className="px-2.5 py-1 rounded-lg bg-rose-50 text-rose-600 text-[11px] font-black"
              >
                {lang === 'ar' ? 'إعادة ضبط' : 'Reset'}
              </button>
            )}
          </div>
        }
        columns={[
          {
            id: 'date',
            headerAr: 'التاريخ',
            headerEn: 'Date',
            width: 'min-w-[125px]',
            editable: true,
            editType: 'date',
            exportValue: (e) => e.date || '',
            render: (e) => <span className="font-mono font-bold text-slate-700">{e.date}</span>,
          },
          {
            id: 'category',
            headerAr: 'الفئة / البند',
            headerEn: 'Category',
            width: 'min-w-[140px]',
            editable: true,
            editType: 'select',
            editOptions: expenseCategories.map((c) => ({ value: c, label: c })),
            exportValue: (e) => e.category || '',
            render: (e) => (
              <span className="bg-rose-50 text-rose-700 px-2.5 py-0.5 rounded-md text-[11px] font-black">
                {e.category}
              </span>
            ),
          },
          {
            id: 'description',
            headerAr: 'الوصف / البيان',
            headerEn: 'Description',
            width: 'min-w-[230px]',
            editable: true,
            editType: 'text',
            exportValue: (e) => e.description || '',
            render: (e) => <span className="text-slate-700 font-medium">{e.description || '---'}</span>,
          },
          {
            id: 'amount',
            headerAr: 'المبلغ',
            headerEn: 'Amount',
            align: 'center',
            width: 'min-w-[130px]',
            editable: true,
            editType: 'number',
            getEditValue: (e) => Number(e.amount || 0),
            sortValue: (e) => Number(e.amount || 0),
            exportValue: (e) => Number(e.amount || 0),
            render: (e) => (
              <span className="font-mono font-black text-rose-600 text-sm">
                {Number(e.amount || 0).toLocaleString()} {curr}
              </span>
            ),
            footerSummary: (list) => (
              <span className="font-mono text-rose-700">
                {list.reduce((s, r) => s + Number(r.amount || 0), 0).toLocaleString()} {curr}
              </span>
            ),
          },
        ]}
        sheets={[
          { id: 'all', labelAr: 'جميع المصروفات', labelEn: 'All Expenses', filter: () => true },
          {
            id: 'this_month',
            labelAr: 'الشهر الحالي',
            labelEn: 'This Month',
            filter: (e) => {
              const d = new Date(e.date);
              return d.getMonth() === nowMonth && d.getFullYear() === nowYear;
            },
          },
          {
            id: 'today',
            labelAr: 'مصروفات اليوم',
            labelEn: 'Today',
            filter: (e) => e.date === todayStr,
          },
        ]}
        quickAddRow={
          <tr className="bg-emerald-50/60 border-t-2 border-emerald-200">
            <td className="py-2 px-1 text-center font-black text-[#107c41] border-x border-slate-300 sticky right-0 rtl:right-0 ltr:left-0 bg-emerald-100">+</td>
            <td className="p-1.5 border-x border-slate-200">
              <input
                type="date"
                value={quickDate}
                onChange={(e) => setQuickDate(e.target.value)}
                className="w-full px-2 py-1.5 bg-white border border-emerald-200 rounded text-xs font-mono outline-none"
              />
            </td>
            <td className="p-1.5 border-x border-slate-200">
              <select
                value={quickCat}
                onChange={(e) => setQuickCat(e.target.value)}
                className="w-full px-2 py-1.5 bg-white border border-emerald-200 rounded text-xs font-bold outline-none"
              >
                {expenseCategories.map((c) => <option key={c} value={c}>{c}</option>)}
              </select>
            </td>
            <td className="p-1.5 border-x border-slate-200">
              <input
                value={quickDesc}
                onChange={(e) => setQuickDesc(e.target.value)}
                onKeyDown={(e) => e.key === 'Enter' && handleQuickAddExpense()}
                placeholder={lang === 'ar' ? '+ وصف المصروف...' : '+ Expense description...'}
                className="w-full px-2 py-1.5 bg-white border border-emerald-200 rounded text-xs font-bold outline-none"
              />
            </td>
            <td className="p-1.5 border-x border-slate-200">
              <input
                type="number"
                step="0.01"
                value={quickAmt}
                onChange={(e) => setQuickAmt(e.target.value)}
                onKeyDown={(e) => e.key === 'Enter' && handleQuickAddExpense()}
                placeholder="0.00"
                className="w-full px-2 py-1.5 bg-white border border-emerald-300 rounded text-xs font-mono font-black text-center outline-none"
              />
            </td>
            <td className="p-1.5 border-x border-slate-200 text-center">
              <button
                type="button"
                disabled={!quickAmt || parseFloat(quickAmt) <= 0}
                onClick={handleQuickAddExpense}
                className="px-3 py-1.5 rounded-lg bg-[#107c41] hover:bg-emerald-800 text-white text-[11px] font-black disabled:opacity-40"
              >
                {lang === 'ar' ? '+ إضافة' : '+ Add'}
              </button>
            </td>
          </tr>
        }
        renderActions={(exp) => (
          <div className="flex justify-center">
            {confirmDeleteId !== exp.id ? (
              <button
                type="button"
                onClick={() => setConfirmDeleteId(exp.id)}
                className="p-1.5 text-rose-600 bg-rose-50 hover:bg-rose-100 rounded-lg"
                title={lang === 'ar' ? 'حذف المصروف' : 'Delete'}
              >
                <Trash2 size={14}/>
              </button>
            ) : (
              <button
                type="button"
                onClick={() => handleDeleteExpense(exp.id)}
                className="px-2 py-1 bg-rose-600 text-white rounded-lg text-[10px] font-black"
              >
                {lang === 'ar' ? 'تأكيد' : 'Yes'}
              </button>
            )}
          </div>
        )}
        emptyTextAr="لا توجد مصروفات مسجلة حالياً"
        emptyTextEn="No expenses recorded"
      />
    </div>
  );
});

const HeldSalesView = memo(({ lang, currency, onResume }: { lang: 'ar' | 'en', currency?: string, onResume: (heldSale: any) => void }) => {
  const [heldSales, setHeldSales] = useState<any[]>([]);
  const curr = currency || "EGP";

  useEffect(() => {
    const q = query(collection(db, "held_sales"), orderBy("createdAt", "desc"));
    const unsubscribe = onSnapshot(q, (snapshot) => {
      setHeldSales(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    }, (error) => handleFirestoreError(error, OperationType.LIST, "held_sales"));
    return () => unsubscribe();
  }, []);

  const handleDelete = async (id: string) => {
    if (!window.confirm(lang === 'ar' ? "هل أنت متأكد؟" : "Are you sure?")) return;
    try {
      await deleteDoc(doc(db, "held_sales", id));
    } catch (err) {
      handleFirestoreError(err, OperationType.DELETE, "held_sales/" + id);
    }
  };

  return (
    <div className="space-y-4">
      <div className="bg-white p-4 rounded-xl shadow-sm border flex items-center gap-2">
        <Clock className="text-amber-500" size={24}/>
        <h3 className="font-black text-slate-800">{lang === 'ar' ? 'الفواتير المحجوزة' : 'Held Invoices'}</h3>
      </div>
      
      <div className="bg-white rounded-xl shadow-sm border overflow-x-auto">
        <table className="w-full text-sm text-start">
          <thead className="bg-slate-50 text-slate-500 font-bold uppercase text-xs border-b border-slate-100">
            <tr>
              <th className="p-4">{lang === 'ar' ? 'العميل' : 'Customer'}</th>
              <th className="p-4">{lang === 'ar' ? 'التاريخ' : 'Date'}</th>
              <th className="p-4">{lang === 'ar' ? 'الإجمالي' : 'Total'}</th>
              <th className="p-4">{lang === 'ar' ? 'الإجراءات' : 'Actions'}</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100">
            {heldSales.map(sale => (
              <tr key={sale.id} className="hover:bg-slate-50 transition-colors">
                <td className="p-4 font-black text-slate-800">
                  <div className="flex flex-col">
                    <span>{sale.customerName}</span>
                    {sale.status === 'prep' && (
                      <span className="text-[9px] bg-amber-100 text-amber-700 w-fit px-1.5 rounded font-black uppercase mt-1">
                        {lang === 'ar' ? 'تحضير' : 'Prep'}
                      </span>
                    )}
                  </div>
                </td>
                <td className="p-4 font-bold text-slate-500">
                  {sale.createdAt?.toDate ? sale.createdAt.toDate().toLocaleTimeString() : "..."}
                </td>
                <td className="p-4 font-black text-indigo-600">{sale.total} {curr}</td>
                <td className="p-4 flex items-center justify-end gap-2">
                  <button 
                    onClick={() => handleDelete(sale.id)}
                    className="p-2 text-slate-300 hover:text-red-500 transition-colors"
                  >
                    <Trash2 size={18}/>
                  </button>
                  <button 
                    onClick={() => onResume(sale)}
                    className="bg-amber-500 text-white px-4 py-2 rounded-xl text-xs font-black shadow-md hover:bg-amber-600 active:scale-95 transition-all flex items-center gap-1"
                  >
                    <Play size={14} fill="currentColor"/>
                    {lang === 'ar' ? 'استكمال' : 'Resume'}
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      
      {heldSales.length === 0 && (
        <div className="text-center py-20 bg-slate-50 rounded-2xl border-2 border-dashed border-slate-200">
          <Clock className="mx-auto text-slate-200 mb-4" size={64}/>
          <p className="text-slate-400 font-black uppercase tracking-widest text-sm">{lang === 'ar' ? 'لا توجد فواتير محجوزة' : 'No held invoices'}</p>
        </div>
      )}
    </div>
  );
});

const AccountsView = memo(({ lang, currency, companyName }: { lang: 'ar' | 'en', currency?: string, companyName?: string }) => {
  return (
    <FinancialAccountsSection
      lang={lang}
      currency={currency}
      companyName={companyName}
      onError={(err, path) => handleFirestoreError(err, OperationType.WRITE, path)}
    />
  );
});

const ReportsView = memo(({ lang, currency }: { lang: 'ar' | 'en', currency?: string }) => {
  const [sales, setSales] = useState<any[]>([]);
  const [purchases, setPurchases] = useState<any[]>([]);
  const [expenses, setExpenses] = useState<any[]>([]);
  const [products, setProducts] = useState<any[]>([]);
  const [customers, setCustomers] = useState<any[]>([]);
  const [suppliers, setSuppliers] = useState<any[]>([]);
  const [users, setUsers] = useState<any[]>([]);
  const [warehouses, setWarehouses] = useState<any[]>([]);
  const [reportType, setReportType] = useState<string>('general');
  const [startDate, setStartDate] = useState<string>(new Date(new Date().setDate(new Date().getDate() - 30)).toISOString().split('T')[0]);
  const [endDate, setEndDate] = useState<string>(new Date().toISOString().split('T')[0]);
  const curr = currency || "EGP";

  useEffect(() => {
    const collectionsList = ["sales", "purchases", "expenses", "products", "customers", "suppliers", "users", "warehouses"];
    const unsubs = collectionsList.map(col => 
      onSnapshot(collection(db, col), (snapshot) => {
        const data = snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() }));
        if (col === "sales") setSales(data);
        if (col === "purchases") setPurchases(data);
        if (col === "expenses") setExpenses(data);
        if (col === "products") setProducts(data);
        if (col === "customers") setCustomers(data);
        if (col === "suppliers") setSuppliers(data);
        if (col === "users") setUsers(data);
        if (col === "warehouses") setWarehouses(data);
      })
    );
    return () => unsubs.forEach(unsub => unsub());
  }, []);

  const filterByDate = (data: any[], dateField: string = 'createdAt') => {
    return data.filter(item => {
      const itemDate = item[dateField]?.seconds ? new Date(item[dateField].seconds * 1000) : new Date(item[dateField]);
      const start = new Date(startDate);
      const end = new Date(endDate);
      end.setHours(23, 59, 59, 999);
      return itemDate >= start && itemDate <= end;
    });
  };

  const filteredSales = filterByDate(sales);
  const filteredPurchases = filterByDate(purchases);
  const filteredExpenses = filterByDate(expenses, 'date');

  const exportToExcel = (data: any[], fileName: string) => {
    const worksheet = XLSX.utils.json_to_sheet(data);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Report");
    XLSX.writeFile(workbook, `${fileName}.xlsx`);
  };

  const exportToPDF = (elementId: string, fileName: string) => {
    const input = document.getElementById(elementId);
    if (!input) return;
    html2canvas(input).then((canvas) => {
      const imgData = canvas.toDataURL('image/png');
      const pdf = new jsPDF('p', 'mm', 'a4');
      const imgProps = pdf.getImageProperties(imgData);
      const pdfWidth = pdf.internal.pageSize.getWidth();
      const pdfHeight = (imgProps.height * pdfWidth) / imgProps.width;
      pdf.addImage(imgData, 'PNG', 0, 0, pdfWidth, pdfHeight);
      pdf.save(`${fileName}.pdf`);
    });
  };

  const getProfitReport = () => {
    return filteredSales.map(sale => {
      const totalCost = (sale.items || []).reduce((acc: number, item: any) => acc + ((item.purchasePrice || 0) * (item.quantity || 0)), 0);
      const profit = (sale.total || 0) - totalCost;
      return {
        id: sale.id,
        date: sale.createdAt?.seconds ? new Date(sale.createdAt.seconds * 1000).toLocaleString() : '---',
        customer: sale.customerName || 'Walk-in',
        total: sale.total,
        cost: totalCost,
        profit: profit,
        margin: ((profit / (sale.total || 1)) * 100).toFixed(2) + '%'
      };
    });
  };

  const filteredSalesDataForExcel = filteredSales.map(s => ({
    ID: s.id,
    Date: s.createdAt?.seconds ? new Date(s.createdAt.seconds * 1000).toLocaleDateString() : '---',
    Customer: s.customerName || 'Walk-in',
    Total: s.total,
    Status: s.status
  }));

  const filteredPurchasesDataForExcel = filteredPurchases.map(p => ({
    ID: p.id,
    Date: p.createdAt?.seconds ? new Date(p.createdAt.seconds * 1000).toLocaleDateString() : '---',
    Supplier: p.supplierName,
    Total: p.total,
    Status: p.status
  }));

  const filteredExpensesDataForExcel = filteredExpenses.map(e => ({
    Date: e.date,
    Category: e.category,
    Amount: e.amount,
    Description: e.description
  }));

  const renderReportContent = () => {
    switch (reportType) {
      case 'sales':
        return (
          <div id="report-content" className="space-y-4">
            <div className="flex justify-between items-center bg-white p-4 rounded-xl border border-slate-100">
               <h4 className="font-black text-slate-800 uppercase tracking-widest text-sm flex items-center gap-2">
                 <ShoppingCart size={18} className="text-emerald-500"/> {lang === 'ar' ? 'تقرير المبيعات التفصيلي' : 'Detailed Sales Report'}
               </h4>
               <div className="flex gap-4 items-center">
                  <div className="text-right">
                    <p className="text-[10px] font-black text-slate-400 uppercase leading-none">{lang === 'ar' ? 'إجمالي الفترة' : 'Period Total'}</p>
                    <p className="font-black text-emerald-600 text-lg">{filteredSales.reduce((acc, s) => acc + (s.total || 0), 0).toLocaleString()} {curr}</p>
                  </div>
                  <div className="flex gap-2">
                     <button onClick={() => exportToExcel(reportType === 'sales' ? filteredSalesDataForExcel : reportType === 'purchases' ? filteredPurchasesDataForExcel : filteredExpensesDataForExcel, `${reportType}_report`)} className="px-4 py-2 bg-emerald-600 text-white rounded-lg text-xs font-bold hover:bg-emerald-700">
                        {lang === 'ar' ? 'تصدير إكسل' : 'Export Excel'}
                     </button>
                     <button onClick={() => exportToPDF('report-content', `${reportType}_report`)} className="px-4 py-2 bg-rose-600 text-white rounded-lg text-xs font-bold hover:bg-rose-700">
                        {lang === 'ar' ? 'تصدير PDF' : 'Export PDF'}
                     </button>
                  </div>
               </div>
             </div>
            <div className="overflow-x-auto rounded-xl border bg-white">
              <table className="w-full text-sm text-left rtl:text-right">
                <thead className="bg-slate-50 text-slate-500 font-bold uppercase text-[10px]">
                  <tr>
                    <th className="p-4">ID</th>
                    <th className="p-4">{lang === 'ar' ? 'التاريخ' : 'Date'}</th>
                    <th className="p-4">{lang === 'ar' ? 'العميل' : 'Customer'}</th>
                    <th className="p-4">{lang === 'ar' ? 'الإجمالي' : 'Total'}</th>
                    <th className="p-4">{lang === 'ar' ? 'الحالة' : 'Status'}</th>
                  </tr>
                </thead>
                <tbody className="divide-y">
                  {filteredSales.map(s => (
                    <tr key={s.id} className="hover:bg-slate-50">
                      <td className="p-4 font-mono text-[10px] text-slate-400">{s.id.slice(0, 8)}</td>
                      <td className="p-4">{s.createdAt?.seconds ? new Date(s.createdAt.seconds * 1000).toLocaleDateString() : '---'}</td>
                      <td className="p-4 font-bold">{s.customerName || '---'}</td>
                      <td className="p-4 font-black">{s.total} {curr}</td>
                      <td className="p-4"><span className={`px-2 py-0.5 rounded text-[9px] font-bold uppercase ${s.status === 'paid' ? 'bg-emerald-50 text-emerald-600' : 'bg-amber-50 text-amber-600'}`}>{s.status}</span></td>
                    </tr>
                  ))}
                  {filteredSales.length === 0 && (
                    <tr><td colSpan={5} className="p-10 text-center text-slate-300 italic">{lang === 'ar' ? 'لا توجد بيانات' : 'No data found'}</td></tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        );
      case 'purchases':
        return (
          <div id="report-content" className="space-y-4">
            <div className="flex justify-between items-center bg-white p-4 rounded-xl border border-slate-100">
               <h4 className="font-black text-slate-800 uppercase tracking-widest text-sm flex items-center gap-2">
                 <RefreshCcw size={18} className="text-indigo-500"/> {lang === 'ar' ? 'تقرير المشتريات التفصيلي' : 'Detailed Purchases Report'}
               </h4>
               <div className="text-right">
                 <p className="text-[10px] font-black text-slate-400 uppercase leading-none">{lang === 'ar' ? 'إجمالي المشتريات' : 'Period Purchases'}</p>
                 <p className="font-black text-indigo-600 text-lg">{filteredPurchases.reduce((acc, p) => acc + (p.total || 0), 0).toLocaleString()} {curr}</p>
               </div>
            </div>
            <div className="overflow-x-auto rounded-xl border bg-white">
              <table className="w-full text-sm text-left rtl:text-right">
                <thead className="bg-slate-50 text-slate-500 font-bold uppercase text-[10px]">
                  <tr>
                    <th className="p-4">ID</th>
                    <th className="p-4">{lang === 'ar' ? 'التاريخ' : 'Date'}</th>
                    <th className="p-4">{lang === 'ar' ? 'المورد' : 'Supplier'}</th>
                    <th className="p-4">{lang === 'ar' ? 'الإجمالي' : 'Total'}</th>
                    <th className="p-4">{lang === 'ar' ? 'الحالة' : 'Status'}</th>
                  </tr>
                </thead>
                <tbody className="divide-y">
                  {filteredPurchases.map(p => (
                    <tr key={p.id} className="hover:bg-slate-50">
                      <td className="p-4 font-mono text-[10px] text-slate-400">{p.id.slice(0, 8)}</td>
                      <td className="p-4">{p.createdAt?.seconds ? new Date(p.createdAt.seconds * 1000).toLocaleDateString() : '---'}</td>
                      <td className="p-4 font-bold">{p.supplierName}</td>
                      <td className="p-4 font-black">{p.total} {curr}</td>
                      <td className="p-4"><span className={`px-2 py-0.5 rounded text-[9px] font-bold uppercase ${p.status === 'paid' ? 'bg-indigo-50 text-indigo-600' : 'bg-slate-50 text-slate-400'}`}>{p.status}</span></td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        );
      case 'expenses':
        return (
          <div id="report-content" className="space-y-4">
            <h4 className="font-black text-slate-800 uppercase tracking-widest text-sm flex items-center gap-2">
              <Wallet size={18} className="text-rose-500"/> {lang === 'ar' ? 'تقرير المصروفات' : 'Expenses Report'}
            </h4>
            <div className="overflow-x-auto rounded-xl border bg-white">
              <table className="w-full text-sm text-left rtl:text-right">
                <thead className="bg-slate-50 text-slate-500 font-bold uppercase text-[10px]">
                  <tr>
                    <th className="p-4">{lang === 'ar' ? 'التاريخ' : 'Date'}</th>
                    <th className="p-4">{lang === 'ar' ? 'القسم' : 'Category'}</th>
                    <th className="p-4">{lang === 'ar' ? 'الوصف' : 'Description'}</th>
                    <th className="p-4">{lang === 'ar' ? 'المبلغ' : 'Amount'}</th>
                  </tr>
                </thead>
                <tbody className="divide-y">
                  {filteredExpenses.map(e => (
                    <tr key={e.id} className="hover:bg-slate-50">
                      <td className="p-4 font-bold">{e.date}</td>
                      <td className="p-4 capitalize text-[10px] font-black"><span className="bg-rose-50 text-rose-600 px-2 py-0.5 rounded-full">{e.category}</span></td>
                      <td className="p-4 text-slate-400">{e.description}</td>
                      <td className="p-4 font-black text-rose-600">{e.amount.toLocaleString()} {curr}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        );
      case 'profit':
        const profitData = getProfitReport();
        return (
          <div id="report-content" className="space-y-4">
             <div className="flex justify-between items-center bg-emerald-600 p-6 rounded-2xl text-white shadow-lg shadow-emerald-100">
               <div>
                  <h4 className="font-black uppercase tracking-widest text-xs opacity-70 mb-1">{lang === 'ar' ? 'إجمالي الربح التقديري' : 'Estimated Gross Profit'}</h4>
                  <p className="text-3xl font-black">{profitData.reduce((acc, p) => acc + p.profit, 0).toLocaleString()} {curr}</p>
               </div>
               <TrendingUp size={48} className="opacity-20"/>
            </div>
            <div className="overflow-x-auto rounded-xl border bg-white">
              <table className="w-full text-sm text-left rtl:text-right">
                <thead className="bg-slate-50 text-slate-500 font-bold uppercase text-[10px]">
                  <tr>
                    <th className="p-4">{lang === 'ar' ? 'الفاتورة' : 'Invoice'}</th>
                    <th className="p-4">{lang === 'ar' ? 'الإجمالي' : 'Total'}</th>
                    <th className="p-4">{lang === 'ar' ? 'التكلفة' : 'Cost'}</th>
                    <th className="p-4">{lang === 'ar' ? 'الربح' : 'Profit'}</th>
                    <th className="p-4">{lang === 'ar' ? 'الهامش' : 'Margin'}</th>
                  </tr>
                </thead>
                <tbody className="divide-y">
                  {profitData.map(p => (
                    <tr key={p.id} className="hover:bg-slate-50">
                      <td className="p-4 font-bold">{p.customer} <span className="block text-[10px] font-normal text-slate-400">{p.date}</span></td>
                      <td className="p-4">{p.total}</td>
                      <td className="p-4 text-slate-400">{p.cost}</td>
                      <td className="p-4 font-black text-emerald-600">+{p.profit}</td>
                      <td className="p-4"><span className="bg-emerald-50 text-emerald-700 px-2 py-0.5 rounded text-[10px] font-black">{p.margin}</span></td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        );
      case 'stock':
        return (
          <div id="report-content" className="space-y-4">
            <h4 className="font-black text-slate-800 uppercase tracking-widest text-sm flex items-center gap-2">
              <Box size={18} className="text-indigo-500"/> {lang === 'ar' ? 'تقرير حالة المخزون' : 'Stock Status Report'}
            </h4>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4 mb-4">
               {warehouses.map(wh => {
                 const whProds = products.filter(p => p.warehouseId === wh.id);
                 const whValue = whProds.reduce((sum, p) => sum + (p.quantity * p.sellingPrice), 0);
                 return (
                   <div key={wh.id} className="p-4 bg-white rounded-xl border border-slate-100 flex justify-between items-center transition-all hover:shadow-md">
                      <div>
                        <p className="font-black text-slate-800">{wh.name}</p>
                        <p className="text-[10px] font-black text-slate-400 uppercase">{whProds.length} {lang === 'ar' ? 'صنف' : 'Items'}</p>
                      </div>
                      <p className="font-black text-indigo-600">{whValue.toLocaleString()} {curr}</p>
                   </div>
                 );
               })}
            </div>
            <div className="overflow-x-auto rounded-xl border bg-white">
              <table className="w-full text-sm text-left rtl:text-right">
                <thead className="bg-slate-50 text-slate-500 font-bold uppercase text-[10px]">
                  <tr>
                    <th className="p-4">{lang === 'ar' ? 'الصنف' : 'Product'}</th>
                    <th className="p-4">{lang === 'ar' ? 'المخزن' : 'Warehouse'}</th>
                    <th className="p-4">{lang === 'ar' ? 'الكمية' : 'Qty'}</th>
                    <th className="p-4">{lang === 'ar' ? 'سعر البيع' : 'Retail'}</th>
                    <th className="p-4">{lang === 'ar' ? 'القيمة' : 'Value'}</th>
                  </tr>
                </thead>
                <tbody className="divide-y">
                  {products.map(p => (
                    <tr key={p.id} className="hover:bg-slate-50">
                      <td className="p-4 font-bold">{p.name}</td>
                      <td className="p-4 text-xs text-slate-400 font-black uppercase">{p.warehouseName}</td>
                      <td className="p-4 font-black">{p.quantity}</td>
                      <td className="p-4 text-slate-500">{p.sellingPrice}</td>
                      <td className="p-4 font-black text-indigo-600">{(p.quantity * p.sellingPrice).toLocaleString()} {curr}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        );
      case 'financial':
        const totalPurchSum = filteredPurchases.reduce((acc, p) => acc + (p.total || 0), 0);
        const totalSalesSum = filteredSales.reduce((acc, s) => acc + (s.total || 0), 0);
        const totalExpSum = filteredExpenses.reduce((acc, e) => acc + (e.amount || 0), 0);
        const totalPayables = suppliers.reduce((acc, s) => acc + (s.balance || 0), 0);
        const totalReceivables = customers.reduce((acc, c) => acc + (c.balance || 0), 0);
        const netCash = totalSalesSum - totalPurchSum - totalExpSum;

        return (
          <div id="report-content" className="space-y-8">
            <div className="flex justify-between items-center bg-white p-4 rounded-xl border border-slate-100 mb-6">
               <h4 className="font-black text-slate-800 uppercase tracking-widest text-sm flex items-center gap-2">
                 <DollarSign size={18} className="text-emerald-500"/> {lang === 'ar' ? 'تقرير ميزان المراجعة والمالية' : 'Financial Trial Balance Report'}
               </h4>
               <div className="text-right">
                 <p className="text-[10px] font-black text-slate-400 uppercase leading-none">{lang === 'ar' ? 'حالة السيولة' : 'Liquidity Status'}</p>
                 <p className={`font-black text-lg ${netCash >= 0 ? 'text-emerald-600' : 'text-rose-600'}`}>{netCash.toLocaleString()} {curr}</p>
               </div>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
              <div className="space-y-4">
                 <h5 className="font-black text-[10px] text-slate-400 uppercase tracking-widest px-2">{lang === 'ar' ? 'الأرصدة المدينة والدائنة' : 'Debit & Credit Balances'}</h5>
                 <div className="bg-white rounded-2xl border overflow-hidden">
                   <table className="w-full text-xs text-left rtl:text-right">
                     <thead className="bg-slate-50 text-slate-400 font-black uppercase tracking-tight">
                       <tr>
                         <th className="p-4">{lang === 'ar' ? 'الحساب' : 'Account'}</th>
                         <th className="p-4">{lang === 'ar' ? 'مدين' : 'Debit'}</th>
                         <th className="p-4">{lang === 'ar' ? 'دائن' : 'Credit'}</th>
                       </tr>
                     </thead>
                     <tbody className="divide-y divide-slate-50">
                       <tr>
                         <td className="p-4 font-bold">{lang === 'ar' ? 'حساب المبيعات' : 'Sales Revenue'}</td>
                         <td className="p-4">---</td>
                         <td className="p-4 font-black text-emerald-600">{totalSalesSum.toLocaleString()}</td>
                       </tr>
                       <tr>
                         <td className="p-4 font-bold">{lang === 'ar' ? 'حساب المشتريات' : 'Purchases Account'}</td>
                         <td className="p-4 font-black">{totalPurchSum.toLocaleString()}</td>
                         <td className="p-4">---</td>
                       </tr>
                       <tr>
                         <td className="p-4 font-bold">{lang === 'ar' ? 'حساب المصروفات' : 'Expenses Account'}</td>
                         <td className="p-4 font-black">{totalExpSum.toLocaleString()}</td>
                         <td className="p-4">---</td>
                       </tr>
                       <tr>
                         <td className="p-4 font-bold">{lang === 'ar' ? 'حساب المدينين (العملاء)' : 'Receivables (Customers)'}</td>
                         <td className="p-4 font-black">{totalReceivables.toLocaleString()}</td>
                         <td className="p-4">---</td>
                       </tr>
                       <tr>
                         <td className="p-4 font-bold">{lang === 'ar' ? 'حساب الدائنين (الموردين)' : 'Payables (Suppliers)'}</td>
                         <td className="p-4">---</td>
                         <td className="p-4 font-black text-rose-600">{totalPayables.toLocaleString()}</td>
                       </tr>
                     </tbody>
                     <tfoot className="bg-slate-800 text-white font-black">
                        <tr>
                          <td className="p-4 uppercase">{lang === 'ar' ? 'الإجمالي' : 'Total'}</td>
                          <td className="p-4">{(totalPurchSum + totalExpSum + totalReceivables).toLocaleString()}</td>
                          <td className="p-4">{(totalSalesSum + totalPayables).toLocaleString()}</td>
                        </tr>
                     </tfoot>
                   </table>
                 </div>
              </div>

              <div className="space-y-6">
                <Card className="p-6 bg-slate-900 text-white rounded-3xl shadow-2xl relative overflow-hidden">
                   <div className="relative z-10">
                     <p className="text-[10px] font-black text-white/40 uppercase tracking-[0.2em] mb-4">{lang === 'ar' ? 'صافي الربح التقديري' : 'Estimated Net Profit'}</p>
                     <p className={`text-4xl font-black ${netCash >= 0 ? 'text-emerald-400' : 'text-rose-400'}`}>
                       {netCash.toLocaleString()} <span className="text-sm font-normal opacity-50 uppercase">{curr}</span>
                     </p>
                     <p className="text-[10px] text-white/30 mt-4 italic">* {lang === 'ar' ? 'بناءً على العمليات في الفترة المحددة' : 'Based on operations in the selected range'}</p>
                   </div>
                   <div className="absolute -right-10 -bottom-10 opacity-10">
                      <TrendingUp size={160}/>
                   </div>
                </Card>

                <div className="grid grid-cols-2 gap-4">
                   <div className="p-5 bg-white border rounded-2xl">
                      <p className="text-[9px] font-black text-slate-400 uppercase mb-2">{lang === 'ar' ? 'إجمالي المديونية للغير' : 'Total External Debt'}</p>
                      <p className="text-xl font-black text-rose-500">{totalPayables.toLocaleString()} {curr}</p>
                   </div>
                   <div className="p-5 bg-white border rounded-2xl">
                      <p className="text-[9px] font-black text-slate-400 uppercase mb-2">{lang === 'ar' ? 'إجمالي الديون لنا' : 'Total Debt Due to Us'}</p>
                      <p className="text-xl font-black text-emerald-500">{totalReceivables.toLocaleString()} {curr}</p>
                   </div>
                </div>
              </div>
            </div>
          </div>
        );
      case 'users':
        return (
          <div id="report-content" className="space-y-4">
            <h4 className="font-black text-slate-800 uppercase tracking-widest text-sm flex items-center gap-2">
              <UsersIcon size={18} className="text-indigo-500"/> {lang === 'ar' ? 'تقرير المستخدمين والموظفين' : 'Users & Employees Report'}
            </h4>
            <div className="overflow-x-auto rounded-xl border bg-white">
              <table className="w-full text-sm text-left rtl:text-right">
                <thead className="bg-slate-50 text-slate-500 font-bold uppercase text-[10px]">
                  <tr>
                    <th className="p-4">{lang === 'ar' ? 'الاسم' : 'Name'}</th>
                    <th className="p-4">{lang === 'ar' ? 'البريد' : 'Email'}</th>
                    <th className="p-4">{lang === 'ar' ? 'الدور' : 'Role'}</th>
                    <th className="p-4">{lang === 'ar' ? 'الحالة' : 'Status'}</th>
                  </tr>
                </thead>
                <tbody className="divide-y">
                  {users.map(u => (
                    <tr key={u.id} className="hover:bg-slate-50">
                      <td className="p-4 font-bold">{u.username || u.displayName}</td>
                      <td className="p-4 text-slate-400">{u.email}</td>
                      <td className="p-4 text-[10px] font-black uppercase text-indigo-500 bg-indigo-50 w-fit px-2 py-0.5 rounded-full">{u.role}</td>
                      <td className="p-4"><span className="w-2 h-2 rounded-full bg-emerald-500 inline-block mr-2 ml-2"></span> Active</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        );
      case 'customers':
        return (
          <div id="report-content" className="space-y-4">
            <h4 className="font-black text-slate-800 uppercase tracking-widest text-sm flex items-center gap-2">
              <UsersIcon size={18} className="text-indigo-500"/> {lang === 'ar' ? 'تقرير العملاء والمديونيات' : 'Customers & Aging Report'}
            </h4>
            <div className="overflow-x-auto rounded-xl border bg-white">
              <table className="w-full text-sm text-left rtl:text-right">
                <thead className="bg-slate-50 text-slate-500 font-bold uppercase text-[10px]">
                  <tr>
                    <th className="p-4">{lang === 'ar' ? 'العميل' : 'Customer'}</th>
                    <th className="p-4">{lang === 'ar' ? 'رقم الهاتف' : 'Phone'}</th>
                    <th className="p-4">{lang === 'ar' ? 'الرصيد' : 'Balance'}</th>
                    <th className="p-4">{lang === 'ar' ? 'آخر نشاط' : 'Last Activity'}</th>
                  </tr>
                </thead>
                <tbody className="divide-y">
                  {customers.map(c => (
                    <tr key={c.id} className="hover:bg-slate-50">
                      <td className="p-4 font-bold">{c.name}</td>
                      <td className="p-4 text-slate-400 font-mono text-xs">{c.phone || '---'}</td>
                      <td className={`p-4 font-black ${c.balance > 0 ? 'text-rose-500' : 'text-emerald-500'}`}>{c.balance?.toLocaleString()} {curr}</td>
                      <td className="p-4 text-slate-400 font-mono text-[10px] uppercase">{c.updatedAt ? new Date(c.updatedAt.seconds * 1000).toLocaleDateString() : '---'}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        );
      default:
        return null;
    }
  };

  return (
    <div className="space-y-6">
      <Card className="p-6 md:p-8 bg-white/80 backdrop-blur-md rounded-[2.5rem] border-slate-100/50 shadow-2xl relative overflow-hidden group">
        <div className="absolute top-0 left-0 w-full h-1 bg-gradient-to-r from-indigo-500 via-purple-500 to-indigo-500"></div>
        
        <div className="flex flex-col md:flex-row items-center justify-between gap-6 mb-8">
          <div className="space-y-1">
            <h2 className="text-3xl font-black text-slate-800 tracking-tighter flex items-center gap-3">
              <div className="p-3 bg-indigo-600 rounded-2xl shadow-lg shadow-indigo-200">
                <BarChart3 className="text-white" size={24}/>
              </div>
              {lang === 'ar' ? 'مركز التقارير المتقدمة' : 'Advanced Analysis Center'}
            </h2>
            <p className="text-slate-400 font-medium text-sm flex items-center gap-2">
               <span className="w-1.5 h-1.5 rounded-full bg-emerald-500"></span>
               {lang === 'ar' ? 'بيانات حية ومباشرة من السحابة' : 'Real-time cloud analytics & metrics'}
            </p>
          </div>
          
          <button 
            onClick={() => window.print()}
            className="flex items-center gap-2 bg-slate-900 hover:bg-black text-white px-8 py-4 rounded-2xl font-black text-sm transition-all shadow-xl active:scale-95 group"
          >
            <Printer size={18} className="group-hover:rotate-12 transition-transform" />
            {lang === 'ar' ? 'طباعة التقرير الشامل' : 'Print Full Analysis'}
          </button>
        </div>

        <div className="grid lg:grid-cols-4 gap-8">
          <div className="space-y-2">
            <div className="p-2 text-[10px] font-black text-slate-400 uppercase tracking-widest bg-slate-50 rounded-lg mb-4 text-center">{lang === 'ar' ? 'حدد نوع التحليل' : 'Select Analysis Type'}</div>
            {[
              { id: 'general', name: lang === 'ar' ? 'نظرة عامة' : 'General Stats', icon: <LayoutDashboard size={16}/>, color: 'indigo' },
              { id: 'sales', name: lang === 'ar' ? 'المبيعات' : 'Sales History', icon: <ShoppingCart size={16}/>, color: 'emerald' },
              { id: 'purchases', name: lang === 'ar' ? 'المشتريات' : 'Purchases History', icon: <RefreshCcw size={16}/>, color: 'indigo' },
              { id: 'expenses', name: lang === 'ar' ? 'المصروفات' : 'Expenses Details', icon: <Wallet size={16}/>, color: 'rose' },
              { id: 'profit', name: lang === 'ar' ? 'الربحية' : 'Profitability', icon: <TrendingUp size={16}/>, color: 'emerald' },
              { id: 'stock', name: lang === 'ar' ? 'المخازن' : 'Stock & Products', icon: <Box size={16}/>, color: 'indigo' },
              { id: 'financial', name: lang === 'ar' ? 'المالية' : 'Financials', icon: <DollarSign size={16}/>, color: 'emerald' },
              { id: 'customers', name: lang === 'ar' ? 'العملاء' : 'Customers', icon: <UsersIcon size={16}/>, color: 'indigo' },
              { id: 'suppliers', name: lang === 'ar' ? 'الموردين' : 'Suppliers', icon: <Building2 size={16}/>, color: 'amber' },
              { id: 'users', name: lang === 'ar' ? 'المستخدمين' : 'Team Activity', icon: <UsersIcon size={16}/>, color: 'slate' },
            ].map(type => (
              <button 
                key={type.id}
                onClick={() => setReportType(type.id)}
                className={`w-full flex items-center justify-between p-4 rounded-2xl border-2 transition-all group ${reportType === type.id ? 'bg-indigo-600 border-indigo-600 shadow-lg shadow-indigo-100' : 'bg-white border-slate-50 hover:border-slate-200'}`}
              >
                <div className="flex items-center gap-3">
                  <div className={`p-2 rounded-xl group-hover:scale-110 transition-transform ${reportType === type.id ? 'bg-white/20 text-white' : 'bg-slate-50 text-slate-400'}`}>
                    {type.icon}
                  </div>
                  <span className={`text-[11px] font-black uppercase tracking-tight ${reportType === type.id ? 'text-white' : 'text-slate-600'}`}>{type.name}</span>
                </div>
                {reportType === type.id && <ArrowRight size={14} className="text-white"/>}
              </button>
            ))}
          </div>

          <div id="report-container" className="lg:col-span-3 min-h-[600px] bg-slate-50/30 rounded-3xl p-8 border-2 border-dashed border-slate-100 overflow-hidden">
            <div className="bg-white rounded-3xl p-6 shadow-sm border border-slate-100 min-h-full">
              {renderReportContent()}
            </div>
          </div>
        </div>
      </Card>
    </div>
  );
});

function Dashboard({ lang, setLang, onLogout, logo, onLogoUpdate, user, systemUser, userSettings, onUserSettingsSaved, companyName, onSettingsUpdate, logoTimestamp, logoError, setLogoError, backgroundImage }: { lang: 'ar' | 'en', setLang: (l: 'ar' | 'en') => void, onLogout: () => void, logo: string, onLogoUpdate: (path: string) => void, user: User | null, systemUser: SystemUser | null, userSettings: UserSettings | null, onUserSettingsSaved: (s: UserSettings) => void, companyName: string, onSettingsUpdate: (name: string, currency: string) => void, logoTimestamp: number, logoError: boolean, setLogoError: (val: boolean) => void, backgroundImage: string | null }) {
  const t = translations[lang];
  const dir = lang === 'ar' ? 'rtl' : 'ltr';
  const [accentColor, setAccentColor] = useState<string>(userSettings?.accentColor || localStorage.getItem('accent_color') || 'emerald');

  useEffect(() => {
    if (userSettings?.accentColor) {
      setAccentColor(userSettings.accentColor);
    }
  }, [userSettings?.accentColor]);

  useEffect(() => {
    localStorage.setItem('accent_color', accentColor);
    document.documentElement.style.setProperty('--primary', (ACCENT_COLOR_HEX as Record<string, string>)[accentColor] || ACCENT_COLOR_HEX.indigo);
  }, [accentColor]);

  const hasPermission = useCallback((permission: string) => {
    if (!systemUser) return false;
    if (systemUser.role === 'admin') return true;
    return Boolean(Array.isArray(systemUser.permissions) && systemUser.permissions.includes(permission));
  }, [systemUser]);

  const canEditCompanyLogo = useMemo(() => {
    if (!systemUser) return false;
    const roleKey = normalizeRole(systemUser.role);
    return roleKey === 'admin' || roleKey === 'manager' || hasPermission('settings');
  }, [systemUser, hasPermission]);

  const [showLogoModal, setShowLogoModal] = useState(false);
  const [heldSalesCount, setHeldSalesCount] = useState(0);
  const [overviewPreviewInvoice, setOverviewPreviewInvoice] = useState<PreviewInvoiceData | null>(null);
  const [overviewPreviewFormat, setOverviewPreviewFormat] = useState<PrintPaperFormat>("80mm");
  const [overviewPreviewShowSend, setOverviewPreviewShowSend] = useState(false);
  const [overviewSaleToDelete, setOverviewSaleToDelete] = useState<any>(null);
  const [overviewDeleting, setOverviewDeleting] = useState(false);
  const [overviewToast, setOverviewToast] = useState<string | null>(null);

  type DashboardView = 'overview' | 'users' | 'settings' | 'my_settings' | 'hybrid_desktop' | 'sales' | 'purchases' | 'accounts' | 'inventory' | 'expenses' | 'suppliers' | 'customers' | 'held_sales' | 'reports' | 'safes' | 'categories' | 'warehouses' | 'transfers' | 'adjustments';

  const canAccessView = useCallback((target: DashboardView): boolean => {
    switch (target) {
      case 'overview':
      case 'my_settings':
        return true;
      case 'sales':
      case 'held_sales':
        return hasPermission('pos') || hasPermission('sales');
      case 'purchases':
        return hasPermission('purchases');
      case 'accounts':
        return hasPermission('accounts');
      case 'inventory':
      case 'adjustments':
        return hasPermission('inventory');
      case 'expenses':
        return hasPermission('expenses');
      case 'suppliers':
        return hasPermission('suppliers');
      case 'customers':
        return hasPermission('customers');
      case 'reports':
        return hasPermission('reports');
      case 'safes':
        return hasPermission('safes');
      case 'categories':
        return hasPermission('categories');
      case 'warehouses':
        return hasPermission('warehouses');
      case 'transfers':
        return hasPermission('transfers');
      case 'users':
        return hasPermission('users');
      case 'settings':
      case 'hybrid_desktop':
        return hasPermission('settings');
      default:
        return false;
    }
  }, [hasPermission]);

  const getInitialView = useCallback((role?: string | null, preferred?: string | null): DashboardView => {
    const validViews: DashboardView[] = [
      'overview', 'my_settings', 'sales', 'held_sales', 'purchases', 'accounts',
      'inventory', 'adjustments', 'expenses', 'suppliers', 'customers', 'reports',
      'safes', 'categories', 'warehouses', 'transfers', 'users', 'settings', 'hybrid_desktop'
    ];
    if (preferred && validViews.includes(preferred as DashboardView)) {
      if (canAccessView(preferred as DashboardView)) {
        return preferred as DashboardView;
      }
    }
    const norm = normalizeRole(role);
    if (norm === 'cashier' && canAccessView('sales')) return 'sales';
    if (norm === 'accountant' && canAccessView('accounts')) return 'accounts';
    return 'overview';
  }, [canAccessView]);

  const [view, setView] = useState<DashboardView>(() =>
    getInitialView(systemUser?.role, userSettings?.defaultView)
  );
  const appliedDefaultViewUserRef = useRef<string | null>(null);

  useEffect(() => {
    if (systemUser?.id && userSettings?.defaultView && appliedDefaultViewUserRef.current !== systemUser.id) {
      appliedDefaultViewUserRef.current = systemUser.id;
      setView(getInitialView(systemUser.role, userSettings.defaultView));
    }
  }, [systemUser?.id, systemUser?.role, userSettings?.defaultView, getInitialView]);
  const [heldSaleToResume, setHeldSaleToResume] = useState<any>(null);
  const [saleToEditFromOverview, setSaleToEditFromOverview] = useState<any>(null);
  const [products, setProducts] = useState<any[]>([]);
  const [customers, setCustomers] = useState<any[]>([]);
  const [suppliers, setSuppliers] = useState<any[]>([]);
  const [summary, setSummary] = useState<any>({
    revenue: 0,
    expenses: 0,
    userCount: 0,
    recentInvoices: [],
    currency: 'EGP'
  });

  const [searchQuery, setSearchQuery] = useState("");
  const [mobileDrawerOpen, setMobileDrawerOpen] = useState(false);
  const [sidebarCollapsed, setSidebarCollapsed] = useState<boolean>(() => {
    try {
      return localStorage.getItem('erp_main_sidebar_collapsed') === 'true';
    } catch {
      return false;
    }
  });
  const toggleSidebarCollapse = () => {
    setSidebarCollapsed((prev) => {
      const next = !prev;
      try {
        localStorage.setItem('erp_main_sidebar_collapsed', String(next));
      } catch {}
      return next;
    });
  };
  const [hybridPrefs, setHybridPrefs] = useState<HybridPreferences>(() => loadHybridPrefs());
  const [commandPaletteOpen, setCommandPaletteOpen] = useState(false);
  const [localSyncStatus, setLocalSyncStatus] = useState<LocalFirstSyncStatus>({
    pendingWritesCount: 0,
    pendingCollections: [],
    servingFromLocalCache: false,
    lastSyncedAt: hybridPrefs.lastSyncAt,
  });

  // Apply persisted Hybrid Desktop network mode, protect IndexedDB storage, warm offline login cache, and track outbox sync
  useEffect(() => {
    if (hybridPrefs.mode === 'local-offline') {
      applyHybridNetworkMode('local-offline').catch(() => {});
    }
    requestPersistentStorage().catch(() => {});
    getDocs(query(collection(db, "users"), limit(50))).catch(() => {});

    const unsubSync = subscribeLocalFirstSyncStatus((status) => {
      setLocalSyncStatus(status);
    });

    const handleOnline = () => {
      if (loadHybridPrefs().mode !== 'local-offline') {
        forceCloudSyncNow()
          .then((ts) => {
            const next = { ...loadHybridPrefs(), lastSyncAt: ts };
            saveHybridPrefs(next);
            setHybridPrefs(next);
          })
          .catch(() => {});
      }
    };
    window.addEventListener('online', handleOnline);
    return () => {
      unsubSync();
      window.removeEventListener('online', handleOnline);
    };
  }, []);

  // Global Hybrid Desktop Accounting Keyboard Shortcuts (Ctrl+K, Alt+S, F1-F9)
  useEffect(() => {
    if (!hybridPrefs.shortcutsEnabled) return;
    const handleGlobalKeys = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey || e.altKey) && e.key.toLowerCase() === 'k') {
        e.preventDefault();
        setCommandPaletteOpen((prev) => !prev);
        return;
      }
      if (e.altKey && e.key.toLowerCase() === 's') {
        e.preventDefault();
        forceCloudSyncNow()
          .then((ts) => {
            const next = { ...loadHybridPrefs(), mode: 'hybrid-auto' as const, lastSyncAt: ts };
            saveHybridPrefs(next);
            setHybridPrefs(next);
            setOverviewToast(lang === 'ar' ? 'تمت المزامنة السحابية بنجاح' : 'Cloud sync completed');
            setTimeout(() => setOverviewToast(null), 2600);
          })
          .catch(() => {});
        return;
      }
      const target = e.target as HTMLElement | null;
      const isTyping =
        target &&
        (target.tagName === 'INPUT' ||
          target.tagName === 'TEXTAREA' ||
          target.tagName === 'SELECT' ||
          target.isContentEditable);
      if (isTyping && !e.key.startsWith('F')) return;

      if (e.key === 'F1' && (hasPermission('pos') || hasPermission('sales'))) {
        e.preventDefault();
        setView('sales');
      } else if (e.key === 'F2' && (hasPermission('pos') || hasPermission('sales'))) {
        e.preventDefault();
        setView('held_sales');
      } else if (e.key === 'F3' && hasPermission('purchases')) {
        e.preventDefault();
        setView('purchases');
      } else if (e.key === 'F4' && hasPermission('customers')) {
        e.preventDefault();
        setView('customers');
      } else if (e.key === 'F6' && hasPermission('accounts')) {
        e.preventDefault();
        setView('accounts');
      } else if (e.key === 'F7' && hasPermission('reports')) {
        e.preventDefault();
        setView('reports');
      } else if (e.key === 'F8' && hasPermission('suppliers')) {
        e.preventDefault();
        setView('suppliers');
      } else if (e.key === 'F9' && hasPermission('expenses')) {
        e.preventDefault();
        setView('expenses');
      }
    };
    window.addEventListener('keydown', handleGlobalKeys);
    return () => window.removeEventListener('keydown', handleGlobalKeys);
  }, [hybridPrefs.shortcutsEnabled, hasPermission, lang]);

  const commandPaletteItems = useMemo<CommandPaletteItem[]>(() => {
    const isAr = lang === 'ar';
    const items: CommandPaletteItem[] = [
      {
        id: 'nav-overview',
        label: isAr ? 'الصفحة الرئيسية' : 'Home Dashboard',
        category: isAr ? 'شاشة' : 'Module',
        onSelect: () => setView('overview'),
      },
    ];
    if (hasPermission('settings')) {
      items.push(
        {
          id: 'nav-hybrid',
          label: isAr ? 'النظام المحاسبي الهجين (سطح المكتب والمزامنة)' : 'Hybrid Desktop Accounting & Sync',
          category: isAr ? 'سطح المكتب' : 'Desktop',
          onSelect: () => setView('hybrid_desktop'),
        },
        {
          id: 'act-sync',
          label: isAr ? 'مزامنة البيانات المحلية مع السحابة الآن' : 'Force Cloud Sync Now',
          category: isAr ? 'إجراء' : 'Action',
          shortcut: 'Alt+S',
          onSelect: () => {
            forceCloudSyncNow()
              .then((ts) => {
                const next = { ...loadHybridPrefs(), mode: 'hybrid-auto' as const, lastSyncAt: ts };
                saveHybridPrefs(next);
                setHybridPrefs(next);
              })
              .catch(() => {});
          },
        }
      );
    }
    if (hasPermission('pos') || hasPermission('sales')) {
      items.push(
        {
          id: 'nav-sales',
          label: isAr ? 'شاشة المبيعات ونقطة البيع (POS)' : 'Sales & POS',
          category: isAr ? 'شاشة' : 'Module',
          shortcut: 'F1',
          onSelect: () => setView('sales'),
        },
        {
          id: 'nav-held',
          label: isAr ? 'حجوزات الفواتير (إكسل)' : 'Held Invoices',
          category: isAr ? 'شاشة' : 'Module',
          shortcut: 'F2',
          onSelect: () => setView('held_sales'),
        }
      );
    }
    if (hasPermission('purchases')) {
      items.push({
        id: 'nav-purchases',
        label: isAr ? 'إدارة المشتريات (إكسل)' : 'Purchases',
        category: isAr ? 'شاشة' : 'Module',
        shortcut: 'F3',
        onSelect: () => setView('purchases'),
      });
    }
    if (hasPermission('customers')) {
      items.push({
        id: 'nav-customers',
        label: isAr ? 'قسم العملاء (صفحات إكسل)' : 'Customers (Excel)',
        category: isAr ? 'شاشة' : 'Module',
        shortcut: 'F4',
        onSelect: () => setView('customers'),
      });
    }
    if (hasPermission('accounts')) {
      items.push({
        id: 'nav-accounts',
        label: isAr ? 'الحسابات المالية والخزينة' : 'Financial Accounts',
        category: isAr ? 'شاشة' : 'Module',
        shortcut: 'F6',
        onSelect: () => setView('accounts'),
      });
    }
    if (hasPermission('reports')) {
      items.push({
        id: 'nav-reports',
        label: isAr ? 'التقارير والطباعة PDF' : 'Reports & PDF',
        category: isAr ? 'شاشة' : 'Module',
        shortcut: 'F7',
        onSelect: () => setView('reports'),
      });
    }
    if (hasPermission('suppliers')) {
      items.push({
        id: 'nav-suppliers',
        label: isAr ? 'سجل الموردين (إكسل)' : 'Suppliers',
        category: isAr ? 'شاشة' : 'Module',
        shortcut: 'F8',
        onSelect: () => setView('suppliers'),
      });
    }
    if (hasPermission('expenses')) {
      items.push({
        id: 'nav-expenses',
        label: isAr ? 'المصروفات (إكسل)' : 'Expenses',
        category: isAr ? 'شاشة' : 'Module',
        shortcut: 'F9',
        onSelect: () => setView('expenses'),
      });
    }
    if (hasPermission('inventory')) {
      items.push({
        id: 'nav-inventory',
        label: isAr ? 'المخزن والأصناف' : 'Inventory & Items',
        category: isAr ? 'شاشة' : 'Module',
        onSelect: () => setView('inventory'),
      });
    }
    if (hasPermission('customers')) {
      customers.slice(0, 40).forEach((c) => {
        if (c.name) {
          items.push({
            id: `cust-${c.id}`,
            label: `${c.name}${c.phone ? ` (${c.phone})` : ''}`,
            category: isAr ? 'عميل' : 'Customer',
            onSelect: () => setView('customers'),
          });
        }
      });
    }
    if (hasPermission('inventory')) {
      products.slice(0, 40).forEach((p) => {
        if (p.name) {
          items.push({
            id: `prod-${p.id}`,
            label: `${p.name}${p.barcode ? ` · ${p.barcode}` : ''}`,
            category: isAr ? 'صنف' : 'Item',
            onSelect: () => setView('inventory'),
          });
        }
      });
    }
    return items;
  }, [lang, hasPermission, customers, products]);
  const filteredResults = useMemo(() => {
    if (!searchQuery) return [];
    const q = searchQuery.toLowerCase();
    
    // Search only collections permitted for this user
    const p = hasPermission('inventory')
      ? products.filter(item => item.name?.toLowerCase().includes(q) || item.barcode?.includes(q))
      : [];
    const c = hasPermission('customers')
      ? customers.filter(item => item.name?.toLowerCase().includes(q) || item.phone?.includes(q))
      : [];
    const s = hasPermission('suppliers')
      ? suppliers.filter(item => item.name?.toLowerCase().includes(q))
      : [];
    const i = (hasPermission('pos') || hasPermission('sales'))
      ? summary.recentInvoices.filter((item: any) => item.invoiceNo?.toString().includes(q))
      : [];

    return [
        ...p.map(x => ({ type: lang === 'ar' ? 'صنف' : 'Product', name: x.name, id: x.id, view: 'inventory' })),
        ...c.map(x => ({ type: lang === 'ar' ? 'عميل' : 'Customer', name: x.name, id: x.id, view: 'customers' })),
        ...s.map(x => ({ type: lang === 'ar' ? 'مورد' : 'Supplier', name: x.name, id: x.id, view: 'suppliers' })),
        ...i.map(x => ({ type: lang === 'ar' ? 'فاتورة' : 'Invoice', name: '#' + x.invoiceNo, id: x.id, view: 'sales' }))
    ];
  }, [searchQuery, products, customers, suppliers, summary.recentInvoices, hasPermission, lang]);

  useEffect(() => {
    const unsubSales = onSnapshot(collection(db, "sales"), (snapshot) => {
      const revenue = snapshot.docs.reduce((acc, doc) => {
        const data = doc.data();
        if (data.status === 'returned') return acc;
        return acc + (data.amount || data.total || 0);
      }, 0);
      const recent = snapshot.docs
        .map(doc => ({ id: doc.id, ...doc.data() }))
        .sort((a: any, b: any) => (b.createdAt?.seconds || 0) - (a.createdAt?.seconds || 0))
        .slice(0, 5);
      
      setSummary((prev: any) => ({ ...prev, revenue, recentInvoices: recent }));
    }, (err) => handleFirestoreError(err, OperationType.GET, "sales"));

    const unsubPurchases = onSnapshot(collection(db, "purchases"), (snapshot) => {
      const purchaseTotal = snapshot.docs.reduce((acc, doc) => acc + (doc.data().total || doc.data().amount || 0), 0);
      setSummary((prev: any) => ({ ...prev, purchaseTotal }));
    }, (err) => handleFirestoreError(err, OperationType.GET, "purchases"));

    const unsubGeneralExpenses = onSnapshot(collection(db, "expenses"), (snapshot) => {
      const generalTotal = snapshot.docs.reduce((acc, doc) => acc + (doc.data().amount || 0), 0);
      setSummary((prev: any) => ({ ...prev, generalTotal }));
    }, (err) => handleFirestoreError(err, OperationType.GET, "expenses"));

    const unsubUsers = onSnapshot(collection(db, "users"), (snapshot) => {
      setSummary((prev: any) => ({ ...prev, userCount: snapshot.size }));
    }, (err) => handleFirestoreError(err, OperationType.GET, "users"));

    const unsubSettings = onSnapshot(doc(db, "settings", "config"), (doc) => {
      if (doc.exists()) {
        const data = doc.data();
        setSummary((prev: any) => ({ 
           ...prev, 
           currency: data.currency || 'EGP',
           printers: data.printers || [],
           settings: data
        }));
      }
    }, (err) => handleFirestoreError(err, OperationType.GET, "settings/config"));

    const unsubProducts = onSnapshot(collection(db, "products"), (snapshot) => {
        setProducts(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    }, (err) => handleFirestoreError(err, OperationType.GET, "products"));

    const unsubCustomers = onSnapshot(collection(db, "customers"), (snapshot) => {
        setCustomers(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    }, (err) => handleFirestoreError(err, OperationType.GET, "customers"));

    const unsubSuppliers = onSnapshot(collection(db, "suppliers"), (snapshot) => {
        setSuppliers(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    }, (err) => handleFirestoreError(err, OperationType.GET, "suppliers"));

    const unsubHeldSales = onSnapshot(collection(db, "held_sales"), (snapshot) => {
        setHeldSalesCount(snapshot.size);
    });

    return () => { 
      unsubSales(); 
      unsubPurchases(); 
      unsubGeneralExpenses();
      unsubUsers(); 
      unsubSettings();
      unsubProducts();
      unsubCustomers();
      unsubSuppliers();
      unsubHeldSales();
    };
  }, []);

  const totalExpenses = useMemo(() => (summary?.purchaseTotal || 0) + (summary?.generalTotal || 0), [summary?.purchaseTotal, summary?.generalTotal]);

  const handlePrintReport = (printerId?: string) => {
    const allPrinters = summary?.printers || [];
    let printQueue: any[] = [];

    if (printerId) {
      const pc = allPrinters.find((p: any) => p.id === printerId);
      if (pc) printQueue.push(pc);
    } else {
      const printers = allPrinters.filter((p: any) => p.purpose === 'report');
      if (printers.length > 0) {
        printQueue = printers;
      } else {
        printQueue.push({ type: 'A4', showLogo: true, name: 'Default' });
      }
    }

    printQueue.forEach((pc: any, index: number) => {
      setTimeout(() => {
        const printWindow = window.open('', '_blank');
        if (!printWindow) return;

        printWindow.document.write(`
          <html dir="${lang === 'ar' ? 'rtl' : 'ltr'}">
            <head>
              <title>${lang === 'ar' ? 'تقرير ملخص النظام' : 'System Summary Report'} - ${pc.name}</title>
              <style>
                 body { font-family: sans-serif; padding: 20px; }
                 h1 { border-bottom: 2px solid #333; padding-bottom: 10px; }
                 .stat { margin: 10px 0; font-size: 18px; }
                 .bold { font-weight: bold; }
              </style>
            </head>
            <body>
              <div style="text-align: center; margin-bottom: 20px; border-bottom: 2px solid #333; padding-bottom: 10px;">
                <h1 style="border: none; margin-bottom: 5px;">${companyName || summary?.settings?.companyName || (lang === 'ar' ? 'اسم المتجر' : 'Store Name')}</h1>
                ${summary?.settings?.governorate ? `<p style="margin: 2px 0;">${summary.settings.governorate} - ${summary.settings.address || ''}</p>` : ''}
                ${summary?.settings?.phone ? `<p style="margin: 2px 0;">${lang === 'ar' ? 'هاتف' : 'Tel'}: ${summary.settings.phone}</p>` : ''}
              </div>
              <h2 style="text-align: center;">${lang === 'ar' ? 'تقرير ملخص النظام' : 'System Summary Report'}</h2>
              <p style="text-align: center; color: #666;">${new Date().toLocaleString()}</p>
              <div style="margin-top: 30px;">
                <div class="stat"><span class="bold">${t.stats[0].title}:</span> ${summary.revenue} ${summary.currency}</div>
                <div class="stat"><span class="bold">${t.stats[1].title}:</span> ${totalExpenses} ${summary.currency}</div>
                <div class="stat"><span class="bold">${lang === 'ar' ? 'صافي الربح' : 'Net Profit'}:</span> ${summary.revenue - totalExpenses} ${summary.currency}</div>
                <div class="stat"><span class="bold">${t.stats[2].title}:</span> ${summary.userCount}</div>
              </div>
              <script>window.onload = () => { window.print(); setTimeout(() => window.close(), 500); };</script>
            </body>
          </html>
        `);
        printWindow.document.close();
      }, index * 1000);
    });
  };

  const effectiveBackgroundImage = userSettings?.backgroundImage || backgroundImage;
  const bgModeClass =
    userSettings?.background === 'dark'
      ? 'bg-slate-900'
      : userSettings?.background === 'minimal'
        ? 'bg-white'
        : 'bg-gradient-to-br from-[#ECF7F3] via-[#F2F7FC] to-[#E5F2EE]';
  const currentRoleDef = getRoleDefinition(systemUser?.role);

  return (
    <div className={`min-h-screen ${effectiveBackgroundImage ? '' : bgModeClass} font-sans ${dir === 'rtl' ? 'text-right' : 'text-left'}`} dir={dir} style={effectiveBackgroundImage ? { backgroundImage: `url(${effectiveBackgroundImage})`, backgroundSize: 'cover', backgroundPosition: 'center', backgroundAttachment: 'fixed' } : {}}>
      <header className="sticky top-0 z-50 bg-white/90 backdrop-blur-xl border-b border-teal-100/80 px-3 sm:px-5 py-2.5 sm:py-3 shadow-[0_2px_12px_rgba(15,118,110,0.06)]">
        <div className={`${view === 'sales' || hybridPrefs.desktopWideLayout ? 'max-w-full' : 'max-w-[1600px]'} mx-auto flex items-center justify-between gap-2 sm:gap-3`}>
          <div className="flex items-center gap-2.5 sm:gap-4 min-w-0 flex-1">
            <button
              type="button"
              onClick={() => setMobileDrawerOpen(true)}
              aria-label={lang === 'ar' ? 'فتح القائمة الرئيسية' : 'Open menu'}
              className="lg:hidden min-w-[44px] min-h-[44px] rounded-xl bg-teal-50 hover:bg-teal-100 text-teal-800 flex items-center justify-center shrink-0 active:scale-95 transition-transform"
            >
              <Menu size={20} />
            </button>
            <button 
              onClick={() => setView('overview')}
              className="flex items-center gap-2 sm:gap-3 transition-transform active:scale-95 shrink-0 min-w-0"
            >
              {logo && !logoError ? (
                <img 
                  src={getLogoSrc(logo, logoTimestamp)} 
                  alt="Logo" 
                  referrerPolicy="no-referrer"
                  className="h-10 sm:h-12 lg:h-14 max-w-[130px] sm:max-w-[190px] w-auto object-contain rounded-xl filter drop-shadow-md" 
                  onError={() => setLogoError(true)}
                />
              ) : (
                <div className="w-10 h-10 sm:w-12 sm:h-12 lg:w-14 lg:h-14 bg-gradient-to-br from-teal-600 to-emerald-600 rounded-2xl flex items-center justify-center text-white shadow-teal-200/70 shadow-lg shrink-0">
                  <Building2 size={22} />
                </div>
              )}
              <span className="font-bold text-base sm:text-lg lg:text-xl tracking-tight text-slate-900 hidden sm:block whitespace-nowrap">{companyName || t.title}</span>
            </button>
            <nav className="hidden lg:flex items-center gap-2 text-xs font-extrabold">
              <button 
                onClick={() => setView('overview')}
                className={`px-3 py-1.5 rounded-lg whitespace-nowrap transition-colors ${view === 'overview' ? 'bg-teal-600 text-white' : 'text-teal-800 hover:bg-teal-50'}`}
              >
                {t.home}
              </button>
              {(hasPermission('pos') || hasPermission('sales')) && (
                <>
                  <button 
                    onClick={() => setView('sales')}
                    className={`px-3 py-1.5 rounded-lg whitespace-nowrap transition-colors ${view === 'sales' ? 'bg-emerald-600 text-white' : 'text-emerald-700 hover:bg-emerald-50'}`}
                  >
                    {t.sales}
                  </button>
                  <button 
                    onClick={() => setView('held_sales')}
                    className={`px-3 py-1.5 rounded-lg whitespace-nowrap transition-colors flex items-center gap-1.5 ${view === 'held_sales' ? 'bg-amber-500 text-white' : 'text-amber-700 hover:bg-amber-50'}`}
                  >
                    <Clock size={13} />
                    <span>{lang === 'ar' ? 'الحجوزات' : 'Held'}</span>
                    {heldSalesCount > 0 && (
                      <span className={`font-mono tabular-nums text-[11px] font-black ${view === 'held_sales' ? 'text-white' : 'text-amber-700'}`}>
                        ({heldSalesCount})
                      </span>
                    )}
                  </button>
                </>
              )}
              {hasPermission('reports') && (
                <button 
                  onClick={() => setView('reports')}
                  className={`px-3 py-1.5 rounded-lg whitespace-nowrap transition-colors ${view === 'reports' ? 'bg-indigo-600 text-white' : 'text-indigo-700 hover:bg-indigo-50'}`}
                >
                  {lang === 'ar' ? 'التقارير' : 'Reports'}
                </button>
              )}
            </nav>
          </div>

          <div className="flex items-center gap-2 sm:gap-2.5 shrink-0">
            <button
              type="button"
              onClick={() => setCommandPaletteOpen(true)}
              className="hidden xl:inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg border border-slate-200 bg-slate-50 hover:bg-slate-100 text-xs font-bold text-slate-600 whitespace-nowrap shrink-0 transition-colors"
              title={lang === 'ar' ? 'لوحة الأوامر السريعة (Ctrl+K)' : 'Quick Command Launcher (Ctrl+K)'}
            >
              <Command size={13} />
              <span className="font-mono text-[11px]">Ctrl+K</span>
            </button>
            <div className="hidden md:block">
              <PWAInstallButton lang={lang} compact showDesktopFallback />
            </div>
            <button
              onClick={() => setView('my_settings')}
              className={`flex items-center gap-2.5 px-3 py-1.5 rounded-xl border transition-all active:scale-95 ${view === 'my_settings' ? 'bg-indigo-50 border-indigo-200 ring-2 ring-indigo-100' : 'bg-slate-50 border-slate-100 hover:border-indigo-200 hover:bg-indigo-50/40'}`}
              title={lang === 'ar' ? 'إعداداتي الخاصة للنظام' : 'My Personal System Settings'}
            >
              <div className="text-right hidden sm:block">
                <p className="text-[10px] font-black text-indigo-600 uppercase tracking-wider leading-none mb-1">{getRoleLabel(systemUser?.role, lang)}</p>
                <p className="text-xs font-bold text-slate-700 leading-none">{systemUser?.fullName || systemUser?.username || user?.displayName?.split(' ')[0] || 'User'}</p>
              </div>
              {user?.photoURL ? (
                <img src={user.photoURL} alt="User" className="w-8 h-8 rounded-lg border-2 border-white shadow-sm" />
              ) : (
                <div className={`w-8 h-8 rounded-lg ${currentRoleDef.badgeClass} text-white flex items-center justify-center text-xs font-black shadow-sm`}>
                  {(systemUser?.fullName || systemUser?.username || user?.displayName || 'U').charAt(0).toUpperCase()}
                </div>
              )}
              <Settings2 size={15} className="text-slate-400 hidden md:block" />
            </button>
            <button 
              onClick={onLogout}
              className="p-2.5 text-slate-400 hover:text-red-500 hover:bg-red-50 rounded-xl transition-all"
              title={t.logout}
            >
              <LogOut size={20} />
            </button>
          </div>
        </div>
      </header>

      <div className="flex items-start min-h-[calc(100dvh-69px)] xl:min-h-[calc(100dvh-73px)]">
        <MainSidebar
          lang={lang}
          currentView={view}
          onNavigate={(v) => setView(v)}
          hasPermission={hasPermission}
          collapsed={sidebarCollapsed}
          onToggleCollapse={toggleSidebarCollapse}
          heldSalesCount={heldSalesCount}
          customersCount={customers.length}
          suppliersCount={suppliers.length}
          productsCount={products.length}
          onLogout={onLogout}
        />

        <div className={`flex-1 min-w-0 ${view === 'sales' || hybridPrefs.desktopWideLayout ? 'max-w-full px-3 sm:px-5 py-4 sm:py-5' : 'max-w-[1600px] px-3 sm:px-6 py-5 sm:py-8'} mx-auto flex flex-col xl:flex-row gap-6 xl:gap-8 items-start pb-24 lg:pb-8`}>
          <main className="flex-1 space-y-6 sm:space-y-10 w-full min-w-0">
          {view === 'overview' ? (
            <div className="animate-in fade-in-0 zoom-in-95 duration-700">
              {/* Luminous Mint-Teal Hero Banner with High-Contrast Dark Typography & Enlarged Logo */}
              <div
                className="relative overflow-hidden rounded-3xl sm:rounded-[2.5rem] bg-[#E3F6EF] px-5 py-7 sm:px-10 sm:py-12 md:px-12 md:py-14 text-[#0F2933] shadow-xl shadow-teal-900/10 mb-6 sm:mb-10 border border-[#BCE5D6]"
                style={{ background: 'linear-gradient(135deg, #DCF4EC 0%, #F1FBF8 52%, #D7EFE7 100%)' }}
              >
                <div className="relative z-10 grid md:grid-cols-12 items-center gap-6 md:gap-10">
                  <div className="md:col-span-6 space-y-4 sm:space-y-5">
                    <div className="flex flex-wrap items-center gap-2 text-xs sm:text-sm font-extrabold text-[#0F766E]">
                      <Zap size={16} className="text-amber-500 shrink-0" />
                      <span>{lang === 'ar' ? 'نظام إدارة متكامل' : 'Integrated ERP Platform'}</span>
                      <span aria-hidden="true" className="text-[#0F766E]/50">·</span>
                      <span className="text-[#0369A1]">{lang === 'ar' ? 'لوحة التحكم الرئيسية' : 'Executive Dashboard'}</span>
                    </div>
                    
                    <h1 className="text-2xl sm:text-4xl lg:text-5xl xl:text-6xl font-black leading-[1.18] tracking-tight text-[#0B252C]">
                      {lang === 'ar' ? 'أهلاً بك في' : 'Welcome to'} <br/>
                      <span className="text-[#047857]">
                        {companyName || "SAM ERP"}
                      </span>
                    </h1>
                    
                    <p className="text-sm sm:text-base lg:text-lg font-bold text-[#1E464A] max-w-lg leading-relaxed">
                      {localStorage.getItem('system_slogan') || summary?.settings?.slogan || (lang === 'ar' ? 'حلول ذكية لإدارة أعمالك بكل سهولة وأمان' : 'Smart solutions to manage your business with ease and security')}
                    </p>

                    <div className="flex flex-wrap gap-3 pt-1 sm:pt-2">
                      {(hasPermission('pos') || hasPermission('sales')) && (
                        <button 
                          onClick={() => setView('sales')}
                          className="flex-1 sm:flex-none min-h-[44px] bg-[#059669] hover:bg-[#047857] text-white px-5 sm:px-7 py-3 sm:py-3.5 rounded-2xl font-extrabold transition-all active:scale-95 shadow-lg shadow-emerald-900/20 flex items-center justify-center gap-2.5 whitespace-nowrap"
                        >
                          <ShoppingCart size={20} />
                          {t.sales}
                        </button>
                      )}
                      {hasPermission('reports') && (
                        <button 
                          onClick={() => setView('reports')}
                          className="flex-1 sm:flex-none min-h-[44px] bg-[#2563EB] hover:bg-[#1D4ED8] text-white px-5 sm:px-7 py-3 sm:py-3.5 rounded-2xl font-extrabold transition-all active:scale-95 shadow-lg shadow-blue-900/20 flex items-center justify-center gap-2.5 whitespace-nowrap"
                        >
                          <BarChart3 size={20} />
                          {lang === 'ar' ? 'عرض التقارير' : 'View Reports'}
                        </button>
                      )}
                    </div>
                  </div>
                  
                  <div className="md:col-span-6 flex justify-center md:justify-end">
                    <motion.div 
                      key={view}
                      initial={{ opacity: 0, scale: 0.94 }}
                      animate={{ opacity: 1, scale: 1 }}
                      onClick={() => canEditCompanyLogo && setShowLogoModal(true)}
                      className={`group relative w-full max-w-[230px] sm:max-w-[330px] md:max-w-[380px] lg:max-w-[430px] xl:max-w-[490px] aspect-square bg-white rounded-3xl sm:rounded-[2.5rem] border-2 border-[#BDE5D7] p-4 sm:p-5 flex flex-col items-center justify-center shadow-2xl shadow-teal-900/10 transition-all ${canEditCompanyLogo ? 'cursor-pointer hover:border-[#059669] hover:shadow-emerald-900/15' : ''}`}
                    >
                       {logo && !logoError ? (
                         <img
                           src={getLogoSrc(logo, logoTimestamp)}
                           alt="Logo"
                           referrerPolicy="no-referrer"
                           onError={() => setLogoError(true)}
                           className="w-[92%] h-[92%] max-h-[86%] object-contain drop-shadow-md transition-transform duration-300 group-hover:scale-105"
                         />
                       ) : (
                         <div className="flex flex-col items-center gap-4 text-center">
                           <Building2 size={120} className="text-[#0F766E]/35 transition-transform duration-300 group-hover:scale-105" />
                           {canEditCompanyLogo && (
                             <span className="text-sm font-bold text-[#0F766E]">
                               {lang === 'ar' ? 'اضغط لإضافة شعار الشركة' : 'Click to add company logo'}
                             </span>
                           )}
                         </div>
                       )}

                       {canEditCompanyLogo && (
                         <button
                           type="button"
                           onClick={(e) => {
                             e.stopPropagation();
                             setShowLogoModal(true);
                           }}
                           className="mt-3 md:mt-0 md:absolute md:bottom-4 inline-flex items-center gap-2 px-4 py-2 rounded-xl bg-[#0F766E] hover:bg-[#115E59] text-white text-xs font-black shadow-lg transition-all active:scale-95"
                         >
                           <UploadIcon size={14} />
                           {logo && !logoError
                             ? (lang === 'ar' ? 'تغيير شعار الشركة' : 'Change Logo')
                             : (lang === 'ar' ? 'رفع شعار الشركة' : 'Upload Logo')}
                         </button>
                       )}
                    </motion.div>
                  </div>
                </div>
              </div>

              {/* Mobile & Tablet Quick KPIs Strip (shown below Hero on < xl screens, filtered by permissions) */}
              {(() => {
                const mobileKpis = [
                  { visible: hasPermission('pos') || hasPermission('sales') || hasPermission('reports'), label: lang === 'ar' ? 'فواتير حديثة' : 'Recent Sales', value: summary.recentInvoices?.length || 0, icon: <FileText size={18} />, iconCls: 'bg-violet-50 text-violet-600' },
                  { visible: hasPermission('inventory'), label: lang === 'ar' ? 'الأصناف' : 'Products', value: products.length, icon: <Package size={18} />, iconCls: 'bg-emerald-50 text-emerald-600' },
                  { visible: hasPermission('customers'), label: lang === 'ar' ? 'العملاء' : 'Customers', value: customers.length, icon: <UsersIcon size={18} />, iconCls: 'bg-sky-50 text-sky-600' },
                  { visible: hasPermission('pos') || hasPermission('sales'), label: lang === 'ar' ? 'الحجوزات' : 'Held', value: heldSalesCount, icon: <Clock size={18} />, iconCls: 'bg-amber-50 text-amber-600' },
                ].filter(k => k.visible);
                if (mobileKpis.length === 0) return null;
                return (
                  <div className="grid grid-cols-2 sm:grid-cols-4 xl:hidden gap-3 mb-6">
                    {mobileKpis.map((kpi) => (
                      <div key={kpi.label} className="bg-white rounded-2xl border border-teal-100/80 p-3.5 shadow-sm flex items-center gap-3 min-w-0">
                        <div className={`w-10 h-10 rounded-xl ${kpi.iconCls} flex items-center justify-center shrink-0`}>
                          {kpi.icon}
                        </div>
                        <div className="min-w-0">
                          <p className="text-[11px] font-bold text-slate-500 truncate">{kpi.label}</p>
                          <p className="text-lg font-black font-mono tabular-nums text-slate-900 leading-tight">{kpi.value.toLocaleString()}</p>
                        </div>
                      </div>
                    ))}
                  </div>
                );
              })()}

              {(() => {
                const canSeeInvoices = hasPermission('pos') || hasPermission('sales') || hasPermission('reports');
                const canEditSales = hasPermission('pos') || hasPermission('sales');
                const canUseFinder = hasPermission('inventory') || hasPermission('customers') || hasPermission('suppliers') || canEditSales;
                const homeShortcuts = [
                  { visible: canEditSales, icon: <PlusCircle />, label: t.sales, view: 'sales', iconBg: 'bg-emerald-600', cardCls: 'bg-emerald-50 border-emerald-200 hover:bg-emerald-100 text-emerald-950' },
                  { visible: hasPermission('purchases'), icon: <ShoppingCart />, label: lang === 'ar' ? 'إدارة المشتريات' : 'Purchases', view: 'purchases', iconBg: 'bg-amber-600', cardCls: 'bg-amber-50 border-amber-200 hover:bg-amber-100 text-amber-950' },
                  { visible: hasPermission('customers'), icon: <UsersIcon />, label: lang === 'ar' ? 'قسم العملاء' : 'Customers', view: 'customers', iconBg: 'bg-sky-600', cardCls: 'bg-sky-50 border-sky-200 hover:bg-sky-100 text-sky-950' },
                  { visible: hasPermission('suppliers'), icon: <Building2 />, label: lang === 'ar' ? 'قسم الموردين' : 'Suppliers', view: 'suppliers', iconBg: 'bg-orange-600', cardCls: 'bg-orange-50 border-orange-200 hover:bg-orange-100 text-orange-950' },
                  { visible: canEditSales, icon: <Clock />, label: `${lang === 'ar' ? 'حجوزات الفواتير' : 'Held Invoices'}${heldSalesCount > 0 ? ` (${heldSalesCount})` : ''}`, view: 'held_sales', iconBg: 'bg-yellow-500', cardCls: 'bg-yellow-50 border-yellow-200 hover:bg-yellow-100 text-yellow-950' },
                  { visible: hasPermission('reports'), icon: <BarChart3 />, label: lang === 'ar' ? 'التقارير و PDF' : 'Reports & PDF', view: 'reports', iconBg: 'bg-indigo-600', cardCls: 'bg-indigo-50 border-indigo-200 hover:bg-indigo-100 text-indigo-950' },
                  { visible: hasPermission('inventory'), icon: <Package />, label: t.inventory, view: 'inventory', iconBg: 'bg-teal-600', cardCls: 'bg-teal-50 border-teal-200 hover:bg-teal-100 text-teal-950' },
                  { visible: hasPermission('categories'), icon: <Tag />, label: t.categories, view: 'categories', iconBg: 'bg-violet-600', cardCls: 'bg-violet-50 border-violet-200 hover:bg-violet-100 text-violet-950' },
                  { visible: hasPermission('warehouses'), icon: <Warehouse />, label: t.warehouses, view: 'warehouses', iconBg: 'bg-cyan-600', cardCls: 'bg-cyan-50 border-cyan-200 hover:bg-cyan-100 text-cyan-950' },
                  { visible: hasPermission('transfers'), icon: <ArrowLeftRight />, label: lang === 'ar' ? 'تحويلات المخزون' : 'Stock Transfers', view: 'transfers', iconBg: 'bg-blue-600', cardCls: 'bg-blue-50 border-blue-200 hover:bg-blue-100 text-blue-950' },
                  { visible: hasPermission('accounts'), icon: <BookOpen />, label: lang === 'ar' ? 'الحسابات المالية' : 'Accounts', view: 'accounts', iconBg: 'bg-[#107c41]', cardCls: 'bg-emerald-50 border-emerald-200 hover:bg-emerald-100 text-emerald-950' },
                  { visible: hasPermission('expenses'), icon: <Receipt />, label: lang === 'ar' ? 'المصروفات' : 'Expenses', view: 'expenses', iconBg: 'bg-rose-600', cardCls: 'bg-rose-50 border-rose-200 hover:bg-rose-100 text-rose-950' },
                  { visible: hasPermission('safes'), icon: <Wallet />, label: t.safes, view: 'safes', iconBg: 'bg-pink-600', cardCls: 'bg-pink-50 border-pink-200 hover:bg-pink-100 text-pink-950' },
                  { visible: hasPermission('users'), icon: <UsersIcon />, label: t.users, view: 'users', iconBg: 'bg-purple-600', cardCls: 'bg-purple-50 border-purple-200 hover:bg-purple-100 text-purple-950' },
                  { visible: hasPermission('settings'), icon: <Settings />, label: t.settings, view: 'settings', iconBg: 'bg-slate-800', cardCls: 'bg-slate-100 border-slate-300 hover:bg-slate-200 text-slate-900' },
                ].filter(item => item.visible);

                return (
                  <div className={`grid ${canSeeInvoices ? 'lg:grid-cols-3' : 'lg:grid-cols-1'} gap-8`}>
                    {/* Recent Invoices Section */}
                    {canSeeInvoices && (
                      <div className="lg:col-span-2">
                        <div className="flex items-center justify-between mb-6 px-2">
                          <h2 className="text-2xl font-black text-teal-950 tracking-tight flex items-center gap-3">
                             <div className="w-2 h-8 bg-gradient-to-b from-emerald-500 to-teal-700 rounded-full"></div>
                             {t.invoices}
                          </h2>
                          {hasPermission('reports') && (
                            <button 
                              onClick={() => setView('reports')}
                              className="px-4 py-1.5 rounded-xl bg-teal-600 hover:bg-teal-700 text-white text-xs font-extrabold transition-colors shadow-sm"
                            >
                              {lang === 'ar' ? 'عرض الكل' : 'View All'}
                            </button>
                          )}
                        </div>
                        
                        <Card className="border-none shadow-[0_20px_50px_rgba(0,0,0,0.04)] rounded-3xl sm:rounded-[2.5rem] overflow-hidden">
                          <div className="overflow-x-auto">
                            <table className="w-full">
                              <thead>
                                <tr className="bg-slate-50/50">
                                  <th className="px-3 sm:px-6 py-4 sm:py-5 text-start text-[11px] font-black text-slate-400 uppercase tracking-widest leading-none whitespace-nowrap">{t.invoiceTable[0]}</th>
                                  <th className="px-3 sm:px-6 py-4 sm:py-5 text-start text-[11px] font-black text-slate-400 uppercase tracking-widest leading-none whitespace-nowrap">{t.invoiceTable[3]}</th>
                                  <th className="px-3 sm:px-6 py-4 sm:py-5 text-start text-[11px] font-black text-slate-400 uppercase tracking-widest leading-none whitespace-nowrap">{t.invoiceTable[4]}</th>
                                  <th className="px-3 sm:px-6 py-4 sm:py-5 text-center text-[11px] font-black text-slate-400 uppercase tracking-widest leading-none whitespace-nowrap">{t.actions}</th>
                                </tr>
                              </thead>
                              <tbody className="divide-y divide-slate-50/50">
                                {summary?.recentInvoices?.map((inv: any) => (
                                  <tr key={inv.id} className="hover:bg-slate-50/30 transition-colors group">
                                    <td className="px-3 sm:px-6 py-3.5 sm:py-5 whitespace-nowrap">
                                      <div className="flex flex-col">
                                        <span className="font-mono font-black text-emerald-600">#{inv.invoiceNo}</span>
                                        <span className="text-[10px] text-slate-400 font-bold">{inv.createdAt?.seconds ? new Date(inv.createdAt.seconds * 1000).toLocaleDateString() : ''}</span>
                                      </div>
                                    </td>
                                    <td className="px-3 sm:px-6 py-3.5 sm:py-5 whitespace-nowrap">
                                      <span className={`inline-flex items-center gap-1.5 px-3 py-1 rounded-full text-[10px] font-bold uppercase tracking-wider ${inv.status === 'returned' ? 'bg-rose-50 text-rose-600' : 'bg-emerald-50 text-emerald-600'}`}>
                                        <div className={`w-1 h-1 rounded-full ${inv.status === 'returned' ? 'bg-rose-500' : 'bg-emerald-500'}`}></div>
                                        {inv.status === 'returned' ? (lang === 'ar' ? 'مرتجع' : 'Returned') : (lang === 'ar' ? 'مكتمل' : 'Paid')}
                                      </span>
                                    </td>
                                    <td className="px-3 sm:px-6 py-3.5 sm:py-5 whitespace-nowrap">
                                      <div className="text-start">
                                        <span className={`text-base sm:text-lg font-black font-mono tabular-nums tracking-tight ${inv.status === 'returned' ? 'text-slate-300 line-through' : 'text-slate-900'}`}>
                                          {(inv.amount || inv.total || 0).toLocaleString()}
                                        </span>
                                        <span className="text-[10px] text-slate-400 mx-1 font-bold">{summary?.currency}</span>
                                      </div>
                                    </td>
                                    <td className="px-3 sm:px-6 py-3.5 sm:py-5">
                                      <div className="flex justify-center items-center gap-1">
                                        {canEditSales && inv.status !== 'returned' && (
                                          <button
                                            type="button"
                                            onClick={() => {
                                              setSaleToEditFromOverview(inv);
                                              setView('sales');
                                            }}
                                            title={lang === 'ar' ? 'تعديل الفاتورة' : 'Edit Invoice'}
                                            className="min-w-[36px] min-h-[36px] p-2 text-blue-600 bg-blue-50/70 hover:bg-blue-100 rounded-lg transition-all flex items-center justify-center"
                                          >
                                            <Edit2 size={15}/>
                                          </button>
                                        )}
                                        <button
                                          type="button"
                                          onClick={() => {
                                            setOverviewPreviewInvoice(buildPreviewInvoiceFromSale(inv, customers, lang));
                                            setOverviewPreviewFormat("80mm");
                                            setOverviewPreviewShowSend(false);
                                          }}
                                          title={lang === 'ar' ? 'معاينة وطباعة 80 مم' : 'Preview 80mm'}
                                          className="min-w-[36px] min-h-[36px] p-2 text-emerald-600 bg-emerald-50/70 hover:bg-emerald-100 rounded-lg transition-all flex items-center justify-center"
                                        >
                                          <Receipt size={15}/>
                                        </button>
                                        <button
                                          type="button"
                                          onClick={() => {
                                            setOverviewPreviewInvoice(buildPreviewInvoiceFromSale(inv, customers, lang));
                                            setOverviewPreviewFormat("a4");
                                            setOverviewPreviewShowSend(false);
                                          }}
                                          title={lang === 'ar' ? 'معاينة A4 وتحميل PDF' : 'Preview A4 & PDF'}
                                          className="min-w-[36px] min-h-[36px] p-2 text-indigo-600 bg-indigo-50/70 hover:bg-indigo-100 rounded-lg transition-all flex items-center justify-center"
                                        >
                                          <FileText size={15}/>
                                        </button>
                                        <button
                                          type="button"
                                          onClick={() => {
                                            setOverviewPreviewInvoice(buildPreviewInvoiceFromSale(inv, customers, lang));
                                            setOverviewPreviewFormat("a4");
                                            setOverviewPreviewShowSend(true);
                                          }}
                                          title={lang === 'ar' ? 'إرسال للعميل' : 'Send to Customer'}
                                          className="min-w-[36px] min-h-[36px] p-2 text-sky-600 bg-sky-50/70 hover:bg-sky-100 rounded-lg transition-all flex items-center justify-center"
                                        >
                                          <Send size={15}/>
                                        </button>
                                        {canEditSales && (
                                          <button
                                            type="button"
                                            onClick={() => setOverviewSaleToDelete(inv)}
                                            title={lang === 'ar' ? 'مسح الفاتورة واسترجاع الأصناف للمخزون' : 'Delete & Restore Stock'}
                                            className="min-w-[36px] min-h-[36px] p-2 text-rose-500 bg-rose-50/70 hover:bg-rose-100 rounded-lg transition-all flex items-center justify-center"
                                          >
                                            <Trash2 size={15}/>
                                          </button>
                                        )}
                                      </div>
                                    </td>
                                  </tr>
                                ))}
                              </tbody>
                            </table>
                          </div>
                        </Card>
                      </div>
                    )}

                    {/* Search & Shortcuts Section */}
                    <div className="space-y-6">
                      {canUseFinder && (
                        <>
                          <h2 className="text-2xl font-black text-teal-950 tracking-tight px-2 flex items-center gap-3">
                            <Search size={24} className="text-teal-600" />
                            {lang === 'ar' ? 'البحث الذكي' : 'Smart Finder'}
                          </h2>
                          <Card className="border border-teal-100 shadow-[0_20px_50px_rgba(15,118,110,0.06)] rounded-[2.5rem] p-6 relative overflow-hidden">
                            <div className="absolute top-0 right-0 w-32 h-32 bg-emerald-100/60 rounded-full blur-3xl -translate-y-16 translate-x-16"></div>
                            <div className="relative group">
                              <Search className="absolute left-4 top-1/2 -translate-y-1/2 text-teal-500 transition-colors group-focus-within:text-emerald-600" size={18}/>
                              <input 
                                 className="w-full pl-11 pr-4 py-4 rounded-2xl text-sm bg-teal-50/40 border border-teal-100 text-teal-950 placeholder:text-teal-600/60 focus:ring-2 focus:ring-teal-200 outline-none transition-all font-bold"
                                 placeholder={lang === 'ar' ? 'ابحث عن أي شيء...' : 'Search for anything...'}
                                 value={searchQuery}
                                 onChange={(e) => setSearchQuery(e.target.value)}
                              />
                              {filteredResults.length > 0 && (
                                <div className="absolute top-full mt-2 left-0 w-full bg-white border border-teal-100 rounded-2xl shadow-2xl z-50 p-2 max-h-80 overflow-y-auto animate-in fade-in slide-in-from-top-2">
                                   {filteredResults.map((res: any) => (
                                      <div key={res.id} onClick={() => { setView(res.view as any); setSearchQuery(""); }} className="p-3 hover:bg-emerald-50 cursor-pointer text-sm rounded-xl flex justify-between items-center group transition-colors">
                                         <div className="flex items-center gap-3">
                                           <div className="w-8 h-8 rounded-lg bg-emerald-50 text-emerald-600 flex items-center justify-center"><Box size={14}/></div>
                                           <span className="font-bold text-slate-800 group-hover:text-emerald-700">{res.name}</span>
                                         </div>
                                         <span className="text-[10px] font-extrabold text-teal-700">{res.type}</span>
                                      </div>
                                   ))}
                                </div>
                              )}
                            </div>
                          </Card>
                        </>
                      )}

                      {homeShortcuts.length > 0 ? (
                        <div className={`grid ${canSeeInvoices ? 'grid-cols-2 sm:grid-cols-3 xl:grid-cols-2' : 'grid-cols-2 sm:grid-cols-3 lg:grid-cols-4'} gap-3.5`}>
                          {homeShortcuts.map((item) => (
                            <button 
                              key={item.view}
                              type="button"
                              onClick={() => setView(item.view as any)}
                              className={`flex flex-col items-center justify-center gap-2.5 p-5 rounded-[1.75rem] border transition-all group shadow-sm active:scale-[0.98] ${item.cardCls}`}
                            >
                              <div className={`p-3 rounded-2xl ${item.iconBg} text-white shadow-md transition-transform group-hover:scale-110`}>{item.icon}</div>
                              <span className="text-xs font-extrabold tracking-tight text-center">{item.label}</span>
                            </button>
                          ))}
                        </div>
                      ) : (
                        <Card className="p-8 rounded-3xl border border-amber-200 bg-amber-50/70 text-center space-y-2">
                          <Lock size={28} className="mx-auto text-amber-600" />
                          <h3 className="text-base font-black text-amber-950">
                            {lang === 'ar' ? 'لا توجد قوائم متاحة لحسابك حالياً' : 'No menus are assigned to your account'}
                          </h3>
                          <p className="text-xs font-bold text-amber-800">
                            {lang === 'ar'
                              ? 'برجاء التواصل مع المدير لتحديد الصلاحيات المطلوبة لحسابك.'
                              : 'Please contact the administrator to assign permissions to your account.'}
                          </p>
                        </Card>
                      )}
                    </div>
                  </div>
                );
              })()}
            </div>
          ) : view === 'my_settings' ? (
            <UserSettingsPanel
              lang={lang}
              currentUser={systemUser}
              allowUserSwitching={systemUser?.role === 'admin'}
              onSettingsSaved={(saved) => {
                onUserSettingsSaved(saved);
                if (saved.userId === systemUser?.id) {
                  setLang(saved.language);
                  setAccentColor(saved.accentColor);
                }
              }}
              onError={(err, op, path) =>
                handleFirestoreError(err, op === "write" ? OperationType.WRITE : OperationType.GET, path)
              }
            />
          ) : !canAccessView(view) ? (
            <Card className="p-10 rounded-3xl border border-amber-200 bg-amber-50/70 text-center space-y-4 max-w-lg mx-auto my-8">
              <div className="w-14 h-14 rounded-2xl bg-amber-100 text-amber-700 flex items-center justify-center mx-auto">
                <Lock size={28} />
              </div>
              <div className="space-y-1.5">
                <h3 className="text-lg font-black text-amber-950">
                  {lang === 'ar' ? 'ليس لديك صلاحية للوصول إلى هذا القسم' : 'Access Restricted'}
                </h3>
                <p className="text-xs font-bold text-amber-800 leading-relaxed">
                  {lang === 'ar'
                    ? 'هذا القسم غير متاح لحسابك حالياً. تواصل مع المدير العام لمنحك الصلاحية المطلوبة.'
                    : 'This section is not enabled for your account. Contact the administrator for access.'}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setView('overview')}
                className="px-6 py-2.5 rounded-xl bg-teal-600 hover:bg-teal-700 text-white text-xs font-black transition-all shadow-sm"
              >
                {lang === 'ar' ? 'العودة للرئيسية' : 'Back to Home'}
              </button>
            </Card>
          ) : view === 'users' ? (
            <UserManagement lang={lang} currentUser={systemUser} />
          ) : view === 'sales' ? (
            <SalesView 
              lang={lang} 
              currency={summary?.currency} 
              initialHeldSale={heldSaleToResume} 
              onClearResume={() => setHeldSaleToResume(null)}
              initialEditSale={saleToEditFromOverview}
              onClearEdit={() => setSaleToEditFromOverview(null)}
              onOpenHeldSales={() => setView('held_sales')}
              logo={logo}
              logoTimestamp={logoTimestamp}
              companyName={companyName}
              systemUser={systemUser}
              userSettings={userSettings}
            />
          ) : view === 'held_sales' ? (
            <HeldInvoicesSection
              lang={lang}
              currency={summary?.currency}
              logo={logo}
              logoTimestamp={logoTimestamp}
              companyName={companyName}
              onResume={(sale) => {
                setHeldSaleToResume(sale);
                setView('sales');
              }}
              onNewSale={() => setView('sales')}
              onError={(err, path) => handleFirestoreError(err, OperationType.WRITE, path)}
            />
          ) : view === 'reports' ? (
            <ReportsCenter
              lang={lang}
              currency={summary?.currency}
              logo={logo}
              logoTimestamp={logoTimestamp}
              companyName={companyName}
              defaultPeriod={userSettings?.defaultReportPeriod}
            />
          ) : view === 'purchases' ? (
            <PurchasesView lang={lang} currency={summary?.currency} />
          ) : view === 'suppliers' ? (
            <SuppliersView lang={lang} currency={summary?.currency} />
          ) : view === 'customers' ? (
            <CustomersView lang={lang} currency={summary?.currency} />
          ) : view === 'inventory' ? (
            <InventoryView lang={lang} />
          ) : view === 'expenses' ? (
            <ExpensesView lang={lang} currency={summary?.currency} />
          ) : view === 'accounts' ? (
            <AccountsView lang={lang} currency={summary?.currency} companyName={companyName} />
          ) : view === 'safes' ? (
            <SafesManager lang={lang} />
          ) : view === 'categories' ? (
            <CategoriesManager lang={lang} />
          ) : view === 'warehouses' ? (
            <WarehousesManager lang={lang} />
          ) : view === 'transfers' ? (
            <StockTransferManager lang={lang} />
          ) : view === 'adjustments' ? (
            <StockAdjustmentManager lang={lang} />
          ) : view === 'hybrid_desktop' ? (
            <HybridDesktopView
              lang={lang}
              companyName={companyName}
              prefs={hybridPrefs}
              onUpdatePrefs={(next) => setHybridPrefs(next)}
              onNavigate={(v) => setView(v as DashboardView)}
              onOpenCommandPalette={() => setCommandPaletteOpen(true)}
              recordCounts={{
                products: products.length,
                customers: customers.length,
                suppliers: suppliers.length,
                heldSales: heldSalesCount,
              }}
            />
          ) : (
            <SettingsView
              lang={lang}
              onLogoUpdate={onLogoUpdate}
              currentLogo={logo}
              onSettingsUpdate={onSettingsUpdate}
              systemUser={systemUser}
              accentColor={accentColor}
              setAccentColor={setAccentColor}
              onUserSettingsSaved={(saved) => {
                onUserSettingsSaved(saved);
                if (saved.userId === systemUser?.id) {
                  setLang(saved.language);
                  setAccentColor(saved.accentColor);
                }
              }}
            />
          )}
        </main>

        {view === 'overview' && (
          <aside className="w-full xl:w-80 space-y-8 xl:sticky xl:top-24 hidden xl:block">
            {/* Quick Mode Stats (permission-filtered) */}
            {(() => {
              const asideStats = [
                { visible: hasPermission('pos') || hasPermission('sales') || hasPermission('reports'), title: t.stats[3].title, value: summary.recentInvoices?.length || 0, icon: <FileText size={20}/>, color: 'text-violet-600', bg: 'bg-violet-50', border: 'border-violet-100' },
                { visible: hasPermission('inventory'), title: lang === 'ar' ? 'المنتجات' : 'Products', value: products.length, icon: <Package size={20}/>, color: 'text-emerald-600', bg: 'bg-emerald-50', border: 'border-emerald-100' },
              ].filter(s => s.visible);
              if (asideStats.length === 0) return null;
              return (
                <div className="space-y-4">
                  <div className="px-2 flex items-center justify-between">
                    <div className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'الوضع السريع' : 'Quick Mode'}</div>
                    <div className="h-[1px] flex-1 bg-slate-100 ml-4"></div>
                  </div>
                  <div className="grid grid-cols-1 gap-4">
                    {asideStats.map((stat, idx) => (
                      <Card key={idx} className={`border border-slate-100 shadow-[0_4px_20px_rgb(0,0,0,0.02)] hover:shadow-[0_8px_30px_rgb(0,0,0,0.04)] transition-all rounded-[2rem] overflow-hidden group bg-white flex items-center gap-4 p-5`}>
                         <div className={`p-4 rounded-2xl ${stat.bg} ${stat.color} transition-transform group-hover:scale-110 shadow-sm`}>{stat.icon}</div>
                         <div>
                           <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest leading-none mb-1">{stat.title}</p>
                           <h3 className="text-2xl font-black text-slate-900 tracking-tight">
                             {stat.value.toLocaleString()}
                           </h3>
                         </div>
                      </Card>
                    ))}
                  </div>
                </div>
              );
            })()}

            {/* Quick Access Navigation */}
            <div className="space-y-4">
              <div className="px-2 flex items-center justify-between">
                <div className="text-xs font-extrabold text-teal-800">{lang === 'ar' ? 'الوصول السريع' : 'Quick Access'}</div>
                <div className="h-[1px] flex-1 bg-teal-200/70 ml-4"></div>
              </div>
              <div className="grid grid-cols-1 gap-3">
                {(hasPermission('pos') || hasPermission('sales')) && (
                  <button 
                    onClick={() => setView('held_sales')}
                    className="p-4 rounded-2xl bg-amber-50 border border-amber-200 flex items-center gap-4 hover:bg-amber-100 transition-all cursor-pointer group shadow-sm text-right w-full"
                  >
                    <div className="w-10 h-10 rounded-xl bg-amber-500 text-white flex items-center justify-center group-hover:scale-110 transition-transform shadow-sm"><Clock size={20}/></div>
                    <span className="font-extrabold text-amber-950 flex-1">{lang === 'ar' ? 'حجوزات الفواتير' : 'Held Invoices'}</span>
                    <span className="px-2.5 py-0.5 rounded-full bg-amber-500 text-white text-xs font-black font-mono">{heldSalesCount}</span>
                  </button>
                )}
                {hasPermission('purchases') && (
                  <button 
                    onClick={() => setView('purchases')}
                    className="p-4 rounded-2xl bg-orange-50 border border-orange-200 flex items-center gap-4 hover:bg-orange-100 transition-all cursor-pointer group shadow-sm text-right w-full"
                  >
                    <div className="w-10 h-10 rounded-xl bg-orange-500 text-white flex items-center justify-center group-hover:scale-110 transition-transform shadow-sm"><ShoppingCart size={20}/></div>
                    <span className="font-extrabold text-orange-950 flex-1">{lang === 'ar' ? 'إدارة المشتريات' : 'Purchases Management'}</span>
                    <ArrowLeft size={14} className="text-orange-500 group-hover:translate-x-[-2px] transition-transform" />
                  </button>
                )}
                {hasPermission('customers') && (
                  <button 
                    onClick={() => setView('customers')}
                    className="p-4 rounded-2xl bg-sky-50 border border-sky-200 flex items-center gap-4 hover:bg-sky-100 transition-all cursor-pointer group shadow-sm text-right w-full"
                  >
                    <div className="w-10 h-10 rounded-xl bg-sky-600 text-white flex items-center justify-center group-hover:scale-110 transition-transform shadow-sm"><UsersIcon size={20}/></div>
                    <span className="font-extrabold text-sky-950 flex-1">{lang === 'ar' ? 'قسم العملاء' : 'Customers'}</span>
                    <span className="px-2.5 py-0.5 rounded-full bg-sky-600 text-white text-[10px] font-black font-mono">{customers.length}</span>
                  </button>
                )}
                {hasPermission('suppliers') && (
                  <button 
                    onClick={() => setView('suppliers')}
                    className="p-4 rounded-2xl bg-amber-50 border border-amber-200 flex items-center gap-4 hover:bg-amber-100 transition-all cursor-pointer group shadow-sm text-right w-full"
                  >
                    <div className="w-10 h-10 rounded-xl bg-amber-700 text-white flex items-center justify-center group-hover:scale-110 transition-transform shadow-sm"><Building2 size={20}/></div>
                    <span className="font-extrabold text-amber-950 flex-1">{lang === 'ar' ? 'قسم الموردين' : 'Suppliers'}</span>
                    <span className="px-2.5 py-0.5 rounded-full bg-amber-700 text-white text-[10px] font-black font-mono">{suppliers.length}</span>
                  </button>
                )}
                {hasPermission('inventory') && (
                  <button 
                    onClick={() => setView('inventory')}
                    className="p-4 rounded-2xl bg-emerald-50 border border-emerald-200 flex items-center gap-4 hover:bg-emerald-100 transition-all cursor-pointer group shadow-sm text-right w-full"
                  >
                    <div className="w-10 h-10 rounded-xl bg-emerald-600 text-white flex items-center justify-center group-hover:scale-110 transition-transform shadow-sm"><Package size={20}/></div>
                    <span className="font-extrabold text-emerald-950 flex-1">{lang === 'ar' ? 'المخزن والأصناف' : 'Inventory & Items'}</span>
                    <ArrowLeft size={14} className="text-emerald-600 group-hover:translate-x-[-2px] transition-transform" />
                  </button>
                )}
                {hasPermission('categories') && (
                  <button 
                    onClick={() => setView('categories')}
                    className="p-4 rounded-2xl bg-violet-50 border border-violet-200 flex items-center gap-4 hover:bg-violet-100 transition-all cursor-pointer group shadow-sm text-right w-full"
                  >
                    <div className="w-10 h-10 rounded-xl bg-violet-600 text-white flex items-center justify-center group-hover:scale-110 transition-transform shadow-sm"><Tag size={20}/></div>
                    <span className="font-extrabold text-violet-950 flex-1">{lang === 'ar' ? 'الأقسام' : 'Categories'}</span>
                    <ArrowLeft size={14} className="text-violet-600 group-hover:translate-x-[-2px] transition-transform" />
                  </button>
                )}
                {hasPermission('warehouses') && (
                  <button 
                    onClick={() => setView('warehouses')}
                    className="p-4 rounded-2xl bg-cyan-50 border border-cyan-200 flex items-center gap-4 hover:bg-cyan-100 transition-all cursor-pointer group shadow-sm text-right w-full"
                  >
                    <div className="w-10 h-10 rounded-xl bg-cyan-600 text-white flex items-center justify-center group-hover:scale-110 transition-transform shadow-sm"><Warehouse size={20}/></div>
                    <span className="font-extrabold text-cyan-950 flex-1">{lang === 'ar' ? 'المخازن' : 'Warehouses'}</span>
                    <ArrowLeft size={14} className="text-cyan-600 group-hover:translate-x-[-2px] transition-transform" />
                  </button>
                )}
                {hasPermission('users') && (
                  <button 
                    onClick={() => setView('users')}
                    className="p-4 rounded-2xl bg-indigo-50 border border-indigo-200 flex items-center gap-4 hover:bg-indigo-100 transition-all cursor-pointer group shadow-sm text-right w-full"
                  >
                    <div className="w-10 h-10 rounded-xl bg-indigo-600 text-white flex items-center justify-center group-hover:scale-110 transition-transform shadow-sm"><UsersIcon size={20}/></div>
                    <span className="font-extrabold text-indigo-950 flex-1">{t.users}</span>
                    <ArrowLeft size={14} className="text-indigo-600 group-hover:translate-x-[-2px] transition-transform" />
                  </button>
                )}
                {hasPermission('settings') && (
                  <button 
                    onClick={() => setView('hybrid_desktop')}
                    className="p-4 rounded-2xl bg-teal-600 border border-teal-700 flex items-center gap-4 hover:bg-teal-700 transition-all cursor-pointer group shadow-md text-right w-full"
                  >
                    <div className="w-10 h-10 rounded-xl bg-white/20 text-white flex items-center justify-center group-hover:scale-110 transition-transform"><Laptop size={20}/></div>
                    <span className="font-extrabold text-white flex-1">{lang === 'ar' ? 'النظام الهجين (سطح المكتب)' : 'Hybrid Desktop System'}</span>
                    <ArrowLeft size={14} className="text-white/80 group-hover:translate-x-[-2px] transition-transform" />
                  </button>
                )}
                <button 
                  onClick={() => setView('my_settings')}
                  className="p-4 rounded-2xl bg-indigo-600 border border-indigo-700 flex items-center gap-4 hover:bg-indigo-700 transition-all cursor-pointer group shadow-md text-right w-full"
                >
                  <div className="w-10 h-10 rounded-xl bg-white/20 text-white flex items-center justify-center group-hover:scale-110 transition-transform"><Settings2 size={20}/></div>
                  <span className="font-extrabold text-white flex-1">{lang === 'ar' ? 'إعداداتي الخاصة' : 'My Settings'}</span>
                  <ArrowLeft size={14} className="text-white/80 group-hover:translate-x-[-2px] transition-transform" />
                </button>
                <button 
                  onClick={onLogout}
                  className="p-4 rounded-2xl bg-rose-600 border border-rose-700 flex items-center gap-4 hover:bg-rose-700 transition-all cursor-pointer group shadow-md text-right w-full mt-1"
                >
                  <div className="w-10 h-10 rounded-xl bg-white/20 text-white flex items-center justify-center group-hover:scale-110 transition-transform"><LogOut size={20}/></div>
                  <span className="font-extrabold text-white flex-1">{t.logout}</span>
                </button>
              </div>
            </div>
          </aside>
        )}
        </div>
      </div>

      {/* Mobile & Tablet Bottom Navigation */}
      <div className="lg:hidden fixed bottom-0 left-0 right-0 bg-white/95 backdrop-blur-md border-t border-slate-200 flex items-center justify-around gap-1 px-1.5 pt-1.5 pb-safe z-50 shadow-[0_-4px_20px_-5px_rgba(0,0,0,0.1)]">
        <button 
          type="button"
          onClick={() => setView('overview')}
          className={`flex-1 min-w-0 flex flex-col items-center justify-center gap-0.5 min-h-[52px] rounded-xl transition-all ${view === 'overview' ? 'text-indigo-600 bg-indigo-50/70' : 'text-slate-400'}`}
        >
          <LayoutDashboard size={18}/>
          <span className="text-[11px] font-black truncate max-w-full px-1">{lang === 'ar' ? 'الرئيسية' : 'Home'}</span>
        </button>
        {(hasPermission('pos') || hasPermission('sales')) && (
          <>
            <button 
              type="button"
              onClick={() => setView('sales')}
              className={`flex-1 min-w-0 flex flex-col items-center justify-center gap-0.5 min-h-[52px] rounded-xl transition-all ${view === 'sales' ? 'text-emerald-600 bg-emerald-50/70' : 'text-slate-400'}`}
            >
              <DollarSign size={18}/>
              <span className="text-[11px] font-black truncate max-w-full px-1">{lang === 'ar' ? 'المبيعات' : 'Sales'}</span>
            </button>
            <button 
              type="button"
              onClick={() => setView('held_sales')}
              className={`flex-1 min-w-0 relative flex flex-col items-center justify-center gap-0.5 min-h-[52px] rounded-xl transition-all ${view === 'held_sales' ? 'text-amber-600 bg-amber-50/70' : 'text-slate-400'}`}
            >
              <Clock size={18}/>
              {heldSalesCount > 0 && (
                <span className="absolute top-1 end-2 px-1 min-w-[16px] h-4 rounded-full bg-amber-500 text-white text-[9px] font-black flex items-center justify-center">
                  {heldSalesCount}
                </span>
              )}
              <span className="text-[11px] font-black truncate max-w-full px-1">{lang === 'ar' ? 'الحجوزات' : 'Held'}</span>
            </button>
          </>
        )}
        {hasPermission('accounts') && (
          <button 
            type="button"
            onClick={() => setView('accounts')}
            className={`flex-1 min-w-0 flex flex-col items-center justify-center gap-0.5 min-h-[52px] rounded-xl transition-all ${view === 'accounts' ? 'text-[#107c41] bg-emerald-50/70' : 'text-slate-400'}`}
          >
            <BookOpen size={18}/>
            <span className="text-[11px] font-black truncate max-w-full px-1">{lang === 'ar' ? 'الحسابات' : 'Finance'}</span>
          </button>
        )}
        <button 
          type="button"
          onClick={() => setMobileDrawerOpen(true)}
          className="flex-1 min-w-0 flex flex-col items-center justify-center gap-0.5 min-h-[52px] rounded-xl text-slate-600 hover:bg-slate-100 transition-all"
        >
          <Menu size={18}/>
          <span className="text-[11px] font-black truncate max-w-full px-1">{lang === 'ar' ? 'القائمة' : 'Menu'}</span>
        </button>
      </div>

      {/* Mobile & Tablet Full Navigation Drawer */}
      <MobileNavDrawer
        isOpen={mobileDrawerOpen}
        onClose={() => setMobileDrawerOpen(false)}
        lang={lang}
        currentView={view}
        onNavigate={(v) => setView(v)}
        hasPermission={hasPermission}
        companyName={companyName}
        userName={systemUser?.fullName || systemUser?.username || (lang === 'ar' ? 'مستخدم' : 'User')}
        roleLabel={getRoleLabel(systemUser?.role, lang)}
        roleBadgeClass={currentRoleDef.badgeClass}
        heldSalesCount={heldSalesCount}
        customersCount={customers.length}
        suppliersCount={suppliers.length}
        productsCount={products.length}
        onLogout={onLogout}
      />

      <DesktopCommandPalette
        isOpen={commandPaletteOpen}
        onClose={() => setCommandPaletteOpen(false)}
        lang={lang}
        items={commandPaletteItems}
      />

      <OfflineIndicator
        lang={lang}
        hybridMode={hybridPrefs.mode}
        pendingWritesCount={localSyncStatus.pendingWritesCount}
        hidden={view === 'sales'}
        onReconnect={async () => {
          try {
            const ts = await forceCloudSyncNow();
            const next: HybridPreferences = { ...hybridPrefs, mode: 'hybrid-auto', lastSyncAt: ts };
            saveHybridPrefs(next);
            setHybridPrefs(next);
          } catch {
            // Stay in local mode if network is still unavailable
          }
        }}
      />

      <CompanyLogoModal
        isOpen={showLogoModal}
        onClose={() => setShowLogoModal(false)}
        lang={lang}
        currentLogo={logo}
        logoTimestamp={logoTimestamp}
        companyName={companyName}
        currentUser={systemUser ? { id: systemUser.id, username: systemUser.username, displayName: systemUser.fullName } : null}
        onLogoSaved={(newPath) => {
          setLogoError(false);
          onLogoUpdate(newPath);
        }}
      />

      <DocumentPreviewModal
        isOpen={Boolean(overviewPreviewInvoice)}
        onClose={() => setOverviewPreviewInvoice(null)}
        lang={lang}
        currency={summary?.currency || "EGP"}
        company={{
          name: companyName || summary?.settings?.companyName || "SAM ERP",
          logo: logo || summary?.settings?.logoPath || "",
          logoTimestamp,
          phone: summary?.settings?.phone,
          whatsapp: summary?.settings?.whatsapp,
          address: summary?.settings?.address,
          governorate: summary?.settings?.governorate,
          slogan: summary?.settings?.slogan,
        }}
        mode="invoice"
        invoice={overviewPreviewInvoice}
        initialFormat={overviewPreviewFormat}
        initialShowSend={overviewPreviewShowSend}
      />

      {overviewSaleToDelete && (
        <div
          className="fixed inset-0 z-[130] bg-slate-950/70 backdrop-blur-sm flex items-center justify-center p-4"
          dir={lang === 'ar' ? 'rtl' : 'ltr'}
          onClick={(e) => {
            if (e.target === e.currentTarget && !overviewDeleting) setOverviewSaleToDelete(null);
          }}
        >
          <div className="bg-white rounded-3xl shadow-2xl max-w-md w-full overflow-hidden border border-slate-100">
            <div className="p-5 bg-rose-600 text-white flex items-center gap-3">
              <div className="w-10 h-10 rounded-xl bg-white/20 flex items-center justify-center">
                <AlertTriangle size={22} />
              </div>
              <div>
                <h4 className="font-black text-base">
                  {lang === 'ar' ? 'مسح الفاتورة واسترجاع الأصناف للمخزون' : 'Delete Invoice & Restore Stock'}
                </h4>
                <p className="text-xs text-rose-100 font-semibold">
                  {overviewSaleToDelete.invoiceNo || overviewSaleToDelete.id} — {overviewSaleToDelete.customerName}
                </p>
              </div>
            </div>
            <div className="p-5 space-y-4">
              <p className="text-sm text-slate-700 font-bold leading-relaxed">
                {lang === 'ar'
                  ? 'سيتم مسح هذه الفاتورة نهائياً وإعادة كميات جميع الأصناف تلقائياً إلى المخزون.'
                  : 'This invoice will be permanently deleted and all sold quantities will be restored to inventory.'}
              </p>
              <div className="flex items-center justify-end gap-2 pt-2 border-t border-slate-100">
                <button
                  type="button"
                  onClick={() => setOverviewSaleToDelete(null)}
                  disabled={overviewDeleting}
                  className="px-4 py-2.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-black"
                >
                  {lang === 'ar' ? 'إلغاء' : 'Cancel'}
                </button>
                <button
                  type="button"
                  disabled={overviewDeleting}
                  onClick={async () => {
                    setOverviewDeleting(true);
                    try {
                      const res = await deleteSaleAndRestoreStock(overviewSaleToDelete, systemUser);
                      setOverviewToast(
                        lang === 'ar'
                          ? `تم مسح الفاتورة واسترجاع ${res.restoredUnitsCount} وحدة إلى المخزون بنجاح`
                          : `Invoice deleted & ${res.restoredUnitsCount} units restored to stock`
                      );
                      setOverviewSaleToDelete(null);
                      setTimeout(() => setOverviewToast(null), 4000);
                    } catch (err) {
                      handleFirestoreError(err, OperationType.DELETE, "sales/" + overviewSaleToDelete.id);
                    } finally {
                      setOverviewDeleting(false);
                    }
                  }}
                  className="px-5 py-2.5 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-xs font-black flex items-center gap-2 shadow-lg shadow-rose-200 disabled:opacity-50"
                >
                  <Trash2 size={15} />
                  {lang === 'ar' ? 'تأكيد المسح واسترجاع المخزون' : 'Delete & Restore Stock'}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {overviewToast && (
        <div className="fixed bottom-20 lg:bottom-6 left-1/2 -translate-x-1/2 z-[140] px-5 py-3 rounded-2xl bg-emerald-600 text-white text-xs font-black shadow-2xl flex items-center gap-2">
          <CheckCircle2 size={16} />
          <span>{overviewToast}</span>
        </div>
      )}
    </div>
  );
}

export default function App() {
  const [user, setUser] = useState<User | null>(null);
  const [authLoading, setAuthLoading] = useState(true);
  const [lang, setLang] = useState<'ar' | 'en'>('ar');
  const t = translations[lang];
  const [logo, setLogo] = useState("");
  const [companyName, setCompanyName] = useState("");
  const [currency, setCurrency] = useState("EGP");
  const [backgroundImage, setBackgroundImage] = useState("");
  const [logoTimestamp, setLogoTimestamp] = useState(Date.now());
  const [logoError, setLogoError] = useState(false);
  const [rememberMe, setRememberMe] = useState(true);
  
  // Internal User State
  const [systemUser, setSystemUser] = useState<SystemUser | null>(null);
  const [userSettings, setUserSettings] = useState<UserSettings | null>(null);

  useEffect(() => {
    if (!systemUser?.id) {
      setUserSettings(null);
      return;
    }
    const defaults = getDefaultUserSettings(systemUser);
    const unsubUserSettings = onSnapshot(
      doc(db, "user_settings", systemUser.id),
      (snap) => {
        if (snap.exists()) {
          const loaded = sanitizeUserSettings(snap.data() as Partial<UserSettings>, defaults);
          setUserSettings(loaded);
          setLang(loaded.language);
        } else {
          setUserSettings(defaults);
        }
      },
      (err) => {
        console.warn("User settings fetch warning:", err.message);
        setUserSettings(defaults);
      }
    );
    return () => unsubUserSettings();
  }, [systemUser?.id, systemUser?.role]);

  const hasPermission = useCallback((permission: string) => {
    if (!systemUser) return false;
    if (systemUser.role === 'admin') return true;
    return systemUser.permissions?.includes(permission);
  }, [systemUser]);
  const [loginUsername, setLoginUsername] = useState("");
  const [loginPassword, setLoginPassword] = useState("");
  const [isInternalAuth, setIsInternalAuth] = useState(false);

  const fetchSettings = () => {
    return onSnapshot(doc(db, "settings", "config"), (snapshot) => {
      if (snapshot.exists()) {
        const data = snapshot.data();
        setLogo(data.logoPath || "");
        setLogoError(false);
        setCompanyName(data.companyName || "SAM___ERP");
        setCurrency(data.currency || "EGP");
        setBackgroundImage(data.backgroundImage || "");
        setLogoTimestamp(Date.now());
      } else {
        setCompanyName("SAM___ERP");
        setCurrency("EGP");
      }
    }, (error) => {
      // Don't throw for the root settings as it might resolve after login
      console.warn("Settings fetch warning:", error.message);
    });
  };

  useEffect(() => {
    const unsubSettings = fetchSettings();
    const unsubAuth = onAuthStateChanged(auth, async (u) => {
      setUser(u);
      if (u) {
        // Try to link Google user to system user record
        try {
          const q = query(collection(db, "users"), where("email", "==", u.email));
          const snap = await getDocs(q);
          if (!snap.empty) {
            setSystemUser({ id: snap.docs[0].id, ...snap.docs[0].data() } as SystemUser);
          } else {
            // Default permissions for Google users not in the system
            setSystemUser({ id: u.uid, username: u.displayName || 'User', role: 'admin', permissions: ['pos', 'reports', 'inventory', 'users', 'settings', 'expenses'] } as SystemUser);
          }
        } catch (e) {
          console.error("Error fetching system user:", e);
        }
      } else {
        // Check for saved internal login if not google auth
        const savedUser = localStorage.getItem("systemUser");
        if (savedUser) {
          try {
            setSystemUser(JSON.parse(savedUser));
            setIsInternalAuth(true);
          } catch (e) {
            localStorage.removeItem("systemUser");
          }
        } else {
          setSystemUser(null);
          setIsInternalAuth(false);
        }
      }
      setAuthLoading(false);
    });
    return () => {
      unsubSettings();
      unsubAuth();
    };
  }, []);

  const handleInternalLogin = async () => {
    if (!loginUsername || !loginPassword) {
      alert(lang === 'ar' ? "يرجى إدخال اسم المستخدم وكلمة المرور" : "Please enter username and password");
      return;
    }
    setAuthLoading(true);
    try {
      const q = query(collection(db, "users"), where("username", "==", loginUsername), where("password", "==", loginPassword));
      const snap = await getDocs(q);
      if (!snap.empty) {
        const u = { id: snap.docs[0].id, ...snap.docs[0].data() } as SystemUser;
        setSystemUser(u);
        setIsInternalAuth(true);
        if (rememberMe) {
          localStorage.setItem("systemUser", JSON.stringify(u));
        }
      } else {
        // If users collection has no users yet, seed the initial admin account
        const allUsersSnap = await getDocs(query(collection(db, "users"), limit(1)));
        if (allUsersSnap.empty && loginUsername.toLowerCase() === 'admin') {
          const newAdminDoc = {
            username: loginUsername,
            password: loginPassword,
            fullName: lang === 'ar' ? "مدير النظام" : "System Administrator",
            role: 'admin',
            permissions: ROLE_DEFINITIONS.admin.permissions,
            createdAt: serverTimestamp()
          };
          const docRef = await addDoc(collection(db, "users"), newAdminDoc);
          const u = { id: docRef.id, ...newAdminDoc } as SystemUser;
          setSystemUser(u);
          setIsInternalAuth(true);
          if (rememberMe) {
            localStorage.setItem("systemUser", JSON.stringify(u));
          }
          await addSystemLog("SYSTEM_INIT", "Initial admin account created", "users", u);
        } else {
          alert(lang === 'ar' ? "بيانات الدخول غير صحيحة" : "Invalid login credentials");
        }
      }
    } catch (err: any) {
      console.error("Internal Login Error:", err);
      if (err?.code === 'permission-denied' || err?.message?.includes('Missing or insufficient permissions')) {
        handleFirestoreError(err, OperationType.GET, "users");
      } else {
        alert(lang === 'ar' ? "حدث خطأ أثناء تسجيل الدخول: " + (err.message || "") : "Login error: " + (err.message || ""));
      }
    } finally {
      setAuthLoading(false);
    }
  };

  const handleLogin = async () => {
    try {
      await setPersistence(auth, rememberMe ? browserLocalPersistence : browserSessionPersistence);
      await signInWithPopup(auth, googleProvider);
    } catch (err) {
      console.error("Login Error:", err);
      alert(lang === 'ar' ? "فشل تسجيل الدخول بـ Google" : "Google Login Failed");
    }
  };

  const handleLogout = async () => {
    try {
      if (isInternalAuth) {
        setSystemUser(null);
        setIsInternalAuth(false);
        localStorage.removeItem("systemUser");
      } else {
        await signOut(auth);
      }
    } catch (err) {
      console.error("Logout Error:", err);
    }
  };

  const handleSettingsUpdate = (name: string, curr: string) => {
    setCompanyName(name);
    setCurrency(curr);
  };

  if (authLoading) {
    return (
      <div className="h-screen w-full flex items-center justify-center bg-slate-50">
        <div className="flex flex-col items-center gap-4">
          <div className="w-12 h-12 border-4 border-indigo-600 border-t-transparent rounded-full animate-spin"></div>
          <p className="text-slate-500 font-bold animate-pulse">Loading SAM___ERP...</p>
        </div>
      </div>
    );
  }

  if (!user && !systemUser) {
    return (
      <div className="flex min-h-[100dvh] items-center justify-center bg-slate-100 p-3 sm:p-4" dir={lang === 'ar' ? 'rtl' : 'ltr'}>
        <Card className="p-5 sm:p-8 w-full max-w-md space-y-5 sm:space-y-6 shadow-2xl border-t-4 border-indigo-600">
          <div className="flex justify-center flex-col items-center gap-4">
            {logo && !logoError ? (
              <img 
                src={getLogoSrc(logo, logoTimestamp)} 
                alt="Logo" 
                className="h-20 w-auto object-contain drop-shadow-md" 
                onError={() => setLogoError(true)}
              />
            ) : (
              <Building2 size={64} className="text-indigo-600" />
            )}
            <h1 className="text-3xl font-black text-indigo-900 tracking-tighter">{companyName || "SAM___ERP"}</h1>
          </div>
          
          <div className="space-y-4">
            <div className="text-center space-y-1">
              <h2 className="text-xl font-bold text-slate-800">{lang === 'ar' ? "تسجيل دخول الموظفين" : "Staff Login"}</h2>
              <p className="text-[10px] text-slate-400 font-bold uppercase tracking-widest">{lang === 'ar' ? "يرجى إدخال بياناتك للمتابعة" : "Enter your credentials to continue"}</p>
            </div>

            <div className="grid grid-cols-2 gap-2 mb-4">
              <button 
                onClick={() => setLang('ar')}
                className={`p-2 text-xs font-black rounded-lg border-2 transition-all ${lang === 'ar' ? 'border-indigo-600 bg-indigo-50 text-indigo-700' : 'border-slate-100 text-slate-400'}`}
              >
                العربية
              </button>
              <button 
                onClick={() => setLang('en')}
                className={`p-2 text-xs font-black rounded-lg border-2 transition-all ${lang === 'en' ? 'border-indigo-600 bg-indigo-50 text-indigo-700' : 'border-slate-100 text-slate-400'}`}
              >
                English
              </button>
            </div>

            <div className="space-y-3">
              <div className="space-y-1">
                <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{t.username}</label>
                <input 
                  value={loginUsername}
                  onChange={e => setLoginUsername(e.target.value)}
                  className="w-full p-3 border rounded-xl text-sm outline-none focus:ring-2 focus:ring-indigo-100"
                  placeholder="admin"
                />
              </div>
              <div className="space-y-1">
                <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'كلمة المرور' : 'Password'}</label>
                <input 
                  type="password"
                  value={loginPassword}
                  onChange={e => setLoginPassword(e.target.value)}
                  onKeyDown={e => e.key === 'Enter' && handleInternalLogin()}
                  className="w-full p-3 border rounded-xl text-sm outline-none focus:ring-2 focus:ring-indigo-100"
                  placeholder="••••••••"
                />
              </div>
            </div>

            <div className="flex items-center gap-2">
              <input 
                type="checkbox" 
                id="rememberMe" 
                checked={rememberMe} 
                onChange={(e) => setRememberMe(e.target.checked)}
                className="w-4 h-4 text-indigo-600 border-slate-300 rounded focus:ring-indigo-500 cursor-pointer"
              />
              <label htmlFor="rememberMe" className="text-xs text-slate-600 font-medium cursor-pointer">
                {lang === 'ar' ? 'تذكرني' : 'Remember Me'}
              </label>
            </div>

            <button 
              onClick={handleInternalLogin}
              className="w-full bg-indigo-600 text-white p-3.5 rounded-xl font-black text-sm shadow-lg shadow-indigo-200 hover:bg-indigo-700 transition-all active:scale-95"
            >
              {lang === 'ar' ? 'دخول النظام' : 'Sign In'}
            </button>

            <div className="relative">
              <div className="absolute inset-0 flex items-center"><div className="w-full border-t border-slate-200"></div></div>
              <div className="relative flex justify-center text-[10px] uppercase tracking-widest font-black text-slate-400 italic">
                <span className="bg-white px-2">Or Social Login / أو دخول بجوجل</span>
              </div>
            </div>

            <button 
              onClick={handleLogin}
              className="w-full bg-white border-2 border-slate-100 hover:border-indigo-200 text-slate-600 p-3 rounded-xl font-bold flex items-center justify-center gap-3 transition-all active:scale-95 text-xs shadow-sm"
            >
              <svg className="w-4 h-4" viewBox="0 0 24 24">
                <path fill="#4285F4" d="M22.56 12.25c0-.78-.07-1.53-.2-2.25H12v4.26h5.92c-.26 1.37-1.04 2.53-2.21 3.31v2.77h3.57c2.08-1.92 3.28-4.74 3.28-8.09z"/>
                <path fill="#34A853" d="M12 23c2.97 0 5.46-.98 7.28-2.66l-3.57-2.77c-.98.66-2.23 1.06-3.71 1.06-2.86 0-5.29-1.93-6.16-4.53H2.18v2.84C3.99 20.53 7.7 23 12 23z"/>
                <path fill="#FBBC05" d="M5.84 14.1c-.22-.66-.35-1.36-.35-2.1s.13-1.44.35-2.1V7.06H2.18C1.43 8.55 1 10.22 1 12s.43 3.45 1.18 4.94l3.66-2.84z"/>
                <path fill="#EA4335" d="M12 5.38c1.62 0 3.06.56 4.21 1.64l3.15-3.15C17.45 2.09 14.97 1 12 1 7.7 1 3.99 3.47 2.18 7.07l3.66 2.84c.87-2.6 3.3-4.53 6.16-4.53z"/>
              </svg>
              Google
            </button>
          </div>

          <div className="pt-2 text-center">
            <p className="text-[9px] text-slate-300 uppercase tracking-widest font-black">SAM___ERP Management</p>
          </div>
        </Card>
      </div>
    );
  }

  return (
    <Dashboard 
      lang={lang}
      setLang={setLang}
      onLogout={handleLogout} 
      logo={logo} 
      onLogoUpdate={(path) => { setLogoError(false); setLogo(path); setLogoTimestamp(Date.now()); }} 
      user={user} 
      systemUser={systemUser}
      userSettings={userSettings}
      onUserSettingsSaved={(saved) => {
        if (saved.userId === systemUser?.id) {
          setUserSettings(saved);
          setLang(saved.language);
        }
      }}
      companyName={companyName} 
      onSettingsUpdate={handleSettingsUpdate} 
      logoTimestamp={logoTimestamp}
      logoError={logoError}
      setLogoError={setLogoError}
      backgroundImage={backgroundImage || null}
    />
  );
}
