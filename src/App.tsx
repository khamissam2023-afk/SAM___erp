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
  User as UserIcon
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
  writeBatch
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

const ROLE_DEFINITIONS = {
  admin: { name: 'Admin', nameAr: 'مدير النظام', permissions: ['pos', 'sales', 'purchases', 'users', 'settings', 'reports', 'inventory', 'accounts', 'expenses', 'suppliers', 'customers', 'categories', 'warehouses', 'safes', 'transfers'] },
  manager: { name: 'Manager', nameAr: 'مدير فرع', permissions: ['pos', 'sales', 'purchases', 'reports', 'inventory', 'accounts', 'expenses', 'suppliers', 'customers', 'categories', 'warehouses', 'safes', 'transfers'] },
  employee: { name: 'Employee', nameAr: 'موظف / كاشير', permissions: ['pos'] }
};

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
          <div className="flex gap-2 w-full md:w-auto">
            <button onClick={exportToExcel} className="px-4 py-2 bg-emerald-600 text-white rounded-xl text-xs font-bold hover:bg-emerald-700 transition-all flex items-center gap-2 uppercase">
              Excel
            </button>
            <button onClick={exportToPDF} className="px-4 py-2 bg-red-600 text-white rounded-xl text-xs font-bold hover:bg-red-700 transition-all flex items-center gap-2 uppercase">
              PDF
            </button>
            <div className="relative flex-1 md:w-64 group">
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
                  <div className="flex gap-1 opacity-0 group-hover:opacity-100 transition-opacity translate-x-4 group-hover:translate-x-0 duration-300">
                    <button onClick={() => handleEdit(w)} className="p-2 text-slate-400 hover:text-emerald-600 hover:bg-emerald-50 rounded-xl transition-all" title={t.edit}>
                      <Edit size={18}/>
                    </button>
                    <button onClick={() => handleDelete(w.id)} className="p-2 text-slate-400 hover:text-red-500 hover:bg-red-50 rounded-xl transition-all" title={t.delete}>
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
                <div className="flex gap-1 opacity-0 group-hover:opacity-100 transition-opacity">
                  <button onClick={() => handleEdit(s)} className="p-2 text-slate-400 hover:text-rose-600 hover:bg-rose-50 rounded-xl transition-all"><Edit size={16}/></button>
                  <button onClick={() => handleDelete(s.id)} className="p-2 text-slate-400 hover:text-red-500 hover:bg-red-50 rounded-xl transition-all"><Trash2 size={16}/></button>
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
    if (!name.trim()) return;
    setActionLoading(true);
    try {
      let finalImagePath = editingId ? categories.find(c => c.id === editingId)?.imagePath || "" : "";
      
      if (imageFile) {
        const formData = new FormData();
        formData.append('image', imageFile);
        const res = await fetch('/api/upload-category-image', {
          method: 'POST',
          body: formData
        });
        if (res.ok) {
          const result = await res.json();
          finalImagePath = result.path;
        } else {
          const errorData = await res.json().catch(() => ({}));
          throw new Error(errorData.error || "Failed to upload image");
        }
      }

      if (editingId) {
        await updateDoc(doc(db, "categories", editingId), { 
          name: name.trim(),
          ...(warehouseId ? { warehouseId } : {}),
          ...(finalImagePath ? { imagePath: finalImagePath } : {}),
          updatedAt: serverTimestamp()
        });
        setEditingId(null);
      } else {
        await addDoc(collection(db, "categories"), { 
          name: name.trim(),
          ...(warehouseId ? { warehouseId } : {}),
          ...(finalImagePath ? { imagePath: finalImagePath } : {}),
          createdAt: serverTimestamp()
        });
      }
      setName("");
      setWarehouseId("");
      setImageFile(null);
      alert(lang === 'ar' ? "تم الحفظ بنجاح" : "Saved successfully");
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
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const handleDelete = async (id: string) => {
    if (!window.confirm(lang === 'ar' ? 'هل أنت متأكد من الحذف؟' : 'Are you sure?')) return;
    try {
      await deleteDoc(doc(db, "categories", id));
      alert(lang === 'ar' ? "تم الحذف بنجاح" : "Deleted successfully");
    } catch (err: any) {
      handleFirestoreError(err, OperationType.DELETE, "categories/" + id);
    }
  };

  const handleCancel = () => {
    setEditingId(null);
    setName("");
    setWarehouseId("");
    setImageFile(null);
  };

  return (
    <Card className="p-6 border-none shadow-[0_8px_30px_rgb(0,0,0,0.04)] rounded-[2rem]">
      <h3 className="text-xl font-black mb-6 flex items-center gap-3 text-violet-700">
        <div className="w-2 h-8 bg-violet-600 rounded-full"></div>
        {t.categories}
      </h3>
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
                 <img src={c.imagePath} className="w-full h-full object-cover" alt=""/>
               ) : (
                 <div className="w-full h-full bg-gradient-to-br from-violet-50 to-indigo-50 flex items-center justify-center text-violet-200">
                    <Layers size={48} />
                 </div>
               )}
               <div className="absolute top-3 right-3 flex gap-1 opacity-0 group-hover:opacity-100 transition-opacity">
                 <button 
                   onClick={() => handleEdit(c)} 
                   className="p-2 bg-white/90 backdrop-blur-sm text-violet-600 hover:bg-violet-600 hover:text-white rounded-xl shadow-lg transition-all"
                 >
                   <Edit size={16}/>
                 </button>
                 <button 
                   onClick={() => handleDelete(c.id)} 
                   className="p-2 bg-white/90 backdrop-blur-sm text-rose-500 hover:bg-rose-500 hover:text-white rounded-xl shadow-lg transition-all"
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
        const formData = new FormData();
        formData.append('image', imageFile);
        const res = await fetch('/api/upload-product-image', {
          method: 'POST',
          body: formData
        });
        if (res.ok) {
          const result = await res.json();
          finalImagePath = result.path;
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
        <div className="flex gap-2 w-full md:w-auto">
          <button 
            onClick={() => { setShowAdd(!showAdd); setEditingId(null); }} 
            className="flex-1 md:flex-none bg-indigo-600 text-white px-4 py-2 rounded-lg text-sm font-black flex items-center justify-center gap-2 hover:bg-indigo-700 transition-all shadow-md active:scale-95"
          >
            <PlusCircle size={18}/> {showAdd ? (lang === 'ar' ? 'إغلاق' : 'Close') : t.addItems}
          </button>
          
          <button onClick={exportToCSV} className="flex-1 md:flex-none bg-white text-slate-700 px-4 py-2 rounded-lg text-sm font-bold flex items-center justify-center gap-2 hover:bg-slate-50 border-2 border-slate-100 transition-all shadow-sm">
            <Download size={18}/> {t.exportExcel}
          </button>

          <div className="relative flex-1 md:flex-none">
            <input 
              type="file" 
              accept=".csv, application/vnd.openxmlformats-officedocument.spreadsheetml.sheet, application/vnd.ms-excel" 
              onChange={handleImportCSV} 
              disabled={importing}
              className="absolute inset-0 opacity-0 cursor-pointer w-full h-full z-10"
            />
            <button 
              disabled={importing}
              className="w-full bg-white text-slate-700 px-4 py-2 rounded-lg text-sm font-bold flex items-center justify-center gap-2 hover:bg-slate-50 border-2 border-slate-100 transition-all shadow-sm disabled:opacity-50"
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
                          const trimmed = newCatName.trim();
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
        <div className="flex gap-2 w-full md:w-auto">
          <select 
            value={filterCatId}
            onChange={e => setFilterCatId(e.target.value)}
            className="flex-1 md:w-40 p-2.5 bg-slate-50 border rounded-lg text-sm focus:ring-2 focus:ring-indigo-500 outline-none"
          >
            <option value="all">{lang === 'ar' ? 'جميع الأقسام' : 'All Categories'}</option>
            {categories.map(c => <option key={c.id} value={c.id}>{c.name}</option>)}
          </select>
          <select 
            value={filterWhId}
            onChange={e => setFilterWhId(e.target.value)}
            className="flex-1 md:w-40 p-2.5 bg-slate-50 border rounded-lg text-sm focus:ring-2 focus:ring-indigo-500 outline-none"
          >
            <option value="all">{lang === 'ar' ? 'جميع المخازن' : 'All Warehouses'}</option>
            {warehouses.map(w => <option key={w.id} value={w.id}>{w.name}</option>)}
          </select>
        </div>
        <div className="flex gap-2 w-full md:w-auto">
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
  const [newRole, setNewRole] = useState("employee");
  const [newPermissions, setNewPermissions] = useState<string[]>(['pos']);
  const [newWarehouseId, setNewWarehouseId] = useState("");
  const [newSafeId, setNewSafeId] = useState("");
  const [editingUser, setEditingUser] = useState<SystemUser | null>(null);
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
      await addDoc(collection(db, "users"), { 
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
      await addSystemLog("USER_CREATED", `Created user: ${newUsername} (${newRole})`, "users", currentUser || undefined);
      setNewUsername("");
      setNewPassword("");
      setNewFullName("");
      setNewPhone("");
      setNewMobile("");
      setNewAddress("");
      setNewPermissions(['pos']);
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
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-2">{t.role}</label>
            <div className="flex gap-2 p-1 bg-slate-50 rounded-xl">
              {Object.entries(ROLE_DEFINITIONS).map(([id, def]) => (
                <button 
                  key={id}
                  type="button"
                  onClick={() => {
                    if (editingUser) {
                      setEditingUser({...editingUser, role: id, permissions: def.permissions});
                    } else {
                      setNewRole(id as any);
                      setNewPermissions(def.permissions);
                    }
                  }}
                  className={`flex-1 py-1.5 px-2 rounded-lg text-[10px] font-black uppercase transition-all ${(editingUser ? editingUser.role === id : newRole === id) ? 'bg-indigo-600 text-white shadow-md' : 'text-slate-400 hover:bg-slate-100'}`}
                >
                  {lang === 'ar' ? def.nameAr : def.name}
                </button>
              ))}
            </div>
          </div>
        </div>

        <div className="mt-4">
          <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest block mb-2">{lang === 'ar' ? 'الصلاحيات' : 'Permissions'}</label>
          <div className="flex flex-wrap gap-2">
            {availablePermissions.map(perm => {
              const isActive = editingUser 
                ? (editingUser.permissions || []).includes(perm.id)
                : newPermissions.includes(perm.id);
              return (
                <button
                  key={perm.id}
                  onClick={() => togglePermission(perm.id, !!editingUser)}
                  className={`px-3 py-1.5 rounded-xl text-[10px] font-black uppercase transition-all flex items-center gap-1.5 border-2 ${isActive ? 'bg-indigo-600 border-indigo-600 text-white shadow-lg shadow-indigo-100' : 'bg-white border-slate-50 text-slate-400 hover:border-slate-200'}`}
                >
                  <div className={`w-1.5 h-1.5 rounded-full ${isActive ? 'bg-white animate-pulse' : 'bg-slate-200'}`}></div>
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
          {filteredUsers.map(user => (
            <div key={user.id} className="p-4 rounded-2xl border-2 border-slate-50 hover:border-indigo-100 transition-all group bg-white relative overflow-hidden">
               <div className="flex items-center gap-3 mb-4">
                  <div className={`w-10 h-10 rounded-xl flex items-center justify-center text-white font-black shadow-lg ${user.role === 'admin' ? 'bg-red-500 shadow-red-100' : user.role === 'manager' ? 'bg-blue-500 shadow-blue-100' : 'bg-emerald-500 shadow-emerald-100'}`}>
                    {user.username?.charAt(0).toUpperCase()}
                  </div>
                  <div>
                    <h4 className="font-black text-slate-800 text-sm">{user.fullName || user.username}</h4>
                    <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{user.role}</p>
                  </div>
               </div>
               
               <div className="space-y-3 mb-4">
                 <div className="flex items-center gap-2 text-[10px] font-bold text-slate-500">
                    <Smartphone size={12} /> {user.mobile || user.phone || '---'}
                 </div>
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
          ))}
        </div>
      </Card>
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
          <div className="grid grid-cols-6 gap-2">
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
        
        for (const colName in backupData) {
          const colRef = collection(db, colName);
          for (const item of backupData[colName]) {
            const { id, ...data } = item;
            await setDoc(doc(colRef, id), data, { merge: true });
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

const SettingsView = memo(({ lang, onLogoUpdate, currentLogo, onSettingsUpdate, systemUser, accentColor, setAccentColor }: { lang: 'ar' | 'en', onLogoUpdate: (path: string) => void, onSettingsUpdate: (name: string, currency: string) => void, currentLogo: string, systemUser: SystemUser | null, accentColor: string, setAccentColor: (c: string) => void }) => {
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
  const [settingsTab, setSettingsTab] = useState<'general' | 'ident' | 'printers' | 'logs' | 'fiscal' | 'accounts' | 'tax' | 'invoice' | 'backup' | 'interface'>('general');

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
      const formData = new FormData();
      formData.append('logo', selectedFile);
      
      const res = await fetch('/api/upload-logo', {
        method: 'POST',
        body: formData,
      });
      
      if (!res.ok) {
        const errorData = await res.json().catch(() => ({ error: "Upload failed" }));
        throw new Error(errorData.error || "Upload failed");
      }
      
      const data = await res.json();
      const logoPath = data.path;
      
      // Update Firestore settings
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
      const collections = ["users", "warehouses", "categories", "products", "safes", "sales", "purchases", "invoices", "transactions", "system_logs", "stock_transfers", "stock_movements", "sales_returns", "supplierPayments", "customerPayments", "returns", "fin_accounts", "fin_transactions", "held_sales", "customers", "suppliers", "expenses"];
      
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

  return (
    <div className="space-y-6">
      <div className="flex flex-wrap gap-2 p-1.5 bg-slate-100 rounded-2xl w-fit">
        {[
          { id: 'general', name: lang === 'ar' ? 'الإعدادات العامة' : 'General', icon: <Settings2 size={14}/> },
          { id: 'ident', name: lang === 'ar' ? 'هوية الشركة' : 'Identity', icon: <ImageIcon size={14}/> },
          { id: 'printers', name: lang === 'ar' ? 'الطابعات' : 'Printers', icon: <Printer size={14}/> },
          { id: 'logs', name: lang === 'ar' ? 'سجل العمليات' : 'System Logs', icon: <History size={14}/> },
          { id: 'fiscal', name: lang === 'ar' ? 'السنة المالية' : 'Fiscal Year', icon: <Calendar size={14}/> },
          { id: 'accounts', name: lang === 'ar' ? 'دليل الحسابات' : 'Chart of Accounts', icon: <BookOpen size={14}/> },
          { id: 'tax', name: lang === 'ar' ? 'إعدادات الضريبة' : 'VAT/Tax', icon: <Percent size={14}/> },
          { id: 'invoice', name: lang === 'ar' ? 'إعدادات الفواتير' : 'Invoice Settings', icon: <FileText size={14}/> },
          { id: 'backup', name: lang === 'ar' ? 'النسخ الاحتياطي' : 'Backup', icon: <Save size={14}/> },
          { id: 'interface', name: lang === 'ar' ? 'واجهة النظام' : 'Interface', icon: <LayoutDashboard size={14}/> },
        ].map(tab => (
          <button
            key={tab.id}
            onClick={() => setSettingsTab(tab.id as any)}
            className={`px-6 py-2.5 rounded-xl text-xs font-black uppercase tracking-tight flex items-center gap-2 transition-all ${settingsTab === tab.id ? 'bg-white text-indigo-600 shadow-md scale-105' : 'text-slate-500 hover:bg-white/50'}`}
          >
            {tab.icon} {tab.name}
          </button>
        ))}
      </div>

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
                           <img src={`${currentLogo}?t=${imgTimestamp}`} className="w-full h-full object-contain p-4 bg-white" />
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
             
             <div className="max-h-[600px] overflow-y-auto scrollbar-hide">
                <table className="w-full text-sm text-left rtl:text-right border-collapse">
                   <thead className="bg-slate-50 text-slate-400 font-black uppercase text-[10px] tracking-widest sticky top-0 z-10 shadow-sm border-b">
                      <tr>
                         <th className="p-6">{lang === 'ar' ? 'الوقت' : 'Time'}</th>
                         <th className="p-6">{lang === 'ar' ? 'المستخدم' : 'Operator'}</th>
                         <th className="p-6">{lang === 'ar' ? 'الإجراء' : 'Event'}</th>
                         <th className="p-6">{lang === 'ar' ? 'التفاصيل' : 'Context'}</th>
                      </tr>
                   </thead>
                   <tbody className="divide-y divide-slate-100">
                      {systemLogs.slice(0, 100).map(log => (
                        <tr key={log.id} className="hover:bg-indigo-50/30 transition-all text-slate-600 group">
                           <td className="p-6 font-mono text-[9px] text-slate-400 group-hover:text-indigo-600">
                              {log.timestamp?.seconds ? new Date(log.timestamp.seconds * 1000).toLocaleString() : '...'}
                           </td>
                           <td className="p-6">
                              <div className="flex items-center gap-2">
                                 <div className="w-7 h-7 rounded-lg bg-slate-100 text-slate-500 group-hover:bg-indigo-100 group-hover:text-indigo-600 flex items-center justify-center text-[10px] font-black transition-all shadow-sm">
                                    {log.username?.charAt(0).toUpperCase()}
                                 </div>
                                 <span className="font-black text-xs text-slate-700 tracking-tight">{log.username}</span>
                              </div>
                           </td>
                           <td className="p-6">
                              <span className="px-3 py-1 bg-slate-100 text-slate-400 group-hover:bg-white group-hover:text-indigo-600 group-hover:shadow-sm rounded-lg text-[9px] font-black uppercase tracking-widest transition-all">
                                 {log.action}
                              </span>
                           </td>
                           <td className="p-6 text-xs font-semibold text-slate-400 group-hover:text-slate-600 transition-all">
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
        <Card className="p-8 border-none shadow-xl bg-white rounded-[2rem] max-w-4xl mx-auto space-y-8">
          <h3 className="text-2xl font-black text-slate-800 flex items-center gap-3">
             <Calendar size={28} className="text-indigo-500"/>
             {lang === 'ar' ? 'إعدادات السنة المالية' : 'Fiscal Year Settings'}
          </h3>
          <form onSubmit={e => { e.preventDefault(); alert("To be implemented: Fiscal Year Management"); }} className="grid grid-cols-1 md:grid-cols-2 gap-4">
            <input type="text" placeholder={lang === 'ar' ? 'اسم السنة المالية' : 'Fiscal Year Name'} className="p-3 bg-slate-50 border-none rounded-xl font-bold"/>
            <input type="date" className="p-3 bg-slate-50 border-none rounded-xl font-bold"/>
            <input type="date" className="p-3 bg-slate-50 border-none rounded-xl font-bold"/>
            <button type="submit" className="col-span-2 p-4 bg-indigo-600 text-white rounded-xl font-black uppercase tracking-widest">{lang === 'ar' ? 'حفظ إعدادات السنة المالية' : 'Save Fiscal Year'}</button>
          </form>
        </Card>
      )}
      {settingsTab === 'accounts' && (
        <Card className="p-8 border-none shadow-xl bg-white rounded-[2rem] max-w-4xl mx-auto space-y-8">
          <h3 className="text-2xl font-black text-slate-800 flex items-center gap-3">
             <BookOpen size={28} className="text-indigo-500"/>
             {lang === 'ar' ? 'دليل الحسابات' : 'Chart of Accounts'}
          </h3>
          <form onSubmit={async (e) => {
            e.preventDefault();
            // TODO: Implement accounting structure management
            alert("To be implemented: Account Management");
          }} className="grid grid-cols-1 md:grid-cols-2 gap-4">
             <input type="text" placeholder={lang === 'ar' ? 'كود الحساب' : 'Account Code'} className="p-3 bg-slate-50 border-none rounded-xl font-bold"/>
             <input type="text" placeholder={lang === 'ar' ? 'اسم الحساب' : 'Account Name'} className="p-3 bg-slate-50 border-none rounded-xl font-bold"/>
             <select className="p-3 bg-slate-50 border-none rounded-xl font-bold col-span-2">
               <option value="assets">{lang === 'ar' ? 'أصول' : 'Assets'}</option>
               <option value="liabilities">{lang === 'ar' ? 'خصوم' : 'Liabilities'}</option>
               <option value="revenue">{lang === 'ar' ? 'إيرادات' : 'Revenue'}</option>
               <option value="expenses">{lang === 'ar' ? 'مصروفات' : 'Expenses'}</option>
             </select>
             <button type="submit" className="col-span-2 p-4 bg-indigo-600 text-white rounded-xl font-black uppercase tracking-widest">{lang === 'ar' ? 'إضافة حساب' : 'Add Account'}</button>
          </form>
        </Card>
      )}
      {settingsTab === 'tax' && (
        <Card className="p-8 border-none shadow-xl bg-white rounded-[2rem] max-w-4xl mx-auto space-y-8">
          <h3 className="text-2xl font-black text-slate-800 flex items-center gap-3">
             <Percent size={28} className="text-indigo-500"/>
             {lang === 'ar' ? 'إعدادات الضريبة' : 'Tax Settings'}
          </h3>
          <form onSubmit={e => { e.preventDefault(); alert("To be implemented: Tax Management"); }} className="grid grid-cols-1 md:grid-cols-2 gap-4">
            <label className="flex items-center gap-3 font-bold"><input type="checkbox"/> {lang === 'ar' ? 'تفعيل الضريبة' : 'Enable Tax'}</label>
            <input type="number" placeholder={lang === 'ar' ? 'نسبة الضريبه (%)' : 'Tax Rate (%)'} className="p-3 bg-slate-50 border-none rounded-xl font-bold"/>
            <button type="submit" className="col-span-2 p-4 bg-indigo-600 text-white rounded-xl font-black uppercase tracking-widest">{lang === 'ar' ? 'حفظ إعدادات الضريبة' : 'Save Tax Settings'}</button>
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
      <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
        <div className="bg-white p-4 rounded-2xl border-2 border-indigo-50 shadow-sm flex items-center gap-4">
           <div className="p-3 bg-indigo-50 text-indigo-600 rounded-xl">
             <Package size={24}/>
           </div>
           <div>
             <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest leading-none">{lang === 'ar' ? 'إجمالي الأصناف' : 'Total SKUs'}</p>
             <p className="text-xl font-black text-slate-800 mt-1">{products.length}</p>
           </div>
        </div>
        <div className="bg-white p-4 rounded-2xl border-2 border-rose-50 shadow-sm flex items-center gap-4">
           <div className={`p-3 rounded-xl ${lowStockItems > 0 ? 'bg-rose-50 text-rose-600 animate-pulse' : 'bg-slate-50 text-slate-400'}`}>
             <Bell size={24}/>
           </div>
           <div>
             <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest leading-none">{lang === 'ar' ? 'نواقص (أقل من ٥)' : 'Low Stock Alert'}</p>
             <p className={`text-xl font-black mt-1 ${lowStockItems > 0 ? 'text-rose-600' : 'text-slate-800'}`}>{lowStockItems}</p>
           </div>
        </div>
        <div className="bg-white p-4 rounded-2xl border-2 border-emerald-50 shadow-sm flex items-center gap-4">
           <div className="p-3 bg-emerald-50 text-emerald-600 rounded-xl">
             <DollarSign size={24}/>
           </div>
           <div>
             <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest leading-none">{lang === 'ar' ? 'قيمة المخزون (بيع)' : 'Stock Value (Retail)'}</p>
             <p className="text-xl font-black text-emerald-600 mt-1">{totalSellingValue.toLocaleString()}</p>
           </div>
        </div>
        <div className="bg-white p-4 rounded-2xl border-2 border-slate-50 shadow-sm flex items-center gap-4">
           <div className="p-3 bg-slate-50 text-slate-600 rounded-xl">
             <TrendingUp size={24}/>
           </div>
           <div>
             <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest leading-none">{lang === 'ar' ? 'القيمة المتوقعة (ربح)' : 'Expected Profit'}</p>
             <p className="text-xl font-black text-slate-800 mt-1">{(totalSellingValue - totalPurchaseValue).toLocaleString()}</p>
           </div>
        </div>
      </div>

      <div className="flex bg-white p-1 rounded-xl shadow-md border-2 border-indigo-50 gap-1 w-full md:w-fit overflow-x-auto">
        <button 
          id="tab-products"
          onClick={() => { console.log("Tab: products"); setTab('products'); }}
          className={`px-6 py-2.5 rounded-lg text-xs font-black transition-all uppercase tracking-tight whitespace-nowrap ${tab === 'products' ? 'bg-indigo-600 text-white shadow-lg scale-105' : 'text-slate-600 hover:bg-slate-50'}`}
        >
          {lang === 'ar' ? 'الأصناف' : 'Products'}
        </button>
        <button 
          id="tab-warehouses"
          onClick={() => { console.log("Tab: warehouses"); setTab('warehouses'); }}
          className={`px-6 py-2.5 rounded-lg text-xs font-black transition-all uppercase tracking-tight whitespace-nowrap ${tab === 'warehouses' ? 'bg-indigo-600 text-white shadow-lg scale-105' : 'text-slate-600 hover:bg-slate-50'}`}
        >
          {lang === 'ar' ? 'المخازن' : 'Warehouses'}
        </button>
        <button 
          id="tab-categories"
          onClick={() => { console.log("Tab: categories"); setTab('categories'); }}
          className={`px-6 py-2.5 rounded-lg text-xs font-black transition-all uppercase tracking-tight whitespace-nowrap ${tab === 'categories' ? 'bg-indigo-600 text-white shadow-lg scale-105' : 'text-slate-600 hover:bg-slate-50'}`}
        >
          {lang === 'ar' ? 'الأقسام' : 'Categories'}
        </button>
        <button 
          id="tab-transfers"
          onClick={() => { console.log("Tab: transfers"); setTab('transfers'); }}
          className={`px-6 py-2.5 rounded-lg text-xs font-black transition-all uppercase tracking-tight whitespace-nowrap ${tab === 'transfers' ? 'bg-indigo-600 text-white shadow-lg scale-105' : 'text-slate-600 hover:bg-slate-50'}`}
        >
          {lang === 'ar' ? 'تحويلات مخزنية' : 'Stock Transfers'}
        </button>
        <button 
          id="tab-adjustments"
          onClick={() => { console.log("Tab: adjustments"); setTab('adjustments'); }}
          className={`px-6 py-2.5 rounded-lg text-xs font-black transition-all uppercase tracking-tight whitespace-nowrap ${tab === 'adjustments' ? 'bg-indigo-600 text-white shadow-lg scale-105' : 'text-slate-600 hover:bg-slate-50'}`}
        >
          {lang === 'ar' ? 'تعديل أرصدة' : 'Stock Adjustment'}
        </button>
        <button 
          id="tab-movements"
          onClick={() => { console.log("Tab: movements"); setTab('movements'); }}
          className={`px-6 py-2.5 rounded-lg text-xs font-black transition-all uppercase tracking-tight whitespace-nowrap ${tab === 'movements' ? 'bg-indigo-600 text-white shadow-lg scale-105' : 'text-slate-600 hover:bg-slate-50'}`}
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
    <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
      <Card className="p-6 md:col-span-1 border-2 border-indigo-50 rounded-2xl shadow-lg">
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

      <Card className="p-6 md:col-span-2 border-2 border-slate-50 rounded-2xl shadow-lg">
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
    <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
      <Card className="p-6 md:col-span-1 border-2 border-amber-50 rounded-2xl shadow-lg">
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

      <Card className="p-6 md:col-span-2 border-2 border-slate-50 rounded-2xl shadow-lg">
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
    <Card className="p-6 border-2 border-slate-100 rounded-2xl shadow-xl">
      <div className="flex justify-between items-center mb-8">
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

const SalesView = memo(({ lang, currency, initialHeldSale, onClearResume, logo, logoTimestamp, companyName, systemUser }: { lang: 'ar' | 'en', currency?: string, initialHeldSale?: any, onClearResume?: () => void, logo?: string, logoTimestamp?: number, companyName?: string, systemUser?: SystemUser | null }) => {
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
  const [settings, setSettings] = useState<any>(null);
  const [warehouses, setWarehouses] = useState<any[]>([]);
  const [selectedWarehouseId, setSelectedWarehouseId] = useState<string>("");
  const [safes, setSafes] = useState<any[]>([]);
  const [selectedSafeId, setSelectedSafeId] = useState<string>("");

  useEffect(() => {
    const unsub = onSnapshot(collection(db, "warehouses"), (snapshot) => {
      setWarehouses(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    }, (error) => handleFirestoreError(error, OperationType.LIST, "warehouses"));
    return () => unsub();
  }, []);


  useEffect(() => {
    if (initialHeldSale) {
      setCustomer(initialHeldSale.customerName || "");
      setSelectedItems(initialHeldSale.items || []);
      setPaidAmount(initialHeldSale.paidAmount?.toString() || "");
      setDiscount(initialHeldSale.discount?.toString() || "");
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
  const [sortField, setSortField] = useState<string>("createdAt");
  const [sortOrder, setSortOrder] = useState<"asc" | "desc">("desc");
  
  // Form fields
  const [customer, setCustomer] = useState("");
  const [selectedItems, setSelectedItems] = useState<any[]>([]);
  const printFrameRef = useRef<HTMLIFrameElement>(null);
  const [taxRate, setTaxRate] = useState(14); // Default 14%
  const [discount, setDiscount] = useState<string>("");
  const [paymentMethod, setPaymentMethod] = useState<'cash' | 'card' | 'bank' | 'vodafone' | 'instapay'>('cash');
  const [status, setStatus] = useState<'paid' | 'booked'>('paid');
  const [barcodeInput, setBarcodeInput] = useState("");
  const [paidAmount, setPaidAmount] = useState<string>("");
  const [payments, setPayments] = useState<{method: string, amount: number}[]>([]);
  const [showNumpad, setShowNumpad] = useState(false);
  const [holding, setHolding] = useState(false);
  const [showCartMobile, setShowCartMobile] = useState(false);
  
  const discountVal = parseFloat(discount) || 0;
  const totalPayments = payments.reduce((sum, p) => sum + p.amount, 0);
  const paidVal = (parseFloat(paidAmount) || 0) + totalPayments;

  const calculateSubtotal = () => selectedItems.reduce((sum, item) => sum + (item.price * item.quantity), 0);
  const calculateTotal = () => {
    const sub = calculateSubtotal();
    const taxVal = (taxRate || 0);
    const withTax = sub + (sub * (taxVal / 100));
    return withTax - discountVal;
  };

  const totalAmount = useMemo(() => calculateTotal(), [selectedItems, discountVal, taxRate]);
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
    setProducts(prevProducts => {
      const prod = prevProducts.find(p => p.id === productId);
      if (!prod) return prevProducts;
      
      const availableStock = prod.quantity || 0;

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
      
      setSelectedItems(prevItems => {
        const existing = prevItems.find(item => item.productId === productId);
        if (existing) {
          if (existing.quantity + 1 > availableStock) {
            alert(lang === 'ar' ? `الكمية المطلوبة تتجاوز المخزون المتاح (${availableStock})` : `Requested quantity exceeds available stock (${availableStock})`);
            return prevItems;
          }
          return prevItems.map(item => 
            item.productId === productId ? { ...item, quantity: item.quantity + 1 } : item
          );
        } else {
          if (availableStock <= 0) {
            alert(lang === 'ar' ? "هذا المنتج غير متوفر في المخزن" : "This product is out of stock");
            return prevItems;
          }
          return [...prevItems, { 
            productId: prod.id, 
            name: prod.name, 
            price: finalPrice, 
            originalPrice: prod.sellingPrice,
            isOffer: isOfferActive,
            quantity: 1 
          }];
        }
      });
      return prevProducts;
    });
  }, [products, lang]);

  const handleRemoveItem = useCallback((productId: string) => {
    setSelectedItems(prev => prev.filter(item => item.productId !== productId));
  }, []);

  const handleEdit = useCallback((sale: any) => {
    setEditingId(sale.id);
    setCustomer(sale.customerName);
    setSelectedItems(sale.items || []);
    setDiscount((sale.discount || 0).toString());
    setPaidAmount((sale.paidAmount || 0).toString());
    setShowForm(true);
  }, []);

  const resetForm = () => {
    setEditingId(null);
    setCustomer("");
    setSelectedItems([]);
    setDiscount("");
    setPaidAmount("");
    setShowForm(false);
  };

  const clearSale = () => {
    setEditingId(null);
    setCustomer("");
    setSelectedItems([]);
    setDiscount("");
    setPaidAmount("");
    setPayments([]);
    setBarcodeInput("");
    setPaymentMethod('cash');
  };

  const handleHoldInvoice = async (silent = false, status = 'held') => {
    if (selectedItems.length === 0) return;
    setHolding(true);
    try {
      await addDoc(collection(db, "held_sales"), {
        customerName: customer || (lang === 'ar' ? "عميل عابر" : "Walk-in Customer"),
        items: selectedItems,
        total: totalAmount,
        paidAmount: paidVal,
        payments: payments,
        remainingAmount: totalAmount - paidVal,
        discount: discountVal,
        status: status,
        createdAt: serverTimestamp()
      });
      clearSale();
      if (!silent) {
        alert(lang === 'ar' ? "تم حجز الفاتورة بنجاح" : "Invoice held successfully");
      }
    } catch (err) {
      handleFirestoreError(err, OperationType.CREATE, "held_sales");
    } finally {
      setHolding(false);
    }
  };

  const handleDeleteSale = async (id: string) => {
    if (!window.confirm(lang === 'ar' ? 'هل أنت متأكد من حذف هذه الفاتورة؟ ستتأثر إحصائيات النظام.' : 'Are you sure you want to delete this invoice? System stats will be affected.')) return;
    try {
      await deleteDoc(doc(db, "sales", id));
      alert(lang === 'ar' ? "تم الحذف بنجاح" : "Deleted successfully");
    } catch (err: any) {
      handleFirestoreError(err, OperationType.DELETE, "sales/" + id);
    }
  };

  const handleReturnSale = async (sale: any) => {
    if (sale.status === 'returned') {
      alert(lang === 'ar' ? "هذه الفاتورة مرتجعة بالفعل" : "This invoice is already returned");
      return;
    }
    if (!window.confirm(lang === 'ar' ? 'هل أنت متأكد من إرجاع هذه الفاتورة؟ ستتم إعادة المنتجات للمخزن.' : 'Are you sure you want to return this invoice? Items will be returned to stock.')) return;

    try {
      const batch = writeBatch(db);
      
      // Update sale status
      const saleRef = doc(db, "sales", sale.id);
      batch.update(saleRef, { 
        status: 'returned',
        updatedAt: serverTimestamp()
      });

      // Increase stock for each item
      if (sale.items && Array.isArray(sale.items)) {
        for (const item of sale.items) {
          if (item.productId) {
            const productRef = doc(db, "products", item.productId);
            batch.update(productRef, {
              quantity: increment(item.quantity || 0)
            });
          }
        }
      }

      // Add actual return record
      const returnRef = doc(collection(db, "sales_returns"));
      batch.set(returnRef, {
        originalInvoiceId: sale.id,
        originalInvoiceNo: sale.invoiceNo,
        customerName: sale.customerName,
        items: sale.items,
        total: sale.total,
        reason: lang === 'ar' ? "إرجاع كامل" : "Full Return",
        createdAt: serverTimestamp()
      });

      await batch.commit();
      alert(lang === 'ar' ? "تم إرجاع الفاتورة بنجاح" : "Invoice returned successfully");
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, "sales_returns");
    }
  };

  const handlePrint = (printerId?: string, passedInvoiceNo?: string) => {
    if (selectedItems.length === 0) {
      alert(lang === 'ar' ? "السلة فارغة" : "Cart is empty");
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
    const discountVal = parseFloat(discount) || 0;
    const paidVal = parseFloat(paidAmount) || 0;
    const remaining = total - paidVal;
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
            ${pc.showLogo && (logo || settings?.logoPath) ? `<img src="${logo || settings.logoPath}?t=${logoTimestamp || Date.now()}" class="logo" />` : ''}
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
            <div class="total-row">
              <span>${lang === 'ar' ? 'الخصم' : 'Discount'}</span>
              <span class="mono">${discountVal.toFixed(2)}</span>
            </div>
            <div class="total-row grand-total">
              <span>${lang === 'ar' ? 'الإجمالي' : 'Grand Total'}</span>
              <span class="mono">${total.toFixed(2)} ${curr}</span>
            </div>
            <div class="total-row" style="margin-top:4px; font-size:10px;">
              <span>${lang === 'ar' ? 'المدفوع' : 'Paid'}</span>
              <span class="mono">${paidVal.toFixed(2)}</span>
            </div>
            <div class="total-row" style="font-size:10px;">
              <span>${lang === 'ar' ? 'المتبقي' : 'Balance'}</span>
              <span class="mono">${Math.abs(remaining).toFixed(2)}</span>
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
            frame.contentWindow?.print();
          }, 500);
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
      alert(lang === 'ar' ? "برجاء اختيار أصناف أولاً" : "Please select items first");
      return;
    }
    
    const subtotal = calculateSubtotal();
    const total = calculateTotal();
    const remaining = total - paidVal;
    const effectiveCustomer = customer.trim() || (lang === 'ar' ? "عميل نقدي" : "Cash Customer");
    const invoiceNo = editingId ? (await getDoc(doc(db, "sales", editingId))).data()?.invoiceNo : `SAL-${Date.now().toString().slice(-6)}`;
    
    // FINAL STOCK CHECK
    for (const item of selectedItems) {
       const prodDoc = products.find(p => p.id === item.productId);
       if (!prodDoc || (prodDoc.quantity || 0) < item.quantity) {
          alert(lang === 'ar' 
             ? `عذراً، المنتج "${item.name}" نفد أو الكمية المطلوبة غير متوفرة حالياً` 
             : `Sorry, product "${item.name}" is out of stock or requested quantity is unavailable`);
          return;
       }
    }

    try {
      const batch = writeBatch(db);

      // AUTO-ADD CUSTOMER IF NEW AND NOT EMPTY
      if (customer.trim()) {
        const customerExists = customers.some(c => c.name.trim().toLowerCase() === customer.trim().toLowerCase());
        if (!customerExists) {
          const custRef = doc(collection(db, "customers"));
          batch.set(custRef, {
            name: customer.trim(),
            createdAt: serverTimestamp()
          });
        }
      }

      const saleData = {
        customerName: effectiveCustomer,
        items: selectedItems,
        subtotal: subtotal || 0,
        discount: discountVal || 0,
        taxRate: taxRate || 0,
        total: total || 0,
        amount: total || 0, // For compatibility with summary
        paidAmount: paidVal || 0,
        payments: payments,
        remainingAmount: remaining || 0,
        paymentMethod: payments.length === 1 ? payments[0].method : (payments.length > 1 ? 'mixed' : (paymentMethod || 'cash')),
        status: status || 'paid',
        warehouseId: selectedWarehouseId,
        safeId: selectedSafeId,
        updatedAt: serverTimestamp(),
        createdBy: systemUser?.username || auth.currentUser?.uid || 'system',
        creatorId: systemUser?.id || auth.currentUser?.uid || 'system'
      };

      if (editingId) {
        batch.update(doc(db, "sales", editingId), saleData);
      } else {
        const saleRef = doc(collection(db, "sales"));
        batch.set(saleRef, { 
          ...saleData,
          invoiceNo, 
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
      alert(lang === 'ar' ? "تم حفظ الفاتورة بنجاح" : "Invoice saved successfully");
      return invoiceNo;
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, "sales");
    }
  };

  const handleBarcodeSearch = (code: string) => {
    const prod = products.find(p => p.code === code || p.serialNo === code || p.barcode === code);
    if (prod) {
      handleAddItem(prod.id);
      setBarcodeInput("");
      alert(lang === 'ar' ? `تمت إضافة: ${prod.name}` : `Added: ${prod.name}`);
    } else {
        alert(lang === 'ar' ? 'لم يتم العثور على صنف بهذا الباركود' : 'No product found with this barcode');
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
          ${showLogo && (logo || settings?.logoPath) ? `<img src="${logo || settings.logoPath}?t=${logoTimestamp || Date.now()}" class="logo" />` : ''}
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

  // Applied Filtering and Sorting
  const filteredSales = useMemo(() => {
    return sales.filter(sale => {
      const saleDate = sale.createdAt?.toDate ? sale.createdAt.toDate() : null;
      const matchesCustomer = sale.customerName.toLowerCase().includes(searchCustomer.toLowerCase());
      
      let matchesDate = true;
      if (saleDate) {
        if (startDate) {
          const start = new Date(startDate);
          start.setHours(0,0,0,0);
          if (saleDate < start) matchesDate = false;
        }
        if (endDate) {
          const end = new Date(endDate);
          end.setHours(23,59,59,999);
          if (saleDate > end) matchesDate = false;
        }
      } else if (startDate || endDate) {
        matchesDate = false;
      }
      
      return matchesCustomer && matchesDate;
    }).sort((a, b) => {
      let valA = a[sortField];
      let valB = b[sortField];

      // Handle nested dates
      if (sortField === 'createdAt') {
        valA = a.createdAt?.toDate?.()?.getTime() || 0;
        valB = b.createdAt?.toDate?.()?.getTime() || 0;
      }

      if (valA < valB) return sortOrder === 'asc' ? -1 : 1;
      if (valA > valB) return sortOrder === 'asc' ? 1 : -1;
      return 0;
    });
  }, [sales, searchCustomer, startDate, endDate, sortField, sortOrder]);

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
      <div className="flex justify-between items-center mb-4">
        <h3 className="font-bold text-lg flex items-center gap-2 text-green-700">
          <DollarSign size={20}/> {t.sales}
        </h3>
        <button 
          onClick={() => {
            if (showForm) resetForm();
            else setShowForm(true);
          }}
          className="bg-green-600 text-white px-4 py-2.5 rounded-xl text-sm font-black flex items-center gap-2 hover:bg-green-700 transition-all shadow-md active:scale-95"
        >
          {showForm ? (lang === 'ar' ? 'إغلاق' : 'Close') : (
            <><PlusCircle size={16}/> {t.newInvoice}</>
          )}
        </button>
      </div>

      {!showForm && (
        <div className="flex gap-2 mb-6 p-1.5 bg-slate-100/50 rounded-2xl border border-slate-100">
          <button 
            onClick={() => setSalesTab('history')}
            className={`flex-1 py-3 px-4 rounded-xl text-xs font-black uppercase transition-all flex items-center justify-center gap-2 ${salesTab === 'history' ? 'bg-white text-green-600 shadow-sm' : 'text-slate-400 hover:bg-slate-100'}`}
          >
            <DollarSign size={16}/>
            {lang === 'ar' ? 'سجل المبيعات' : 'Sales History'}
          </button>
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
        <Card className="fixed inset-0 z-50 rounded-none border-none bg-slate-100 overflow-hidden flex flex-col pt-12 md:pt-0">
          <div className="bg-white border-b px-4 py-3 flex justify-between items-center shadow-sm">
            <h3 className="font-black text-slate-800 flex items-center gap-2">
              <ShoppingCart className="text-green-600"/> 
              {editingId ? (lang === 'ar' ? 'تعديل فاتورة' : 'Edit Sale') : (lang === 'ar' ? 'فاتورة مبيعات جديدة' : 'New POS Sale')}
            </h3>
            <button onClick={resetForm} className="p-2 hover:bg-slate-100 rounded-full transition-all text-slate-400">
              <X size={24}/>
            </button>
          </div>

          <div className="flex-1 flex overflow-hidden">
            {/* LEFT SIDEBAR: CATEGORIES */}
            <div className="w-20 md:w-24 bg-gray-50 border-r flex flex-col overflow-y-auto scrollbar-hide py-2 space-y-1.5 p-1.5 shrink-0">
              <button 
                onClick={() => setSelectedCategory("all")}
                className={`p-2 rounded-lg text-center transition-all ${selectedCategory === 'all' ? 'bg-green-600 text-white shadow-md scale-105' : 'bg-white text-slate-500 border border-slate-200 hover:bg-slate-100 shadow-sm'}`}
              >
                <div className="text-[9px] font-black uppercase tracking-wider">{lang === 'ar' ? 'الكل' : 'All'}</div>
              </button>
              {categories.map(cat => (
                <button 
                  key={cat.id}
                  onClick={() => setSelectedCategory(cat.name)}
                  className={`p-2 rounded-lg text-center transition-all ${selectedCategory === cat.name ? 'bg-green-600 text-white shadow-md scale-105' : 'bg-white text-slate-500 border border-slate-200 hover:bg-slate-100 shadow-sm'}`}
                >
                  <div className="text-[9px] font-black uppercase tracking-wider truncate">{cat.name}</div>
                </button>
              ))}
            </div>

            {/* MIDDLE: PRODUCT GRID */}
            <div className="w-2/3 overflow-y-auto p-1 md:p-2 flex flex-col gap-2 bg-slate-50 pb-24 md:pb-4 border-r">
              <div className="grid grid-cols-1 md:grid-cols-2 gap-2">
                <div className="relative">
                  <Search className="absolute left-2.5 top-1/2 -translate-y-1/2 text-slate-400" size={14}/>
                  <input 
                    value={productSearch}
                    onChange={(e) => setProductSearch(e.target.value)}
                    className="w-full pl-8 pr-3 py-2 bg-white border border-slate-200 rounded-xl text-xs focus:border-green-500 transition-all outline-none shadow-sm"
                    placeholder={lang === 'ar' ? "البحث بالسعر أو الاسم..." : "Search..."}
                  />
                </div>
                <div className="relative hidden md:block">
                  <Package className="absolute left-2.5 top-1/2 -translate-y-1/2 text-slate-400" size={14}/>
                  <input 
                    value={barcodeInput}
                    onChange={(e) => setBarcodeInput(e.target.value)}
                    onKeyDown={(e) => e.key === 'Enter' && handleBarcodeSearch(barcodeInput)}
                    className="w-full pl-8 pr-3 py-2 bg-white border border-slate-200 rounded-xl text-xs focus:border-green-500 outline-none shadow-sm"
                    placeholder={lang === 'ar' ? "باركود..." : "Barcode scan..."}
                  />
                </div>
              </div>

              <div className="bg-white rounded-xl shadow-sm border border-slate-100 overflow-hidden">
                <table className="w-full text-right text-xs">
                  <thead className="bg-slate-50 text-slate-500 font-bold uppercase text-[10px]">
                    <tr>
                      <th className="p-3">{lang === 'ar' ? 'المنتج' : 'Product'}</th>
                      <th className="p-3">{lang === 'ar' ? 'السعر' : 'Price'}</th>
                      <th className="p-3">{lang === 'ar' ? 'المخزون' : 'Stock'}</th>
                      <th className="p-3"></th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-50">
                    {filteredProducts.map(p => {
                      const isOfferActive = p.offerPrice && p.offerPrice > 0 && p.offerExpiry && (new Date(p.offerExpiry).setHours(23,59,59,999) >= new Date().getTime());
                      
                      return (
                      <tr key={p.id} className="hover:bg-green-50/30 transition-colors">
                        <td className="p-3 font-bold text-slate-800">
                          {p.name}
                          {isOfferActive && (
                            <span className="block text-[8px] text-amber-600 font-bold uppercase tracking-tight bg-amber-50 px-1 py-0.5 rounded w-fit mt-1">
                              {t.offerActive}
                            </span>
                          )}
                        </td>
                        <td className="p-3 font-black">
                          {isOfferActive ? (
                            <div className="flex flex-col">
                              <span className="text-green-600 font-mono font-bold">{p.offerPrice} {curr}</span>
                              <span className="text-[10px] text-slate-300 line-through font-mono">{p.sellingPrice} {curr}</span>
                            </div>
                          ) : (
                            <span className="text-green-600 font-mono font-bold">{p.sellingPrice} {curr}</span>
                          )}
                        </td>
                        <td className="p-3 text-slate-400 font-mono">{p.quantity || 0}</td>
                        <td className="p-3 text-left">
                          <button 
                            onClick={() => handleAddItem(p.id)}
                            className="bg-green-600 text-white px-4 py-1.5 rounded-lg font-black text-[10px] hover:bg-green-700 transition-all active:scale-95 shadow-sm"
                          >
                            {lang === 'ar' ? 'إضافة' : 'Add'}
                          </button>
                        </td>
                      </tr>
                    )})}
                  </tbody>
                </table>
              </div>
            </div>

            {/* RIGHT SIDEBAR: CART & TOTALS */}
            <div className={`
                flex-1 bg-white border-l shadow-2xl flex flex-col 
                md:relative fixed inset-0 z-50 md:z-auto transition-transform duration-300 transform
                ${showCartMobile ? 'translate-y-0' : 'translate-y-full md:translate-y-0'}
            `}>
              <div className="p-3 border-b flex justify-between items-center bg-slate-50/50 shrink-0">
                 <h3 className="font-black text-slate-800 flex items-center gap-2 text-sm uppercase tracking-tight">
                    <ShoppingCart className="text-green-600" size={16}/> 
                    {lang === 'ar' ? 'سلة المشتريات' : 'POS Checkout'}
                 </h3>
                 <button onClick={() => setShowCartMobile(false)} className="md:hidden p-1.5 hover:bg-slate-200 rounded-full transition-all text-slate-500">
                    <X size={20}/>
                 </button>
              </div>

              <div className="p-3 border-b flex gap-2 overflow-visible">
                <div className="flex-1 space-y-1">
                  <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'المخزن' : 'Warehouse'}</label>
                  <select
                     value={selectedWarehouseId}
                     onChange={(e) => setSelectedWarehouseId(e.target.value)}
                     className="w-full px-4 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs outline-none focus:border-green-500 transition-all font-bold"
                  >
                     <option value="">{lang === 'ar' ? 'اختر مخزن' : 'Select'}</option>
                     {warehouses.map(w => <option key={w.id} value={w.id}>{w.name}</option>)}
                  </select>
                </div>
                <div className="flex-1 space-y-1">
                  <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'الخزنة' : 'Safe'}</label>
                  <select
                     value={selectedSafeId}
                     onChange={(e) => setSelectedSafeId(e.target.value)}
                     className="w-full px-4 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs outline-none focus:border-green-500 transition-all font-bold"
                  >
                     <option value="">{lang === 'ar' ? 'اختر خزنة' : 'Select'}</option>
                     {safes.map(s => <option key={s.id} value={s.name}>{s.name}</option>)}
                  </select>
                </div>
              </div>

              <div className="p-3 border-b space-y-1 overflow-visible">
                <div className="relative">
                  <UserIcon className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" size={14}/>
                  <input 
                    list="pos-customers"
                    value={customer}
                    onChange={(e) => setCustomer(e.target.value)}
                    className="w-full pl-9 pr-4 py-2 bg-slate-50 border border-slate-200 rounded-xl text-xs outline-none focus:border-green-500 transition-all font-bold"
                    placeholder={lang === 'ar' ? "عميل نقدي" : "Search/Add Customer"}
                  />
                  <datalist id="pos-customers">
                    {customers.map(c => <option key={c.id} value={c.name} />)}
                  </datalist>
                </div>
              </div>

              {/* CART ITEMS: Polished UI */}
              <div className="flex-1 overflow-y-auto p-2 space-y-2 bg-slate-50/30">
                {selectedItems.map(item => (
                  <div key={item.productId} className="bg-white p-3 rounded-2xl border border-slate-100 shadow-sm flex flex-col gap-2 group hover:border-green-200 transition-all">
                    <div className="flex justify-between items-start">
                      <div className="flex-1 min-w-0">
                        <p className="font-black text-slate-800 text-[12px] leading-tight truncate">{item.name}</p>
                        <p className="text-[10px] text-slate-400 font-bold mt-0.5">
                          <span className="font-mono">{(item.price * item.quantity).toLocaleString()}</span> {curr} 
                          <span className="mx-1 opacity-30">|</span> 
                          <span className="font-mono">{item.price.toLocaleString()}</span> × <span className="font-mono">{item.quantity}</span>
                        </p>
                      </div>
                      <button onClick={() => handleRemoveItem(item.productId)} className="p-1.5 text-slate-300 hover:text-rose-500 hover:bg-rose-50 rounded-xl transition-all ml-2">
                        <Trash2 size={16}/>
                      </button>
                    </div>

                    <div className="flex items-center justify-between bg-slate-50 p-1 rounded-xl">
                      <div className="flex items-center gap-1">
                        <button 
                          onClick={() => setSelectedItems(prev => prev.map(i => i.productId === item.productId ? { ...i, price: Math.max(0, i.price - 1) } : i))}
                          className="w-6 h-6 flex items-center justify-center bg-white border border-slate-100 rounded-lg text-slate-400 hover:text-green-600 transition-all shadow-sm"
                        >
                          <Minus size={10}/>
                        </button>
                        <input 
                          type="number" 
                          value={item.price}
                          step="0.01"
                          onChange={(e) => {
                            const val = parseFloat(e.target.value) || 0;
                            setSelectedItems(prev => prev.map(i => i.productId === item.productId ? { ...i, price: val } : i));
                          }}
                          className="w-14 bg-transparent text-[11px] font-black text-green-700 text-center outline-none"
                        />
                        <button 
                          onClick={() => setSelectedItems(prev => prev.map(i => i.productId === item.productId ? { ...i, price: i.price + 1 } : i))}
                          className="w-6 h-6 flex items-center justify-center bg-white border border-slate-100 rounded-lg text-slate-400 hover:text-green-600 transition-all shadow-sm"
                        >
                          <Plus size={10}/>
                        </button>
                      </div>

                      <div className="flex items-center gap-1 bg-white border border-slate-100 rounded-lg shadow-sm">
                        <button 
                          onClick={() => setSelectedItems(prev => prev.map(i => i.productId === item.productId ? { ...i, quantity: Math.max(1, i.quantity - 1) } : i))}
                          className="w-7 h-7 flex items-center justify-center hover:bg-slate-50 text-slate-400"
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
                          className="w-8 text-center text-xs font-black bg-transparent outline-none"
                        />
                        <button 
                          onClick={() => {
                            const prod = products.find(p => p.id === item.productId);
                            if (item.quantity + 1 > (prod?.quantity || 0)) return;
                            setSelectedItems(prev => prev.map(i => i.productId === item.productId ? { ...i, quantity: i.quantity + 1 } : i));
                          }}
                          className="w-7 h-7 flex items-center justify-center hover:bg-slate-50 text-slate-400"
                        >
                          <Plus size={14}/>
                        </button>
                      </div>
                    </div>
                  </div>
                ))}
                {selectedItems.length === 0 && (
                  <div className="h-full flex flex-col items-center justify-center text-slate-300 py-20">
                    <div className="w-16 h-16 bg-slate-100 rounded-full flex items-center justify-center mb-4">
                      <ShoppingCart size={32} className="opacity-30"/>
                    </div>
                    <p className="text-xs font-black uppercase tracking-widest text-slate-400">{lang === 'ar' ? 'السلة فارغة' : 'Waiting for Items'}</p>
                  </div>
                )}
              </div>

              {/* CHECKOUT SUMMARY */}
              <div className="p-4 bg-white border-t space-y-4 shadow-[0_-4px_10px_rgba(0,0,0,0.02)]">
                <div className="flex justify-between items-center text-xs font-bold text-slate-500">
                  <span>{lang === 'ar' ? 'المجموع' : 'Subtotal'}</span>
                  <span>{calculateSubtotal().toLocaleString()} {curr}</span>
                </div>
                
                <div className="grid grid-cols-3 gap-3">
                   <div className="space-y-1">
                      <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'خصم' : 'Disc'}</label>
                      <input 
                        type="number"
                        value={discount}
                        onChange={(e) => setDiscount(e.target.value)}
                        className="w-full p-2 bg-rose-50/50 border border-rose-100 rounded-xl text-xs font-bold outline-none text-rose-500 focus:ring-2 focus:ring-rose-200 transition-all text-center"
                      />
                   </div>
                   <div className="space-y-1 text-center">
                      <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'ضريبة' : 'Tax'}</label>
                      <input 
                        type="number"
                        value={taxRate}
                        onChange={(e) => setTaxRate(parseFloat(e.target.value) || 0)}
                        className="w-full p-2 bg-blue-50/50 border border-blue-100 rounded-xl text-xs font-bold outline-none text-blue-500 focus:ring-2 focus:ring-blue-200 transition-all text-center"
                      />
                   </div>
                   <div className="space-y-1 font-black text-right">
                      <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'الإجمالي' : 'Total'}</label>
                      <div className="text-xl text-slate-900 leading-none font-mono tracking-tight">{totalAmount.toLocaleString()} {curr}</div>
                   </div>
                </div>

                {/* Split Payments List */}
                {payments.length > 0 && (
                  <div className="space-y-1.5 pt-2 border-t border-slate-50">
                    <div className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'المدفوعات' : 'Payments Added'}</div>
                    <div className="space-y-1">
                      {payments.map((p, idx) => (
                        <div key={idx} className="flex justify-between items-center bg-green-50/50 p-2 rounded-xl text-[11px] border border-green-100/50">
                          <div className="flex items-center gap-2">
                            <CheckCircle2 size={12} className="text-green-500"/>
                            <span className="font-bold">
                              {p.method === 'cash' ? (lang === 'ar' ? 'نقدي' : 'Cash') : 
                               p.method === 'card' ? (lang === 'ar' ? 'فيزا' : 'Visa') : 
                               p.method === 'bank' ? (lang === 'ar' ? 'تحويل' : 'Bank') : 
                               p.method === 'vodafone' ? (lang === 'ar' ? 'فودافون' : 'Vodafone') : 'Insta'}
                            </span>
                          </div>
                          <div className="flex items-center gap-2">
                            <span className="font-black text-green-600">{p.amount.toLocaleString()} {curr}</span>
                            <button onClick={() => removePayment(idx)} className="text-rose-400 hover:text-rose-600">
                              <XCircle size={14}/>
                            </button>
                          </div>
                        </div>
                      ))}
                    </div>
                  </div>
                )}

                <div className="pt-2 border-t border-slate-100 flex justify-between items-center">
                   <div>
                      <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest mb-1">{lang === 'ar' ? 'المتبقي' : 'Remaining'}</p>
                      <p className={`text-lg font-black leading-none font-mono tracking-tight ${remainingAmount > 0 ? 'text-rose-600' : 'text-green-600'}`}>
                        {remainingAmount.toLocaleString()} {curr}
                      </p>
                   </div>
                   <div className="flex items-center gap-2">
                     <button 
                       onClick={() => setPaidAmount(remainingAmount > 0 ? remainingAmount.toString() : '0')}
                       className="px-3 py-2.5 rounded-xl text-[11px] font-black uppercase transition-all bg-emerald-50 text-emerald-700 border border-emerald-100 hover:bg-emerald-100 shadow-sm active:scale-95 flex items-center gap-1.5"
                     >
                       <CheckCircle2 size={14}/>
                       {lang === 'ar' ? 'باقي المبلغ' : 'Exact Rest'}
                     </button>
                     <button 
                      onClick={() => setShowNumpad(!showNumpad)}
                      className={`px-4 py-2.5 rounded-xl text-[11px] font-black uppercase transition-all shadow-md active:scale-95 flex items-center gap-2 ${showNumpad ? 'bg-indigo-600 text-white' : 'bg-white text-indigo-600 border border-indigo-100 hover:bg-indigo-50'}`}
                     >
                       {showNumpad ? <Delete size={16}/> : <Hash size={16}/>}
                       {lang === 'ar' ? 'لوحة الدفع' : 'Payment Pad'}
                     </button>
                   </div>
                </div>

                <button 
                  onClick={async () => {
                    const res = await handleSaveSales();
                    if (res) clearSale();
                  }}
                  className="w-full bg-green-600 text-white py-4 rounded-2xl font-black text-sm shadow-xl shadow-green-200 hover:bg-green-700 transition-all flex items-center justify-center gap-3 active:scale-95 group mt-4 mb-4"
                >
                  <CheckCircle2 size={24} className="group-hover:scale-110 transition-transform" />
                  {lang === 'ar' ? 'إتمام وحفظ الفاتورة' : 'Complete & Save Invoice'}
                </button>

                {/* NUMPAD & SPLIT PAYMENT METHODS (Conditional) */}
                {showNumpad && (
                  <div className="space-y-3 bg-slate-50 p-3 rounded-2xl border border-slate-100 animate-in slide-in-from-bottom-5 duration-300">
                    <div className="flex items-center gap-2">
                       <div className="flex-1 bg-white p-3 rounded-xl border-2 border-green-500 flex justify-between items-center shadow-inner">
                          <span className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'إدخال مبلغ' : 'Amount'}</span>
                          <span className="text-xl font-black text-green-700">{paidAmount || '0'}</span>
                       </div>
                    </div>

                    <div className="grid grid-cols-3 gap-1">
                      {[1, 2, 3, 4, 5, 6, 7, 8, 9, '.', 0].map(val => (
                        <button
                          key={val}
                          onClick={() => {
                            if (val === '.') { if (!paidAmount.includes('.')) setPaidAmount(p => p + '.'); }
                            else { setPaidAmount(p => p + val); }
                          }}
                          className="bg-white p-3 rounded-xl font-black text-lg border border-slate-200 hover:bg-slate-100 transition-all active:scale-90"
                        >
                          {val}
                        </button>
                      ))}
                      <button onClick={() => setPaidAmount(prev => prev.slice(0, -1))} className="bg-slate-200 p-3 rounded-xl flex items-center justify-center hover:bg-slate-300">
                        <Delete size={20}/>
                      </button>
                      <button onClick={() => setPaidAmount('')} className="bg-rose-100 text-rose-700 p-3 rounded-xl font-black text-xs hover:bg-rose-200 col-span-3">
                        {lang === 'ar' ? 'مسح' : 'CLS'}
                      </button>
                    </div>

                    <div className="grid grid-cols-5 gap-1.5">
                       {[
                         { id: 'cash', labAr: 'نقدي', labEn: 'Cash', color: 'bg-green-600' },
                         { id: 'vodafone', labAr: 'فودافون', labEn: 'VF Cash', color: 'bg-rose-600' },
                         { id: 'instapay', labAr: 'انستا', labEn: 'Insta', color: 'bg-purple-600' },
                         { id: 'bank', labAr: 'بنك', labEn: 'Bank', color: 'bg-indigo-600' },
                         { id: 'card', labAr: 'فيزا', labEn: 'Visa', color: 'bg-blue-600' }
                       ].map(m => (
                         <button
                           key={m.id}
                           onClick={() => addPayment(m.id)}
                           className={`p-2 rounded-lg text-white font-black text-[10px] shadow-sm transform transition-all active:scale-95 ${m.color}`}
                         >
                           {lang === 'ar' ? m.labAr : m.labEn}
                         </button>
                                ))
                    }
                  </div>
                </div>
              )}
            </div>
          </div>
        </div>
      </Card>
      )}

      {/* Filter Toolbar */}
      {!showForm && (
        <div className="flex flex-wrap gap-3 mb-6 bg-slate-50 p-4 rounded-2xl border-2 border-slate-100 items-end">
          <div className="flex-1 min-w-[200px] space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">{t.customer}</label>
            <div className="relative">
              <Search className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" size={14}/>
              <input 
                value={searchCustomer}
                onChange={(e) => setSearchCustomer(e.target.value)}
                className="w-full pl-9 pr-4 py-2 bg-white border border-slate-200 rounded-xl text-xs focus:ring-4 focus:ring-green-100 transition-all outline-none"
                placeholder={t.searchCustomer}
              />
            </div>
          </div>
          <div className="space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">{t.fromDate}</label>
            <input 
              type="date"
              value={startDate}
              onChange={(e) => setStartDate(e.target.value)}
              className="w-full px-4 py-2 bg-white border border-slate-200 rounded-xl text-xs focus:ring-4 focus:ring-green-100 transition-all outline-none"
            />
          </div>
          <div className="space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">{t.toDate}</label>
            <input 
              type="date"
              value={endDate}
              onChange={(e) => setEndDate(e.target.value)}
              className="w-full px-4 py-2 bg-white border border-slate-200 rounded-xl text-xs focus:ring-4 focus:ring-green-100 transition-all outline-none"
            />
          </div>
          <button 
            onClick={() => { setStartDate(""); setEndDate(""); setSearchCustomer(""); }}
            className="p-2.5 bg-slate-200 text-slate-500 rounded-xl hover:bg-slate-300 transition-all"
          >
            <Trash2 size={16}/>
          </button>
        </div>
      )}

      <div className="border rounded-xl overflow-hidden shadow-sm overflow-x-auto">
        {salesTab === 'history' ? (
        <table className="w-full text-sm">
          <thead className="bg-slate-50 border-b">
            <tr className="text-slate-500 font-bold whitespace-nowrap">
              <th className="p-4 text-right cursor-pointer hover:bg-slate-100 transition-colors" onClick={() => toggleSort('invoiceNo')}>
                <div className="flex items-center gap-1">
                  {t.invoiceNo}
                  {sortField === 'invoiceNo' && (sortOrder === 'asc' ? <ArrowUp size={12}/> : <ArrowDown size={12}/>)}
                </div>
              </th>
              <th className="p-4 text-right cursor-pointer hover:bg-slate-100 transition-colors" onClick={() => toggleSort('customerName')}>
                <div className="flex items-center gap-1">
                  {t.customer}
                  {sortField === 'customerName' && (sortOrder === 'asc' ? <ArrowUp size={12}/> : <ArrowDown size={12}/>)}
                </div>
              </th>
              <th className="p-4 text-right cursor-pointer hover:bg-slate-100 transition-colors" onClick={() => toggleSort('createdAt')}>
                <div className="flex items-center gap-1">
                  {t.date}
                  {sortField === 'createdAt' && (sortOrder === 'asc' ? <ArrowUp size={12}/> : <ArrowDown size={12}/>)}
                </div>
              </th>
              <th className="p-4 text-right">{lang === 'ar' ? 'الدفع' : 'Payment'}</th>
              <th className="p-4 text-right cursor-pointer hover:bg-slate-100 transition-colors" onClick={() => toggleSort('total')}>
                <div className="flex items-center gap-1">
                  {t.amount}
                  {sortField === 'total' && (sortOrder === 'asc' ? <ArrowUp size={12}/> : <ArrowDown size={12}/>)}
                </div>
              </th>
              <th className="p-4 text-center">{t.actions}</th>
            </tr>
          </thead>
          <tbody>
            {(filteredSales || []).map((sale) => (
              <tr key={sale.id} className="border-b hover:bg-slate-50/50 transition-colors group">
                <td className="p-4 font-mono text-xs font-black text-slate-600">{sale.invoiceNo}</td>
                <td className="p-4 font-black text-slate-800">{sale.customerName}</td>
                <td className="p-4 text-slate-400 text-xs font-bold">
                  {sale.createdAt?.toDate ? sale.createdAt.toDate().toLocaleDateString() : '...'}
                </td>
                <td className="p-4">
                   <span className="text-[10px] font-black uppercase bg-slate-100 px-2 py-1 rounded text-slate-500">
                     {sale.paymentMethod || (lang === 'ar' ? 'نقدي' : 'Cash')}
                   </span>
                </td>
                <td className="p-4 font-black text-green-600">{sale.total?.toLocaleString()} {curr}</td>
                <td className="p-4">
                   <div className="flex justify-center gap-1">
                      <button 
                        onClick={() => {
                          const element = document.getElementById(`invoice-render-${sale.id}`);
                          if (element) {
                            const printWindow = printFrameRef.current?.contentWindow;
                            if (printWindow) {
                              printWindow.document.open();
                              printWindow.document.write(`<html><head><title>Print</title></head><body>${element.innerHTML}</body></html>`);
                              printWindow.document.close();
                              printWindow.focus();
                              printWindow.print();
                            }
                          }
                        }}
                        className="p-2 text-slate-300 hover:text-green-600 hover:bg-green-50 rounded-lg transition-all"
                      >
                        <Printer size={16}/>
                      </button>
                      <button 
                        onClick={async () => {
                           if (window.confirm(lang === 'ar' ? 'هل أنت متأكد من حذف هذه الفاتورة؟' : 'Are you sure you want to delete this invoice?')) {
                             try { await deleteDoc(doc(db, "sales", sale.id)); } catch(e) {}
                           }
                        }}
                        className="p-2 text-slate-300 hover:text-red-500 hover:bg-red-50 rounded-lg transition-all"
                      >
                        <Trash2 size={16}/>
                      </button>
                   </div>
                </td>
              </tr>
            ))}
            {(!filteredSales || filteredSales.length === 0) && (
              <tr>
                <td colSpan={6} className="p-16 text-center text-slate-400 bg-slate-50">
                   <ShoppingCart className="mx-auto opacity-10 mb-2" size={48}/>
                   <p className="font-bold uppercase tracking-widest text-[10px]">{t.noData}</p>
                </td>
              </tr>
            )}
          </tbody>
        </table>
        ) : (
        <table className="w-full text-sm">
          <thead className="bg-slate-50 border-b">
            <tr className="text-slate-500 font-bold whitespace-nowrap">
              <th className="p-4 text-right">{t.invoiceNo}</th>
              <th className="p-4 text-right">{t.customer}</th>
              <th className="p-4 text-right">{t.date}</th>
              <th className="p-4 text-right">{lang === 'ar' ? 'السبب' : 'Reason'}</th>
              <th className="p-4 text-right">{t.amount}</th>
              <th className="p-4 text-center">{t.actions}</th>
            </tr>
          </thead>
          <tbody>
            {(returns || []).map((ret) => (
              <tr key={ret.id} className="border-b hover:bg-rose-50/10 transition-colors group">
                <td className="p-4 font-mono text-xs font-black text-rose-600">{ret.originalInvoiceNo}</td>
                <td className="p-4 font-black text-slate-800">{ret.customerName}</td>
                <td className="p-4 text-slate-400 text-xs font-bold">
                  {ret.createdAt?.toDate ? ret.createdAt.toDate().toLocaleDateString() : '...'}
                </td>
                <td className="p-4 text-xs italic text-slate-500">{ret.reason}</td>
                <td className="p-4 font-black text-rose-600">{ret.total?.toLocaleString()} {curr}</td>
                <td className="p-4">
                   <div className="flex justify-center gap-1">
                      <button 
                        onClick={async () => {
                           if (window.confirm(lang === 'ar' ? 'هل أنت متأكد من حذف هذا السجل؟' : 'Are you sure you want to delete this record?')) {
                             try { await deleteDoc(doc(db, "sales_returns", ret.id)); } catch(e) {}
                           }
                        }}
                        className="p-2 text-slate-300 hover:text-red-500 hover:bg-red-50 rounded-lg transition-all"
                      >
                        <Trash2 size={16}/>
                      </button>
                   </div>
                </td>
              </tr>
            ))}
            {(!returns || returns.length === 0) && (
              <tr>
                <td colSpan={6} className="p-16 text-center text-slate-400 bg-slate-50">
                   <RefreshCcw className="mx-auto opacity-10 mb-2" size={48}/>
                   <p className="font-bold uppercase tracking-widest text-[10px]">{t.noReturns}</p>
                </td>
              </tr>
            )}
          </tbody>
        </table>
        )}
      </div>

      {/* HIDDEN RENDER TARGETS */}
      <iframe ref={printFrameRef} style={{ display: 'none' }} title="Print Frame" />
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
    </Card>
  );
});

const SuppliersView = memo(({ lang, currency }: { lang: 'ar' | 'en', currency?: string }) => {
  const t = translations[lang];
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
  const [balanceType, setBalanceType] = useState<'credit' | 'debit'>('credit'); // Credit: we owe them, Debit: they owe us
  const [selectedSupplierForStatement, setSelectedSupplierForStatement] = useState<any>(null);

  useEffect(() => {
    // We get suppliers from a dedicated collection or infer from purchases
    // For better management, let's use a "suppliers" collection
    const unsubSuppliers = onSnapshot(collection(db, "suppliers"), (snapshot) => {
      setSuppliers(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });

    const unsubPurchases = onSnapshot(collection(db, "purchases"), (snapshot) => {
      setPurchases(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });

    const unsubPayments = onSnapshot(collection(db, "supplierPayments"), (snapshot) => {
      setSupplierPayments(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });

    return () => { unsubSuppliers(); unsubPurchases(); unsubPayments(); };
  }, []);

  const handleAddSupplier = async () => {
    if (!newSupplierName) return;
    try {
      await addDoc(collection(db, "suppliers"), {
        name: newSupplierName,
        phone: newSupplierPhone,
        address: newSupplierAddress,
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
    } catch (err) {
      handleFirestoreError(err, OperationType.CREATE, "suppliers");
    }
  };

  const getSupplierStats = (supplier: any) => {
    const supplierPurchases = purchases.filter(p => p.supplierName === supplier.name);
    const supplierExtraPayments = supplierPayments.filter(p => p.supplierName === supplier.name);
    
    const totalPurchased = supplierPurchases.reduce((sum, p) => sum + (p.total || 0), 0);
    const totalPaidInPurchases = supplierPurchases.reduce((sum, p) => sum + (p.paidAmount || 0), 0);
    const totalExtraPayments = supplierExtraPayments.reduce((sum, p) => sum + (p.amount || 0), 0);
    
    const totalPaid = totalPaidInPurchases + totalExtraPayments;
    
    // Calculate current balance
    // Start with opening balance
    let balance = (supplier.openingBalance || 0) * (supplier.balanceType === 'credit' ? 1 : -1);
    // Add net debt from purchases (Total - Paid)
    balance += (totalPurchased - totalPaid);
    
    return { 
      totalPurchased, 
      totalPaid, 
      totalExtraPayments,
      balance,
      balanceLabel: balance >= 0 ? (lang === 'ar' ? 'دائن' : 'Credit') : (lang === 'ar' ? 'مدين' : 'Debit')
    };
  };

  const handleRecordPayment = async () => {
    if (!showPaymentModal || !paymentAmount) return;
    try {
      await addDoc(collection(db, "supplierPayments"), {
        supplierId: showPaymentModal.id,
        supplierName: showPaymentModal.name,
        amount: parseFloat(paymentAmount) || 0,
        note: paymentNote,
        createdAt: serverTimestamp()
      });
      setShowPaymentModal(null);
      setPaymentAmount("");
      setPaymentNote("");
      alert(lang === 'ar' ? "تم تسجيل الدفعة بنجاح" : "Payment recorded successfully");
    } catch (err) {
      handleFirestoreError(err, OperationType.CREATE, "supplierPayments");
    }
  };

  const handleDeleteSupplier = async (id: string) => {
    if (!window.confirm(lang === 'ar' ? 'حذف المورد؟' : 'Delete supplier?')) return;
    try {
      await deleteDoc(doc(db, "suppliers", id));
    } catch (err) {
      handleFirestoreError(err, OperationType.DELETE, "suppliers/" + id);
    }
  };

  return (
    <div className="space-y-8 animate-in fade-in slide-in-from-bottom-4 duration-700">
      <div className="flex flex-col md:flex-row justify-between items-start md:items-center gap-4 bg-white/50 backdrop-blur-xl p-6 rounded-[2rem] border border-white shadow-sm">
         <div>
            <h3 className="font-black text-3xl text-slate-900 tracking-tight flex items-center gap-3">
               <div className="w-2 h-8 bg-indigo-600 rounded-full shadow-[0_0_15px_rgba(79,70,229,0.3)]"></div>
               {lang === 'ar' ? 'إدارة الموردين' : 'Supplier Management'}
            </h3>
            <p className="text-slate-400 font-bold text-xs mt-1 uppercase tracking-widest">{lang === 'ar' ? 'متابعة حسابات الموردين وفواتير الشراء' : 'Manage supplier accounts and purchase invoices'}</p>
         </div>
         <button 
           onClick={() => setShowAdd(!showAdd)}
           className={`${showAdd ? 'bg-slate-900' : 'bg-indigo-600 shadow-indigo-100 shadow-xl'} text-white px-8 py-4 rounded-2xl font-black transition-all hover:opacity-90 active:scale-95 flex items-center gap-2`}
         >
           {showAdd ? (lang === 'ar' ? 'إلغاء' : 'Cancel') : (
             <><PlusCircle size={18}/> {lang === 'ar' ? 'إضافة مورد جديد' : 'New Supplier'}</>
           )}
         </button>
      </div>

      {showAdd && (
        <Card className="p-8 bg-white/80 backdrop-blur-xl border-none shadow-[0_20px_50px_rgba(0,0,0,0.04)] rounded-[2.5rem] animate-in zoom-in-95 duration-500">
           <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6">
              <div className="space-y-2">
                 <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">{lang === 'ar' ? 'اسم المورد' : 'Supplier Name'}</label>
                 <input 
                   value={newSupplierName}
                   onChange={e => setNewSupplierName(e.target.value)}
                   className="w-full px-4 py-3.5 bg-slate-50 border border-slate-100 rounded-2xl text-sm font-bold focus:ring-4 focus:ring-indigo-100 transition-all outline-none"
                   placeholder={lang === 'ar' ? "مثال: شركة النصر" : "e.g. Al-Nasr Co."}
                 />
              </div>
              <div className="space-y-2">
                 <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">{lang === 'ar' ? 'رقم الهاتف' : 'Phone'}</label>
                 <input 
                   value={newSupplierPhone}
                   onChange={e => setNewSupplierPhone(e.target.value)}
                   className="w-full px-4 py-3.5 bg-slate-50 border border-slate-100 rounded-2xl text-sm font-bold focus:ring-4 focus:ring-indigo-100 transition-all outline-none"
                   placeholder="01xxxxxxxxx"
                 />
              </div>
              <div className="space-y-2 md:col-span-2">
                 <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">{lang === 'ar' ? 'العنوان' : 'Address'}</label>
                 <input 
                   value={newSupplierAddress}
                   onChange={e => setNewSupplierAddress(e.target.value)}
                   className="w-full px-4 py-3.5 bg-slate-50 border border-slate-100 rounded-2xl text-sm font-bold focus:ring-4 focus:ring-indigo-100 transition-all outline-none"
                   placeholder={lang === 'ar' ? "العنوان بالتفصيل" : "Detailed Address"}
                 />
              </div>
              <div className="space-y-2">
                 <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">{lang === 'ar' ? 'الرصيد الافتتاحي' : 'Opening Balance'}</label>
                 <input 
                   type="number"
                   value={openingBalance}
                   onChange={e => setOpeningBalance(e.target.value)}
                   className="w-full px-4 py-3.5 bg-slate-50 border border-slate-100 rounded-2xl text-sm font-bold focus:ring-4 focus:ring-indigo-100 transition-all outline-none"
                 />
              </div>
              <div className="space-y-2">
                 <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">{lang === 'ar' ? 'نوع الرصيد' : 'Balance Type'}</label>
                 <select 
                   value={balanceType}
                   onChange={e => setBalanceType(e.target.value as any)}
                   className="w-full px-4 py-3.5 bg-slate-50 border border-slate-100 rounded-2xl text-sm font-bold focus:ring-4 focus:ring-indigo-100 transition-all outline-none"
                 >
                   <option value="credit">{lang === 'ar' ? 'دائن (له أموال)' : 'Credit (Supplier is Owed)'}</option>
                   <option value="debit">{lang === 'ar' ? 'مدين (عليه أموال)' : 'Debit (Supplier Owes Us)'}</option>
                 </select>
              </div>
           </div>
           <button 
             onClick={handleAddSupplier}
             className="w-full bg-slate-900 text-white p-5 rounded-2xl font-black mt-8 hover:bg-slate-800 transition-all shadow-xl shadow-slate-200 flex items-center justify-center gap-3"
           >
             <Save size={20}/>
             {lang === 'ar' ? 'حفظ المورد' : 'Save Supplier'}
           </button>
        </Card>
      )}

      {/* SUPPLIERS TABLE */}
      <Card className="border-none shadow-[0_20px_50px_rgba(0,0,0,0.04)] rounded-[2.5rem] overflow-hidden bg-white">
        <div className="overflow-x-auto">
          <table className="w-full text-sm text-right">
            <thead className="bg-slate-50/50">
              <tr className="text-slate-400 font-black uppercase text-[10px] tracking-widest">
                <th className="px-6 py-5">{lang === 'ar' ? 'المورد' : 'Supplier'}</th>
                <th className="px-6 py-5">{lang === 'ar' ? 'الهاتف' : 'Phone'}</th>
                <th className="px-6 py-5">{lang === 'ar' ? 'العنوان' : 'Address'}</th>
                <th className="px-6 py-5 text-center">{lang === 'ar' ? 'الرصيد الحالي' : 'Current Balance'}</th>
                <th className="px-6 py-5 text-center">{lang === 'ar' ? 'إجراءات' : 'Actions'}</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-50">
              {suppliers.map(s => {
                const stats = getSupplierStats(s);
                return (
                  <tr key={s.id} className="hover:bg-indigo-50/10 transition-colors group">
                    <td className="px-6 py-5">
                       <div className="flex items-center gap-3">
                          <div className="w-10 h-10 rounded-xl bg-indigo-50 text-indigo-600 flex items-center justify-center font-black text-sm uppercase">
                             {(s.name || 'S').charAt(0)}
                          </div>
                          <span className="font-black text-slate-900">{s.name}</span>
                       </div>
                    </td>
                    <td className="px-6 py-5 text-slate-500 font-bold">{s.phone || '---'}</td>
                    <td className="px-6 py-5 text-slate-400 text-xs font-medium truncate max-w-[200px]">{s.address || '---'}</td>
                    <td className="px-6 py-5 text-center">
                      <div className="flex flex-col items-center gap-1">
                        <span className={`text-lg font-black tracking-tight ${stats.balance > 0 ? 'text-rose-600' : stats.balance < 0 ? 'text-emerald-600' : 'text-slate-300'}`}>
                          {Math.abs(stats.balance).toLocaleString()} <span className="text-[10px] text-slate-300 ml-0.5">{curr}</span>
                        </span>
                        <span className="text-[9px] font-black uppercase tracking-widest text-slate-400 opacity-60">
                          {stats.balanceLabel}
                        </span>
                      </div>
                    </td>
                    <td className="px-6 py-5">
                      <div className="flex items-center justify-center gap-2 opacity-0 group-hover:opacity-100 transition-all transform group-hover:translate-x-0 translate-x-4">
                        <button 
                          onClick={() => setShowPaymentModal(s)}
                          className="flex items-center gap-1 px-4 py-2 bg-emerald-50 text-emerald-600 rounded-xl text-[10px] font-black hover:bg-emerald-600 hover:text-white transition-all shadow-sm"
                        >
                          <DollarSign size={14}/>
                          {lang === 'ar' ? 'سداد' : 'Pay'}
                        </button>
                        <button 
                          onClick={() => setSelectedSupplierForStatement(s)}
                          className="flex items-center gap-1 px-4 py-2 bg-indigo-50 text-indigo-600 rounded-xl text-[10px] font-black hover:bg-indigo-600 hover:text-white transition-all shadow-sm"
                        >
                          <FileText size={14}/>
                          {lang === 'ar' ? 'كشف حساب' : 'Statement'}
                        </button>
                        <button 
                          onClick={() => handleDeleteSupplier(s.id)}
                          className="p-2 text-slate-300 hover:text-rose-500 rounded-xl transition-all"
                        >
                          <Trash2 size={16}/>
                        </button>
                      </div>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
        {suppliers.length === 0 && (
          <div className="py-24 text-center">
             <div className="w-20 h-20 bg-slate-50 rounded-full flex items-center justify-center mx-auto mb-6">
                <UsersIcon className="text-slate-200" size={40}/>
             </div>
             <p className="text-xs text-slate-400 font-black uppercase tracking-widest">No suppliers found</p>
          </div>
        )}
      </Card>

      {/* SUPPLIER STATEMENT MODAL */}
      {selectedSupplierForStatement && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-[60] flex items-center justify-center p-4 overflow-y-auto">
          <Card className="w-full max-w-4xl bg-white shadow-2xl animate-in zoom-in-95 duration-200 max-h-[90vh] flex flex-col">
            <div className="p-4 border-b flex justify-between items-center shrink-0">
               <h3 className="font-black text-slate-800 flex items-center gap-2 uppercase tracking-tight">
                  <FileText className="text-indigo-600" size={20}/>
                  {lang === 'ar' ? `كشف حساب : ${selectedSupplierForStatement.name}` : `Statement: ${selectedSupplierForStatement.name}`}
               </h3>
               <button 
                 onClick={() => setSelectedSupplierForStatement(null)}
                 className="p-2 hover:bg-slate-100 rounded-full transition-all text-slate-400"
               >
                  <X size={20}/>
               </button>
            </div>
            
            <div className="p-6 overflow-y-auto flex-1 space-y-6">
               {/* Summary Stats */}
               <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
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
                  <div className="border rounded-xl overflow-hidden">
                    <table className="w-full text-xs text-right">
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

  useEffect(() => {
    const unsubCustomers = onSnapshot(collection(db, "customers"), (snapshot) => {
      setCustomers(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });
    const unsubSales = onSnapshot(collection(db, "sales"), (snapshot) => {
      setSales(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });
    const unsubPayments = onSnapshot(collection(db, "customerPayments"), (snapshot) => {
      setCustomerPayments(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });
    return () => { unsubCustomers(); unsubSales(); unsubPayments(); };
  }, []);

  const getCustomerStats = (customer: any) => {
    const custSales = sales.filter(s => s.customerName === customer.name);
    const custPayments = customerPayments.filter(p => p.customerName === customer.name);
    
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
  };

  const handleAddCustomer = async () => {
    if (!newCustomerName) return;
    const customerData = {
      name: newCustomerName,
      phone: newCustomerPhone,
      country: newCustomerCountry,
      province: newCustomerProvince,
      city: newCustomerCity,
      street: newCustomerStreet,
      openingBalance: parseFloat(openingBalance) || 0,
      balanceType,
      updatedAt: serverTimestamp()
    };
    try {
      if (editingId) {
        await updateDoc(doc(db, "customers", editingId), customerData);
        alert(lang === 'ar' ? "تم التحديث" : "Updated");
      } else {
        await addDoc(collection(db, "customers"), { ...customerData, createdAt: serverTimestamp() });
        alert(lang === 'ar' ? "تم الإضافة" : "Added");
      }
      resetForm();
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, "customers");
    }
  };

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
    setNewCustomerName(c.name);
    setNewCustomerPhone(c.phone || "");
    setNewCustomerCountry(c.country || "Egypt");
    setNewCustomerProvince(c.province || "");
    setNewCustomerCity(c.city || "");
    setNewCustomerStreet(c.street || "");
    setOpeningBalance(c.openingBalance?.toString() || "0");
    setBalanceType(c.balanceType || 'debit');
    setShowAdd(true);
  };

  const handleDeleteCustomer = async (id: string) => {
    if (!window.confirm(lang === 'ar' ? 'حذف؟' : 'Delete?')) return;
    try {
      await deleteDoc(doc(db, "customers", id));
    } catch (err) {
      handleFirestoreError(err, OperationType.DELETE, "customers/" + id);
    }
  };

  const handleRecordPayment = async () => {
    if (!showPaymentModal || !paymentAmount) return;
    try {
      await addDoc(collection(db, "customerPayments"), {
        customerId: showPaymentModal.id,
        customerName: showPaymentModal.name,
        amount: parseFloat(paymentAmount) || 0,
        note: paymentNote,
        createdAt: serverTimestamp()
      });
      setShowPaymentModal(null);
      setPaymentAmount("");
      setPaymentNote("");
      alert(lang === 'ar' ? "تم التحصيل" : "Collected");
    } catch (err) {
      handleFirestoreError(err, OperationType.WRITE, "customerPayments");
    }
  };

  const handleSendInvoice = (c: any) => {
    const stats = getCustomerStats(c);
    const text = lang === 'ar' 
      ? `مرحباً ${c.name}, رصيدكم الحالي هو ${Math.abs(stats.balance)} ${curr} (${stats.balanceLabel})`
      : `Hello ${c.name}, your current balance is ${Math.abs(stats.balance)} ${curr} (${stats.balanceLabel})`;
    window.open(`https://wa.me/${c.phone}?text=${encodeURIComponent(text)}`);
  };

  const filteredCustomers = customers.filter(c => 
    c.name.toLowerCase().includes(searchTerm.toLowerCase())
  );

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
        {selectedCustomerForStatement && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-[60] flex items-center justify-center p-4 overflow-y-auto">
          <Card className="w-full max-w-4xl bg-white shadow-2xl animate-in zoom-in-95 duration-200 max-h-[90vh] flex flex-col">
            <div className="p-4 border-b flex justify-between items-center shrink-0">
               <h3 className="font-black text-slate-800 flex items-center gap-2 uppercase tracking-tight">
                  <FileText className="text-indigo-600" size={20}/>
                  {lang === 'ar' ? `كشف حساب : ${selectedCustomerForStatement.name}` : `Statement: ${selectedCustomerForStatement.name}`}
               </h3>
               <button 
                 onClick={() => setSelectedCustomerForStatement(null)}
                 className="p-2 hover:bg-slate-100 rounded-full transition-all text-slate-400"
               >
                  <X size={20}/>
               </button>
            </div>
            
            <div className="p-6 overflow-y-auto flex-1 space-y-6">
               {/* Summary Stats */}
               <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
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
                  <div className="border rounded-xl overflow-hidden">
                    <table className="w-full text-xs text-right">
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
    </div>
  );
});

const PurchasesView = memo(({ lang, currency }: { lang: 'ar' | 'en', currency?: string }) => {
  const t = translations[lang];
  const curr = currency || "EGP";
  const [purchases, setPurchases] = useState<any[]>([]);
  const [products, setProducts] = useState<any[]>([]);
  const [suppliers, setSuppliers] = useState<any[]>([]);
  const [categories, setCategories] = useState<any[]>([]);
  const [safes, setSafes] = useState<any[]>([]);
  const [selectedSafeId, setSelectedSafeId] = useState<string>("");
  const [selectedCategory, setSelectedCategory] = useState<string>("all");
  const [productSearch, setProductSearch] = useState("");
  const [showForm, setShowForm] = useState(false);
  const [editingId, setEditingId] = useState<string | null>(null);

  // Form fields
  const [supplier, setSupplier] = useState("");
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

    const unsubCats = onSnapshot(collection(db, "categories"), (snapshot) => {
      setCategories(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });
    
    const unsubSafes = onSnapshot(collection(db, "safes"), (snapshot) => {
      setSafes(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });

    return () => { unsubscribe(); unsubProd(); unsubSupp(); unsubCats(); unsubSafes(); };
  }, []);

  const calculateSubtotal = () => selectedItems.reduce((sum, item) => sum + (item.price * item.quantity), 0);
  const calculateTotal = () => {
    const sub = calculateSubtotal();
    const withTax = sub + (sub * (taxVal / 100));
    return withTax - discountVal;
  };

  const handleAddItem = (productId: string) => {
    const prod = products.find(p => p.id === productId);
    if (!prod) return;
    const existing = selectedItems.find(item => item.productId === productId);
    if (existing) {
      setSelectedItems(selectedItems.map(item => 
        item.productId === productId ? { ...item, quantity: item.quantity + 1 } : item
      ));
    } else {
      setSelectedItems([...selectedItems, { productId, name: prod.name, price: prod.purchasePrice || 0, quantity: 1 }]);
    }
  };

  const handleRemoveItem = (productId: string) => {
    setSelectedItems(selectedItems.filter(item => item.productId !== productId));
  };

  const resetForm = () => {
    setEditingId(null);
    setSupplier("");
    setSelectedItems([]);
    setTaxRate("");
    setDiscount("");
    setPaidAmount("");
    setStatus('received');
    setShowForm(false);
  };

  const handleDeletePurchase = async (id: string) => {
    if (!window.confirm(lang === 'ar' ? 'هل أنت متأكد من حذف هذه الفاتورة؟' : 'Are you sure you want to delete this invoice?')) return;
    try {
      await deleteDoc(doc(db, "purchases", id));
      alert(lang === 'ar' ? "تم الحذف بنجاح" : "Deleted successfully");
    } catch (err: any) {
      handleFirestoreError(err, OperationType.DELETE, "purchases/" + id);
    }
  };

  const handleSavePurchase = async () => {
    if (!supplier || selectedItems.length === 0) {
      alert(lang === 'ar' ? "برجاء اختيار مورد وأصناف" : "Please select supplier and items");
      return;
    }
    
    const total = calculateTotal();
    const remaining = total - paidVal;
    
    try {
      // AUTO-ADD SUPPLIER IF NEW
      const supplierExists = suppliers.some(s => s.name.trim().toLowerCase() === supplier.trim().toLowerCase());
      if (!supplierExists) {
        await addDoc(collection(db, "suppliers"), {
          name: supplier.trim(),
          createdAt: serverTimestamp()
        });
      }

      const purchaseData = {
        supplierName: supplier,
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
      } else {
        const orderNo = `PUR-${Date.now().toString().slice(-6)}`;
        await addDoc(collection(db, "purchases"), { 
          ...purchaseData,
          orderNo, 
          createdAt: serverTimestamp() 
        });

        // INCREASE STOCK
        for (const item of selectedItems) {
          const prodRef = doc(db, "products", item.productId);
          const prodDoc = products.find(p => p.id === item.productId);
          if (prodDoc) {
            await updateDoc(prodRef, {
              quantity: (prodDoc.quantity || 0) + item.quantity
            });
          }
        }
      }
      resetForm();
      alert(lang === 'ar' ? "تم حفظ فاتورة المشتريات بنجاح" : "Purchase invoice saved successfully");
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
    <Card className="p-4 border-2 border-slate-100">
      <div className="flex justify-between items-center mb-4">
        <h3 className="font-bold text-lg flex items-center gap-2 text-amber-700">
          <ShoppingCart size={20}/> {t.purchases}
        </h3>
        <button 
          onClick={() => {
            if (showForm) resetForm();
            else setShowForm(true);
          }}
          className="bg-amber-600 text-white px-4 py-2.5 rounded-xl text-sm font-black flex items-center gap-2 hover:bg-amber-700 transition-all shadow-md active:scale-95"
        >
          {showForm ? (lang === 'ar' ? 'إغلاق' : 'Close') : (
            <> <ShoppingCart size={16}/> {t.newOrder} </>
          )}
        </button>
      </div>

      {showForm && (
        <Card className="p-6 mb-6 bg-white border-2 border-amber-100 shadow-xl animate-in fade-in slide-in-from-top-4 duration-300">
          <div className="flex-1 flex overflow-hidden">
            {/* LEFT SIDEBAR: CATEGORIES */}
            <div className="w-28 md:w-36 bg-gray-50 border-r flex flex-col overflow-y-auto scrollbar-hide py-4 space-y-3 p-3 shrink-0">
              <button 
                onClick={() => setSelectedCategory("all")}
                className={`p-4 rounded-2xl text-center transition-all ${selectedCategory === 'all' ? 'bg-amber-600 text-white shadow-lg scale-105' : 'bg-white text-slate-500 border border-slate-200 hover:bg-slate-100 shadow-sm'}`}
              >
                <div className="text-[11px] font-black uppercase tracking-wider">{lang === 'ar' ? 'الكل' : 'All'}</div>
              </button>
              {categories.map(cat => (
                <button 
                  key={cat.id}
                  onClick={() => setSelectedCategory(cat.name)}
                  className={`p-4 rounded-2xl text-center transition-all ${selectedCategory === cat.name ? 'bg-amber-600 text-white shadow-lg scale-105' : 'bg-white text-slate-500 border border-slate-200 hover:bg-slate-100 shadow-sm'}`}
                >
                  <div className="text-[11px] font-black uppercase tracking-wider truncate">{cat.name}</div>
                </button>
              ))}
            </div>

            {/* MIDDLE: PRODUCT GRID */}
            <div className="flex-1 overflow-y-auto p-4 flex flex-col gap-4 bg-slate-50">
              <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                <div className="space-y-4">
                  <input 
                    value={productSearch}
                    onChange={(e) => setProductSearch(e.target.value)}
                    className="w-full p-3 border-2 border-slate-100 rounded-xl text-sm bg-slate-50 focus:ring-4 focus:ring-amber-100 outline-none"
                    placeholder={lang === 'ar' ? "ابحث بالاسم" : "Search by name"}
                  />
                  <div className="bg-white rounded-xl shadow-sm border overflow-hidden max-h-96 overflow-y-auto">
                    <table className="w-full text-sm text-right">
                        <thead className="bg-slate-50 text-slate-500 font-bold uppercase text-xs">
                          <tr><th className="p-2">{lang === 'ar' ? 'المنتج' : 'Product'}</th><th className="p-2">{lang === 'ar' ? 'السعر' : 'Price'}</th><th className="p-2"></th></tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                            {products
                              .filter(p => (selectedCategory === 'all' || p.category === selectedCategory) && 
                                           (p.name.toLowerCase().includes(productSearch.toLowerCase())))
                              .map(p => (
                                <tr key={p.id} className="hover:bg-slate-50">
                                    <td className="p-2 font-black">{p.name}</td>
                                    <td className="p-2 font-bold text-amber-600">{p.purchasePrice || 0} {curr}</td>
                                    <td className="p-2"><button onClick={() => handleAddItem(p.id)} className="bg-amber-100 text-amber-700 px-3 py-1 rounded-lg text-xs font-black">{lang === 'ar' ? 'إضافة' : 'Add'}</button></td>
                                </tr>
                            ))}
                        </tbody>
                    </table>
                  </div>
                </div>

                <div className="space-y-4">
                  <div className="space-y-1">
                    <label className="text-xs font-black text-slate-500 uppercase tracking-widest">{t.supplier}</label>
                      <input 
                        value={supplier} 
                        onChange={e => setSupplier(e.target.value)}
                        list="suppliers-list"
                        className="w-full p-3 border-2 border-slate-100 rounded-xl text-sm bg-slate-50 focus:bg-white focus:ring-4 focus:ring-amber-100 focus:border-amber-500 transition-all outline-none" 
                        placeholder={lang === 'ar' ? "اسم المورد" : "Supplier Name"}
                      />
                      <datalist id="suppliers-list">
                        {suppliers.map(s => (
                          <option key={s.id} value={s.name} />
                        ))}
                      </datalist>
                  </div>
                  <div className="space-y-1">
                    <label className="text-xs font-black text-slate-500 uppercase tracking-widest">{lang === 'ar' ? 'الخزنة' : 'Safe'}</label>
                    <select
                      value={selectedSafeId}
                      onChange={(e) => setSelectedSafeId(e.target.value)}
                      className="w-full p-3 border-2 border-slate-100 rounded-xl text-sm bg-slate-50 outline-none focus:border-amber-500 transition-all font-bold"
                    >
                      <option value="">{lang === 'ar' ? 'اختر خزنة' : 'Select Safe'}</option>
                      {safes.map(s => <option key={s.id} value={s.name}>{s.name}</option>)}
                    </select>
                  </div>
                  <div className="space-y-1">
                    <label className="text-xs font-black text-slate-500 uppercase tracking-widest">{lang === 'ar' ? 'الضريبة (%)' : 'Tax (%)'}</label>
                    <input 
                      type="number"
                      value={taxRate}
                      onChange={(e) => setTaxRate(e.target.value)}
                      className="w-full p-3 border-2 border-slate-100 rounded-xl text-sm bg-slate-50 outline-none"
                    />
                   </div>
                   <div className="space-y-1">
                    <label className="text-xs font-black text-slate-500 uppercase tracking-widest">{lang === 'ar' ? 'خصم مالي' : 'Discount'}</label>
                    <input 
                      type="number"
                      value={discount}
                      onChange={(e) => setDiscount(e.target.value)}
                      className="w-full p-3 border-2 border-slate-100 rounded-xl text-sm bg-slate-50 outline-none"
                    />
                   </div>
                   <div className="space-y-1">
                      <label className="text-xs font-black text-slate-500 uppercase tracking-widest">{lang === 'ar' ? 'المبلغ المدفوع للمورد' : 'Paid to Supplier'}</label>
                      <input 
                        type="number"
                        value={paidAmount}
                        onChange={(e) => setPaidAmount(e.target.value)}
                        className="w-full p-3 border-2 border-amber-200 rounded-xl text-lg font-black bg-amber-50 focus:bg-white outline-none"
                        placeholder="0.00"
                      />
                   </div>
                </div>
              </div>
            </div>
          </div>
          
          {/* ITEM LIST */}
          <div className="bg-slate-50 rounded-2xl p-4 border-2 border-slate-100 mb-6">
            <h4 className="font-bold text-xs mb-3 text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'الأصناف' : 'Items'}</h4>
            <div className="space-y-2">
              {selectedItems.map((item) => (
                <div key={item.productId} className="flex justify-between items-center bg-white p-3 rounded-xl border border-slate-100 shadow-sm">
                  <div className="flex-1">
                    <p className="font-black text-sm">{item.name}</p>
                    <input 
                      type="number"
                      value={item.price}
                      onChange={(e) => {
                        const price = parseFloat(e.target.value) || 0;
                        setSelectedItems(selectedItems.map(i => i.productId === item.productId ? { ...i, price } : i));
                      }}
                      className="text-[10px] text-amber-600 font-bold border-b border-transparent focus:border-amber-300 outline-none w-24"
                    />
                    <span className="text-[10px] text-slate-400"> {curr} x {item.quantity}</span>
                  </div>
                  <div className="flex items-center gap-4">
                    <div className="flex items-center gap-2 bg-slate-100 rounded-xl p-1 shadow-inner">
                      <button onClick={() => {
                        setSelectedItems(selectedItems.map(i => i.productId === item.productId ? { ...i, quantity: Math.max(1, i.quantity - 1) } : i))
                      }} className="w-10 h-10 flex items-center justify-center bg-white rounded-lg shadow-sm font-black text-slate-600 hover:bg-slate-50 active:bg-slate-100">-</button>
                      <span className="w-10 text-center font-black text-sm">{item.quantity}</span>
                      <button onClick={() => {
                        setSelectedItems(selectedItems.map(i => i.productId === item.productId ? { ...i, quantity: i.quantity + 1 } : i))
                      }} className="w-10 h-10 flex items-center justify-center bg-white rounded-lg shadow-sm font-black text-slate-600 hover:bg-slate-50 active:bg-slate-100">+</button>
                    </div>
                    <button onClick={() => handleRemoveItem(item.productId)} className="p-2 text-red-300 hover:text-red-500 transition-colors">
                      <Trash2 size={18}/>
                    </button>
                  </div>
                </div>
              ))}
            </div>
          </div>

          <div className="flex flex-col md:flex-row justify-between items-center gap-4 bg-amber-50 rounded-2xl p-6 border-b-4 border-amber-200">
             <div className="text-center md:text-right">
                <p className="text-xs font-bold text-amber-600 uppercase mb-1">{lang === 'ar' ? 'إجمالي الفاتورة' : 'Invoice Total'}</p>
                <p className="text-4xl font-black text-amber-800">{calculateTotal().toLocaleString()} <span className="text-sm">{curr}</span></p>
                <p className="text-[10px] font-black text-red-500 uppercase mt-1">
                   {lang === 'ar' ? 'المتبقي للمورد' : 'Remaining to Supplier'}: {(calculateTotal() - paidAmount).toLocaleString()} {curr}
                </p>
             </div>
             <div className="flex gap-2 w-full md:w-auto">
                <button 
                  onClick={resetForm}
                  className="flex-1 md:flex-none px-6 py-4 bg-slate-200 text-slate-600 rounded-2xl font-black text-sm hover:bg-slate-300 transition-all"
                >
                  {lang === 'ar' ? 'إلغاء' : 'Cancel'}
                </button>
                <button 
                  onClick={handleSavePurchase}
                  className="flex-[2] md:flex-none px-12 py-4 bg-amber-600 text-white rounded-2xl font-black text-sm shadow-xl hover:bg-amber-700 transition-all active:scale-[0.98]"
                >
                  {t.addPurchase}
                </button>
             </div>
          </div>
        </Card>
      )}

      <div className="border rounded-xl overflow-hidden shadow-sm overflow-x-auto">
        <table className="w-full text-sm">
          <thead className="bg-slate-50 border-b">
            <tr className="text-slate-500 font-bold whitespace-nowrap">
              <th className="p-4 text-right">{t.orderNo}</th>
              <th className="p-4 text-right">{t.supplier}</th>
              <th className="p-4 text-right">{t.date}</th>
              <th className="p-4 text-right">{lang === 'ar' ? 'الحالة' : 'Status'}</th>
              <th className="p-4 text-right">{t.amount}</th>
              <th className="p-4 text-center">{t.actions}</th>
            </tr>
          </thead>
          <tbody>
            {purchases.map((purchase) => (
              <tr key={purchase.id} className="border-b hover:bg-slate-50/80 transition-colors group">
                <td className="p-4">
                  <span className="font-mono text-xs text-amber-600 font-black bg-amber-50 px-2 py-1 rounded-md">{purchase.orderNo}</span>
                </td>
                <td className="p-4 font-black">{purchase.supplierName}</td>
                <td className="p-4 text-slate-400 text-xs font-bold whitespace-nowrap">
                  {purchase.createdAt?.toDate ? purchase.createdAt.toDate().toLocaleDateString() : '...'}
                </td>
                <td className="p-4">
                   <span className={`px-2 py-1 rounded-full text-[10px] font-black uppercase tracking-tighter ${
                     purchase.status === 'received' ? 'bg-green-100 text-green-700' : 
                     purchase.status === 'returned' ? 'bg-red-100 text-red-700' : 'bg-amber-100 text-amber-700'
                   }`}>
                     {lang === 'ar' 
                      ? (purchase.status === 'received' ? 'مستلم' : purchase.status === 'returned' ? 'مرتجع' : 'معلق') 
                      : purchase.status || 'pending'
                     }
                   </span>
                </td>
                <td className="p-4">
                  <p className="font-black text-amber-800 text-base">{purchase.total?.toLocaleString() || purchase.amount?.toLocaleString()} {curr}</p>
                  {purchase.remainingAmount > 0 && (
                    <p className="text-[9px] bg-red-100 text-red-600 px-1 rounded font-black inline-block mt-1">
                      {lang === 'ar' ? 'متبقي' : 'Debt'}: {purchase.remainingAmount.toLocaleString()}
                    </p>
                  )}
                </td>
                <td className="p-4">
                  <div className="flex justify-center gap-1">
                    {purchase.status !== 'returned' && (
                      <button onClick={() => handleReturnAction(purchase)} className="p-2 text-slate-400 hover:text-red-500 hover:bg-red-50 rounded-lg transition-all" title={lang === 'ar' ? 'مرتجع' : 'Return'}>
                        <RefreshCcw size={16}/>
                      </button>
                    )}
                    <button 
                      onClick={() => handleDeletePurchase(purchase.id)}
                      className="p-2 text-slate-300 hover:text-red-500 hover:bg-red-50 rounded-lg transition-all"
                      title={t.delete}
                    >
                      <Trash2 size={16}/>
                    </button>
                  </div>
                </td>
              </tr>
            ))}
            {purchases.length === 0 && (
              <tr>
                <td colSpan={6} className="p-16 text-center text-slate-400 bg-slate-50">
                  <ShoppingCart className="mx-auto opacity-10 mb-2" size={48}/>
                  <p className="font-bold uppercase tracking-widest text-[10px]">{lang === 'ar' ? 'لا توجد مشتريات حالياً' : 'No purchases found'}</p>
                </td>
              </tr>
            )}
          </tbody>
        </table>
      </div>
    </Card>
  );
});

const ExpensesView = memo(({ lang, currency }: { lang: 'ar' | 'en', currency?: string }) => {
  const curr = currency || "EGP";
  const [expenses, setExpenses] = useState<any[]>([]);
  const [searchTerm, setSearchTerm] = useState("");
  const [filterCategory, setFilterCategory] = useState("all");
  const [expenseCategories] = useState<string[]>(
    lang === 'ar' 
      ? ["إيجار", "رواتب", "كهرباء ومياه", "إعلانات", "صيانة", "أخرى"] 
      : ["Rent", "Salaries", "Utilities", "Advertising", "Maintenance", "Others"]
  );
  
  const [showForm, setShowForm] = useState(false);
  const [category, setCategory] = useState(expenseCategories[0]);
  const [amount, setAmount] = useState("");
  const [date, setDate] = useState(new Date().toISOString().split('T')[0]);
  const [description, setDescription] = useState("");
  const [loading, setLoading] = useState(false);

  useEffect(() => {
    const q = query(collection(db, "expenses"), orderBy("date", "desc"));
    const unsubscribe = onSnapshot(q, (snapshot) => {
      setExpenses(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    }, (error) => {
      handleFirestoreError(error, OperationType.GET, "expenses");
    });
    return () => unsubscribe();
  }, []);

  const filteredExpenses = expenses.filter(exp => {
    const matchesSearch = exp.description?.toLowerCase().includes(searchTerm.toLowerCase()) || 
                          exp.category?.toLowerCase().includes(searchTerm.toLowerCase());
    const matchesCategory = filterCategory === "all" || exp.category === filterCategory;
    return matchesSearch && matchesCategory;
  });

  const getStats = () => {
    const now = new Date();
    const currentMonth = now.getMonth();
    const currentYear = now.getFullYear();

    const thisMonthTotal = expenses
      .filter(e => {
        const d = new Date(e.date);
        return d.getMonth() === currentMonth && d.getFullYear() === currentYear;
      })
      .reduce((sum, e) => sum + (e.amount || 0), 0);

    const lastMonthTotal = expenses
      .filter(e => {
        const d = new Date(e.date);
        let lm = currentMonth - 1;
        let ly = currentYear;
        if (lm < 0) { lm = 11; ly--; }
        return d.getMonth() === lm && d.getFullYear() === ly;
      })
      .reduce((sum, e) => sum + (e.amount || 0), 0);

    return { thisMonthTotal, lastMonthTotal };
  };

  const stats = getStats();

  const handleAddExpense = async (e: React.FormEvent) => {
    e.preventDefault();
    const cleanAmount = parseFloat(amount);
    if (!amount || cleanAmount <= 0) return;
    
    setLoading(true);
    try {
      await addDoc(collection(db, "expenses"), {
        category,
        amount: cleanAmount,
        date,
        description,
        createdAt: serverTimestamp()
      });
      
      // Reset form
      setAmount("");
      setDescription("");
      setDate(new Date().toISOString().split('T')[0]);
      setShowForm(false);
    } catch (err) {
      handleFirestoreError(err, OperationType.CREATE, "expenses");
    } finally {
      setLoading(false);
    }
  };

  const handleDeleteExpense = async (id: string) => {
    if (!window.confirm(lang === 'ar' ? "هل أنت متأكد من الحذف؟" : "Are you sure you want to delete?")) return;
    try {
      await deleteDoc(doc(db, "expenses", id));
    } catch (err) {
      handleFirestoreError(err, OperationType.DELETE, "expenses/" + id);
    }
  };

  return (
    <div className="space-y-6">
      <div className="flex justify-between items-center bg-white p-6 rounded-2xl shadow-sm border border-slate-100">
        <div className="flex items-center gap-4">
          <div className="p-3 bg-red-50 rounded-xl">
            <Wallet className="text-red-500" size={28}/>
          </div>
          <div>
            <h3 className="font-black text-xl text-slate-800 tracking-tight">
              {lang === 'ar' ? 'إدارة المصروفات' : 'Expenses Management'}
            </h3>
            <p className="text-xs text-slate-400 font-bold uppercase tracking-widest">{expenses.length} {lang === 'ar' ? 'عملية مسجلة' : 'Expenses recorded'}</p>
          </div>
        </div>
        <button 
          onClick={() => setShowForm(!showForm)}
          className="bg-slate-900 text-white px-6 py-2.5 rounded-xl text-sm font-black shadow-xl shadow-slate-100 hover:bg-slate-800 transition-all active:scale-95 flex items-center gap-2"
        >
          {showForm ? <X size={18}/> : <Plus size={18}/>}
          {showForm ? (lang === 'ar' ? 'إلغاء' : 'Cancel') : (lang === 'ar' ? 'إضافة مصروف' : 'New Expense')}
        </button>
      </div>

      {/* STATS CARDS */}
      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
        <Card className="p-6 bg-gradient-to-br from-white to-red-50 border-none shadow-sm relative overflow-hidden">
          <div className="relative z-10">
            <p className="text-[10px] font-black text-red-400 uppercase tracking-widest mb-1">{lang === 'ar' ? 'مصروفات الشهر الحالي' : 'Current Month Expenses'}</p>
            <h4 className="text-3xl font-black text-slate-800 mb-2">
              {stats.thisMonthTotal.toLocaleString()} <span className="text-sm font-light">{curr}</span>
            </h4>
            <div className={`text-[10px] font-bold px-2 py-0.5 rounded-full inline-block ${stats.thisMonthTotal > stats.lastMonthTotal ? 'bg-red-100 text-red-600' : 'bg-green-100 text-green-600'}`}>
              {stats.thisMonthTotal > stats.lastMonthTotal ? (lang === 'ar' ? 'أعلى من الشهر الماضي' : 'Higher than last month') : (lang === 'ar' ? 'أقل من الشهر الماضي' : 'Lower than last month')}
            </div>
          </div>
          <TrendingUp className="absolute top-4 right-4 text-red-100" size={60} />
        </Card>
        
        <Card className="p-6 bg-white border-none shadow-sm flex items-center justify-between">
           <div>
             <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest mb-1">{lang === 'ar' ? 'مصروفات الشهر الماضي' : 'Last Month Expenses'}</p>
             <h4 className="text-2xl font-black text-slate-500 italic">
               {stats.lastMonthTotal.toLocaleString()} <span className="text-sm font-light leading-none">{curr}</span>
             </h4>
           </div>
           <div className="w-12 h-12 bg-slate-50 rounded-full flex items-center justify-center text-slate-300">
             <Calendar size={24}/>
           </div>
        </Card>
      </div>

      {showForm && (
        <Card className="p-8 bg-white border-2 border-red-50 shadow-xl shadow-red-50/50 animate-in fade-in slide-in-from-top-4 duration-500 rounded-2xl">
           <h4 className="text-xs font-black text-red-500 uppercase tracking-wider mb-6 flex items-center gap-2">
             <Plus className="bg-red-50 p-1 rounded-full" size={24}/>
             {lang === 'ar' ? 'تفاصيل المصروف الجديد' : 'New Expense Details'}
           </h4>
           <form onSubmit={handleAddExpense} className="space-y-6">
              <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
                <div className="space-y-2">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest ml-1">{lang === 'ar' ? 'الفئة' : 'Category'}</label>
                    <div className="relative group">
                      <Tag className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-300 group-focus-within:text-red-500 transition-colors" size={18}/>
                      <select 
                        value={category}
                        onChange={e => setCategory(e.target.value)}
                        className="w-full pl-10 pr-4 py-3 bg-slate-50 border-2 border-transparent focus:border-red-100 focus:bg-white rounded-xl text-sm font-bold focus:ring-4 focus:ring-red-500/5 outline-none transition-all appearance-none"
                      >
                        {expenseCategories.map(cat => <option key={cat} value={cat}>{cat}</option>)}
                      </select>
                    </div>
                </div>
                <div className="space-y-2">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest ml-1">{lang === 'ar' ? 'المبلغ' : 'Amount'}</label>
                    <div className="relative group">
                      <DollarSign className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-300 group-focus-within:text-red-500 transition-colors" size={18}/>
                      <input 
                        type="number"
                        step="0.01"
                        required
                        value={amount}
                        onChange={e => setAmount(e.target.value)}
                        className="w-full pl-10 pr-4 py-3 bg-slate-50 border-2 border-transparent focus:border-red-100 focus:bg-white rounded-xl text-lg font-black focus:ring-4 focus:ring-red-500/5 outline-none transition-all"
                        placeholder="0.00"
                      />
                    </div>
                </div>
                <div className="space-y-2">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest ml-1">{lang === 'ar' ? 'التاريخ' : 'Date'}</label>
                    <div className="relative group">
                      <Calendar className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-300 group-focus-within:text-red-500 transition-colors" size={18}/>
                      <input 
                        type="date"
                        required
                        value={date}
                        onChange={e => setDate(e.target.value)}
                        className="w-full pl-10 pr-4 py-3 bg-slate-50 border-2 border-transparent focus:border-red-100 focus:bg-white rounded-xl text-sm font-bold focus:ring-4 focus:ring-red-500/5 outline-none transition-all"
                      />
                    </div>
                </div>
              </div>
              <div className="space-y-2">
                  <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest ml-1">{lang === 'ar' ? 'الوصف / ملاحظات' : 'Description / Notes'}</label>
                  <textarea 
                    value={description}
                    onChange={e => setDescription(e.target.value)}
                    className="w-full p-4 bg-slate-50 border-2 border-transparent focus:border-red-100 focus:bg-white rounded-xl text-sm focus:ring-4 focus:ring-red-500/5 outline-none transition-all min-h-[100px] resize-none"
                    placeholder={lang === 'ar' ? "اكتب هنا أي تفاصيل إضافية عن العملية..." : "Write any additional details about the transaction here..."}
                  />
              </div>
              <button 
                type="submit" 
                disabled={loading}
                className="w-full bg-red-600 text-white p-4 rounded-xl text-sm font-black hover:bg-red-700 transition-all shadow-xl shadow-red-100 active:scale-[0.98] disabled:opacity-50 flex items-center justify-center gap-3"
              >
                {loading ? <div className="w-5 h-5 border-2 border-white/30 border-t-white rounded-full animate-spin"/> : <Save size={20}/>}
                {loading ? (lang === 'ar' ? 'جاري الحفظ...' : 'Saving...') : (lang === 'ar' ? 'حفظ المصروف' : 'Save Expense')}
              </button>
           </form>
        </Card>
      )}

      {/* FILTER & SEARCH BAR */}
      <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
        <div className="md:col-span-2 relative group">
          <Search className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400 group-focus-within:text-red-500 transition-colors" size={20}/>
          <input 
            value={searchTerm}
            onChange={e => setSearchTerm(e.target.value)}
            className="w-full pl-12 pr-4 py-3 bg-white border rounded-2xl text-sm focus:ring-4 focus:ring-red-500/5 focus:border-red-100 outline-none shadow-sm transition-all"
            placeholder={lang === 'ar' ? 'ابحث عن مصروف بالوصف أو الفئة...' : 'Search expenses by description or category...'}
          />
        </div>
        <div className="relative group">
          <Filter className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400 group-focus-within:text-red-500 transition-colors" size={18}/>
          <select 
            value={filterCategory}
            onChange={e => setFilterCategory(e.target.value)}
            className="w-full pl-12 pr-4 py-3 bg-white border rounded-2xl text-sm font-bold focus:ring-4 focus:ring-red-500/5 focus:border-red-100 outline-none shadow-sm transition-all appearance-none"
          >
            <option value="all">{lang === 'ar' ? 'كل التصنيفات' : 'All Categories'}</option>
            {expenseCategories.map(cat => <option key={cat} value={cat}>{cat}</option>)}
          </select>
        </div>
      </div>

      <Card className="overflow-hidden border-none shadow-sm rounded-2xl">
        <div className="overflow-x-auto">
          <table className="w-full text-right" dir={lang === 'ar' ? 'rtl' : 'ltr'}>
            <thead>
              <tr className="bg-slate-50 border-b text-slate-500 text-[10px] font-black uppercase tracking-widest">
                <th className="p-5">{lang === 'ar' ? 'التاريخ' : 'Date'}</th>
                <th className="p-5">{lang === 'ar' ? 'الفئة' : 'Category'}</th>
                <th className="p-5">{lang === 'ar' ? 'الوصف' : 'Description'}</th>
                <th className="p-5">{lang === 'ar' ? 'المبلغ' : 'Amount'}</th>
                <th className="p-5 text-center">{lang === 'ar' ? 'إجراءات' : 'Actions'}</th>
              </tr>
            </thead>
            <tbody className="text-sm divide-y divide-slate-50">
              {filteredExpenses.map((exp) => (
                <tr key={exp.id} className="hover:bg-slate-50/50 transition-colors group">
                  <td className="p-5 font-bold text-slate-600">{exp.date}</td>
                  <td className="p-5">
                    <span className="bg-red-50 text-red-600 px-3 py-1.5 rounded-lg text-[10px] font-black uppercase tracking-tight">
                      {exp.category}
                    </span>
                  </td>
                  <td className="p-5 text-slate-500 max-w-xs truncate">{exp.description || '-'}</td>
                  <td className="p-5">
                    <span className="font-black text-red-600 text-lg">
                      {exp.amount.toLocaleString()} <span className="text-[10px] font-normal opacity-50">{curr}</span>
                    </span>
                  </td>
                  <td className="p-5 text-center">
                    <button 
                      onClick={() => handleDeleteExpense(exp.id)}
                      className="p-2.5 text-slate-200 hover:text-red-500 hover:bg-red-50 rounded-xl transition-all"
                    >
                      <Trash2 size={18}/>
                    </button>
                  </td>
                </tr>
              ))}
              {filteredExpenses.length === 0 && (
                <tr>
                  <td colSpan={5} className="p-20 text-center">
                    <div className="flex flex-col items-center gap-4 opacity-20">
                      <Wallet size={64}/>
                      <p className="text-xs font-black uppercase tracking-[0.2em]">
                        {lang === 'ar' ? 'لا توجد نتائج مطابقة' : 'No matching results'}
                      </p>
                    </div>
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
      
      <div className="bg-white rounded-xl shadow-sm border overflow-hidden">
        <table className="w-full text-sm text-right">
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

const AccountsView = memo(({ lang, currency }: { lang: 'ar' | 'en', currency?: string }) => {
  const [accounts, setAccounts] = useState<any[]>([]);
  const [transactions, setTransactions] = useState<any[]>([]);
  const [activeTab, setActiveTab] = useState<'overview' | 'accounts' | 'transactions' | 'vouchers'>('overview');
  const [isAddAccountOpen, setIsAddAccountOpen] = useState(false);
  const [isVoucherOpen, setIsVoucherOpen] = useState(false);
  const [voucherType, setVoucherType] = useState<'receipt' | 'payment' | 'transfer'>('receipt');
  const [accountFilter, setAccountFilter] = useState<string>('');
  
  const curr = currency || "EGP";

  useEffect(() => {
    const unsubAccounts = onSnapshot(collection(db, "fin_accounts"), (snapshot) => {
      setAccounts(snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() })));
    });
    const unsubTransactions = onSnapshot(collection(db, "fin_transactions"), (snapshot) => {
      const data = snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() }));
      setTransactions(data.sort((a: any, b: any) => 
        (b.createdAt?.seconds || 0) - (a.createdAt?.seconds || 0)
      ));
    });
    return () => { unsubAccounts(); unsubTransactions(); };
  }, []);

  const totalBalance = accounts.reduce((acc, accnt) => acc + (accnt.balance || 0), 0);
  const cashAccounts = accounts.filter(a => a.type === 'cash');
  const bankAccounts = accounts.filter(a => a.type === 'bank');

  const handleAddAccount = async (e: React.FormEvent<HTMLFormElement>) => {
    e.preventDefault();
    const formData = new FormData(e.currentTarget);
    const newAccount = {
      name: formData.get('name'),
      type: formData.get('type'),
      currency: curr,
      balance: parseFloat(formData.get('initialBalance') as string) || 0,
      initialBalance: parseFloat(formData.get('initialBalance') as string) || 0,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    };
    try {
      await addDoc(collection(db, "fin_accounts"), newAccount);
      setIsAddAccountOpen(false);
    } catch (err) {
      console.error(err);
    }
  };

  const handleAddVoucher = async (e: React.FormEvent<HTMLFormElement>) => {
    e.preventDefault();
    const formData = new FormData(e.currentTarget);
    const amount = parseFloat(formData.get('amount') as string);
    const accountId = formData.get('accountId') as string;
    const toAccountId = formData.get('toAccountId') as string;
    const description = formData.get('description') as string;
    const date = formData.get('date') as string;

    try {
      const batch = writeBatch(db);
      
      const transRef = doc(collection(db, "fin_transactions"));
      const voucherData = {
        type: voucherType,
        amount,
        accountId,
        toAccountId: voucherType === 'transfer' ? toAccountId : null,
        description,
        date: date || new Date().toISOString().split('T')[0],
        createdAt: serverTimestamp(),
      };
      batch.set(transRef, voucherData);

      // Update source account
      const sourceAcc = accounts.find(a => a.id === accountId);
      if (sourceAcc) {
        const sourceRef = doc(db, "fin_accounts", accountId);
        const newBalance = voucherType === 'receipt' ? sourceAcc.balance + amount : sourceAcc.balance - amount;
        batch.update(sourceRef, { balance: newBalance, updatedAt: serverTimestamp() });
      }

      // If transfer, update target account
      if (voucherType === 'transfer' && toAccountId) {
        const targetAcc = accounts.find(a => a.id === toAccountId);
        if (targetAcc) {
          const targetRef = doc(db, "fin_accounts", toAccountId);
          batch.update(targetRef, { balance: targetAcc.balance + amount, updatedAt: serverTimestamp() });
        }
      }

      await batch.commit();
      setIsVoucherOpen(false);
    } catch (err) {
      console.error(err);
    }
  };

  return (
    <div className="space-y-6">
      <Card className="p-6 border-none shadow-xl bg-gradient-to-br from-slate-900 to-slate-800 text-white rounded-3xl relative overflow-hidden">
        <div className="relative z-10">
          <div className="flex justify-between items-start mb-8">
            <div>
              <p className="text-slate-400 text-xs font-black uppercase tracking-widest mb-1">{lang === 'ar' ? 'إجمالي الأرصدة المالية' : 'Total Financial Liquidity'}</p>
              <h2 className="text-5xl font-black">{totalBalance.toLocaleString()} <span className="text-xl font-normal opacity-50">{curr}</span></h2>
            </div>
            <div className="flex gap-2">
              <button 
                onClick={() => { setVoucherType('receipt'); setIsVoucherOpen(true); }}
                className="p-4 bg-emerald-500 hover:bg-emerald-600 rounded-2xl shadow-xl shadow-emerald-500/20 transition-all group"
              >
                <Plus size={24} className="group-hover:scale-110 transition-transform"/>
              </button>
              <button 
                onClick={() => { setVoucherType('payment'); setIsVoucherOpen(true); }}
                className="p-4 bg-rose-500 hover:bg-rose-600 rounded-2xl shadow-xl shadow-rose-500/20 transition-all group"
              >
                <Minus size={24} className="group-hover:scale-110 transition-transform"/>
              </button>
              <button 
                onClick={() => { setVoucherType('transfer'); setIsVoucherOpen(true); }}
                className="p-4 bg-indigo-500 hover:bg-indigo-600 rounded-2xl shadow-xl shadow-indigo-500/20 transition-all group"
              >
                <ArrowLeftRight size={24} className="group-hover:scale-110 transition-transform"/>
              </button>
            </div>
          </div>

          <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
             <div className="p-4 bg-white/5 rounded-2xl border border-white/10">
                <p className="text-[10px] font-black text-white/30 uppercase mb-1">{lang === 'ar' ? 'النقدية بالصندوق' : 'Cash on Hand'}</p>
                <p className="font-black text-emerald-400">{cashAccounts.reduce((s, a) => s + (a.balance || 0), 0).toLocaleString()} {curr}</p>
             </div>
             <div className="p-4 bg-white/5 rounded-2xl border border-white/10">
                <p className="text-[10px] font-black text-white/30 uppercase mb-1">{lang === 'ar' ? 'الأرصدة البنكية' : 'Bank Balances'}</p>
                <p className="font-black text-indigo-400">{bankAccounts.reduce((s, a) => s + (a.balance || 0), 0).toLocaleString()} {curr}</p>
             </div>
             <div className="p-4 bg-white/5 rounded-2xl border border-white/10">
                <p className="text-[10px] font-black text-white/30 uppercase mb-1">{lang === 'ar' ? 'الحسابات النشطة' : 'Active Accounts'}</p>
                <p className="font-black">{accounts.length}</p>
             </div>
             <div className="p-4 bg-white/5 rounded-2xl border border-white/10">
                <p className="text-[10px] font-black text-white/30 uppercase mb-1">{lang === 'ar' ? 'حركات اليوم' : 'Daily Entries'}</p>
                <p className="font-black">{transactions.filter(t => t.date === new Date().toISOString().split('T')[0]).length}</p>
             </div>
          </div>
        </div>
        <div className="absolute top-0 right-0 p-8 opacity-10 pointer-events-none">
          <PieChart size={240} className="rotate-12"/>
        </div>
      </Card>

      <div className="flex gap-2 p-1 bg-slate-100 rounded-2xl w-fit">
        {[
          { id: 'overview', name: lang === 'ar' ? 'نظرة عامة' : 'Overview', icon: <LayoutDashboard size={14}/> },
          { id: 'accounts', name: lang === 'ar' ? 'الحسابات والبنوك' : 'Accounts & Banks', icon: <Building2 size={14}/> },
          { id: 'transactions', name: lang === 'ar' ? 'سجل الحركات' : 'Transactions', icon: <History size={14}/> },
        ].map(tab => (
          <button
            key={tab.id}
            onClick={() => setActiveTab(tab.id as any)}
            className={`px-6 py-2 rounded-xl text-xs font-black uppercase tracking-tight flex items-center gap-2 transition-all ${activeTab === tab.id ? 'bg-white text-indigo-600 shadow-sm' : 'text-slate-500 hover:bg-white/50'}`}
          >
            {tab.icon} {tab.name}
          </button>
        ))}
      </div>

      {activeTab === 'overview' && (
        <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
          <Card className="lg:col-span-2 p-6 border-2 border-slate-50 shadow-sm rounded-3xl">
             <div className="flex justify-between items-center mb-6">
                <h3 className="font-black text-slate-800 uppercase tracking-widest text-xs">{lang === 'ar' ? 'توزيع الأرصدة' : 'Balance Distribution'}</h3>
                <TrendingUp size={16} className="text-emerald-500"/>
             </div>
             <div className="space-y-4">
                {accounts.sort((a, b) => b.balance - a.balance).slice(0, 5).map(acc => (
                  <div key={acc.id} className="group cursor-pointer">
                    <div className="flex justify-between items-center mb-1">
                      <span className="text-xs font-bold text-slate-600">{acc.name}</span>
                      <span className="text-xs font-black text-slate-800">{acc.balance.toLocaleString()} {curr}</span>
                    </div>
                    <div className="h-1.5 bg-slate-100 rounded-full overflow-hidden">
                      <div 
                        className={`h-full rounded-full transition-all duration-500 ${acc.type === 'cash' ? 'bg-emerald-400' : 'bg-indigo-400'}`}
                        style={{ width: `${Math.min(100, (acc.balance / (totalBalance || 1)) * 100)}%` }}
                      ></div>
                    </div>
                  </div>
                ))}
             </div>
          </Card>
          
          <Card className="p-6 border-2 border-slate-50 shadow-sm rounded-3xl bg-indigo-600 text-white">
             <h3 className="font-black uppercase tracking-widest text-xs text-white/50 mb-6">{lang === 'ar' ? 'إجراءات سريعة' : 'Quick Actions'}</h3>
             <div className="grid grid-cols-1 gap-2">
                <button 
                  onClick={() => setIsAddAccountOpen(true)}
                  className="w-full p-4 bg-white/10 hover:bg-white/20 rounded-2xl flex items-center justify-between transition-all"
                >
                  <span className="text-sm font-black">{lang === 'ar' ? 'فتح حساب / خزينة جديدة' : 'New Account/Safe'}</span>
                  <PlusCircle size={18}/>
                </button>
                <div className="h-px bg-white/10 my-2"></div>
                <button 
                   onClick={() => { setVoucherType('transfer'); setIsVoucherOpen(true); }}
                  className="w-full p-4 bg-white/10 hover:bg-white/20 rounded-2xl flex items-center justify-between transition-all"
                >
                  <span className="text-sm font-black">{lang === 'ar' ? 'تحويل بنكي / داخلي' : 'Internal Transfer'}</span>
                  <ArrowLeftRight size={18}/>
                </button>
             </div>
          </Card>
        </div>
      )}

      {activeTab === 'accounts' && (
        <Card className="p-0 border-2 border-slate-50 shadow-sm rounded-3xl overflow-hidden">
          <div className="p-6 border-b flex justify-between items-center bg-white">
            <h3 className="font-black text-slate-800 uppercase tracking-widest text-xs">{lang === 'ar' ? 'قائمة الحسابات المالية' : 'Accounts List'}</h3>
            <button 
              onClick={() => setIsAddAccountOpen(true)}
              className="p-2 bg-indigo-50 text-indigo-600 rounded-lg hover:bg-indigo-100 transition-all font-black text-[10px] uppercase tracking-tighter"
            >
              + {lang === 'ar' ? 'إضافة حساب' : 'Add Account'}
            </button>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-sm text-left rtl:text-right">
              <thead className="bg-slate-50 text-slate-400 font-black uppercase text-[10px]">
                <tr>
                  <th className="p-6">ID</th>
                  <th className="p-6">{lang === 'ar' ? 'اسم الحساب' : 'Account Name'}</th>
                  <th className="p-6">{lang === 'ar' ? 'النوع' : 'Type'}</th>
                  <th className="p-6 text-right rtl:text-left">{lang === 'ar' ? 'الرصيد الحالي' : 'Current Balance'}</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-50">
                {accounts.map(acc => (
                  <tr key={acc.id} className="hover:bg-slate-50 transition-colors">
                    <td className="p-6 font-mono text-[10px] text-slate-400">{acc.id.slice(0, 8)}</td>
                    <td className="p-6 font-black text-slate-800">{acc.name}</td>
                    <td className="p-6">
                      <span className={`px-2 py-0.5 rounded-md text-[9px] font-black uppercase ${acc.type === 'cash' ? 'bg-emerald-50 text-emerald-600' : 'bg-indigo-50 text-indigo-600'}`}>
                        {acc.type}
                      </span>
                    </td>
                    <td className="p-6 text-right rtl:text-left font-black text-slate-900">{acc.balance.toLocaleString()} {curr}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </Card>
      )}

      {activeTab === 'transactions' && (
        <Card className="p-0 border-2 border-slate-50 shadow-sm rounded-3xl overflow-hidden">
          <div className="p-6 border-b flex flex-col md:flex-row justify-between items-start md:items-center gap-4 bg-white">
            <h3 className="font-black text-slate-800 uppercase tracking-widest text-xs">{lang === 'ar' ? 'سجل الحركات' : 'Transaction History'}</h3>
            <div className="flex items-center gap-2 w-full md:w-auto">
              <Filter size={14} className="text-slate-400"/>
              <select 
                value={accountFilter}
                className="text-[10px] font-black uppercase bg-slate-50 border-none rounded-lg p-2 outline-none focus:ring-2 focus:ring-indigo-100"
                onChange={(e) => setAccountFilter(e.target.value)}
                id="account-filter"
              >
                <option value="">{lang === 'ar' ? 'كل الحسابات' : 'All Accounts'}</option>
                {accounts.map(acc => <option key={acc.id} value={acc.id}>{acc.name}</option>)}
              </select>
            </div>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-sm text-left rtl:text-right">
              <thead className="bg-slate-50 text-slate-400 font-black uppercase text-[10px]">
                <tr>
                  <th className="p-6">{lang === 'ar' ? 'التاريخ' : 'Date'}</th>
                  <th className="p-6">{lang === 'ar' ? 'النوع' : 'Type'}</th>
                  <th className="p-6">{lang === 'ar' ? 'الحساب' : 'Account'}</th>
                  <th className="p-6">{lang === 'ar' ? 'الوصف' : 'Description'}</th>
                  <th className="p-6 text-right rtl:text-left">{lang === 'ar' ? 'المبلغ' : 'Amount'}</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-50">
                {transactions.filter(t => {
                  if (!accountFilter) return true;
                  return t.accountId === accountFilter || t.toAccountId === accountFilter;
                }).map(t => (
                  <tr key={t.id} className="hover:bg-slate-50 transition-colors">
                    <td className="p-6 text-xs text-slate-500">{t.date}</td>
                    <td className="p-6">
                      <span className={`px-2 py-0.5 rounded-md text-[9px] font-black uppercase ${t.type === 'receipt' ? 'bg-emerald-50 text-emerald-600' : t.type === 'payment' ? 'bg-rose-50 text-rose-600' : 'bg-indigo-50 text-indigo-600'}`}>
                        {t.type}
                      </span>
                    </td>
                    <td className="p-6 font-bold text-slate-700">
                      {accounts.find(a => a.id === t.accountId)?.name} 
                      {t.type === 'transfer' && ` → ${accounts.find(a => a.id === t.toAccountId)?.name}`}
                    </td>
                    <td className="p-6 text-slate-500 italic text-xs">{t.description}</td>
                    <td className={`p-6 text-right rtl:text-left font-black ${t.type === 'receipt' ? 'text-emerald-600' : t.type === 'payment' ? 'text-rose-600' : 'text-slate-900'}`}>
                      {t.type === 'payment' ? '-' : '+'}{t.amount.toLocaleString()} {curr}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </Card>
      )}

      {/* Add Account Modal */}
      {isAddAccountOpen && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-[60] flex items-center justify-center p-4">
          <motion.div initial={{ scale: 0.9, opacity: 0 }} animate={{ scale: 1, opacity: 1 }}>
            <Card className="w-full max-w-md p-8 rounded-3xl shadow-2xl relative">
              <button 
                onClick={() => setIsAddAccountOpen(false)}
                className="absolute top-6 right-6 text-slate-400 hover:text-slate-600 transition-colors"
                id="close-account-modal"
              >
                <X size={20}/>
              </button>
              <h3 className="text-2xl font-black text-slate-800 mb-6 uppercase tracking-tight">
                {lang === 'ar' ? 'فتح حساب مالي' : 'New Financial Account'}
              </h3>
              <form onSubmit={handleAddAccount} className="space-y-4">
                <div className="space-y-1">
                  <label className="text-[10px] font-black uppercase text-slate-400 tracking-widest px-2">{lang === 'ar' ? 'اسم الحساب / البنك / الخزينة' : 'Account Name'}</label>
                  <input name="name" required placeholder="Main Cash, QNB, etc." className="w-full p-4 bg-slate-50 border-2 border-slate-50 rounded-2xl focus:border-indigo-500 focus:bg-white outline-none transition-all font-bold"/>
                </div>
                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-1">
                    <label className="text-[10px] font-black uppercase text-slate-400 tracking-widest px-2">{lang === 'ar' ? 'نوع الحساب' : 'Type'}</label>
                    <select name="type" className="w-full p-4 bg-slate-50 border-2 border-slate-50 rounded-2xl focus:border-indigo-500 focus:bg-white outline-none transition-all font-bold">
                      <option value="cash">{lang === 'ar' ? 'خزينة (نقدي)' : 'Cash / Safe'}</option>
                      <option value="bank">{lang === 'ar' ? 'بنك' : 'Bank Account'}</option>
                      <option value="other">{lang === 'ar' ? 'أخرى' : 'Other'}</option>
                    </select>
                  </div>
                  <div className="space-y-1">
                    <label className="text-[10px] font-black uppercase text-slate-400 tracking-widest px-2">{lang === 'ar' ? 'الرصيد الافتتاحي' : 'Initial Balance'}</label>
                    <input name="initialBalance" type="number" step="0.01" defaultValue="0" className="w-full p-4 bg-slate-50 border-2 border-slate-50 rounded-2xl focus:border-indigo-500 focus:bg-white outline-none transition-all font-bold"/>
                  </div>
                </div>
                <button type="submit" className="w-full p-5 bg-indigo-600 text-white rounded-2xl font-black shadow-xl shadow-indigo-100 hover:bg-indigo-700 transition-all uppercase mt-4">
                   {lang === 'ar' ? 'حفظ الحساب' : 'Create Account'}
                </button>
              </form>
            </Card>
          </motion.div>
        </div>
      )}

      {/* Voucher Modal */}
      {isVoucherOpen && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-[60] flex items-center justify-center p-4">
          <motion.div initial={{ scale: 0.9, opacity: 0 }} animate={{ scale: 1, opacity: 1 }}>
            <Card className="w-full max-w-lg p-8 rounded-3xl shadow-2xl relative">
              <button 
                onClick={() => setIsVoucherOpen(false)}
                className="absolute top-6 right-6 text-slate-400 hover:text-slate-600 transition-colors"
                id="close-voucher-modal"
              >
                <X size={20}/>
              </button>
              
              <div className="flex gap-2 mb-8">
                {['receipt', 'payment', 'transfer'].map(type => (
                  <button 
                    key={type}
                    onClick={() => setVoucherType(type as any)}
                    className={`px-4 py-2 rounded-full text-[10px] font-black uppercase tracking-tighter border-2 transition-all ${voucherType === type ? 'bg-slate-800 text-white border-slate-800' : 'bg-white text-slate-400 border-slate-100'}`}
                  >
                    {type}
                  </button>
                ))}
              </div>

              <h3 className="text-2xl font-black text-slate-800 mb-6 uppercase tracking-tight">
                {voucherType === 'receipt' ? (lang === 'ar' ? 'سند قبض جديد' : 'New Receipt Voucher') : 
                 voucherType === 'payment' ? (lang === 'ar' ? 'سند صرف جديد' : 'New Payment Voucher') : 
                 (lang === 'ar' ? 'أمر تحويل داخلي' : 'Internal Transfer Order')}
              </h3>
              
              <form onSubmit={handleAddVoucher} className="space-y-4">
                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-1">
                    <label className="text-[10px] font-black uppercase text-slate-400 tracking-widest px-2">{lang === 'ar' ? 'الحساب' : 'Account'}</label>
                    <select name="accountId" required className="w-full p-4 bg-slate-50 border-2 border-slate-50 rounded-2xl focus:border-indigo-500 focus:bg-white outline-none transition-all font-bold">
                      <option value="">{lang === 'ar' ? 'اختر الحساب...' : 'Select Account'}</option>
                      {accounts.map(acc => <option key={acc.id} value={acc.id}>{acc.name} ({acc.balance})</option>)}
                    </select>
                  </div>
                  {voucherType === 'transfer' && (
                    <div className="space-y-1">
                      <label className="text-[10px] font-black uppercase text-slate-400 tracking-widest px-2">{lang === 'ar' ? 'إلى الحساب' : 'To Account'}</label>
                      <select name="toAccountId" required className="w-full p-4 bg-slate-50 border-2 border-slate-50 rounded-2xl focus:border-indigo-500 focus:bg-white outline-none transition-all font-bold text-indigo-600">
                        <option value="">{lang === 'ar' ? 'اختر الحساب...' : 'Select Target'}</option>
                        {accounts.map(acc => <option key={acc.id} value={acc.id}>{acc.name} ({acc.balance})</option>)}
                      </select>
                    </div>
                  )}
                  <div className="space-y-1">
                    <label className="text-[10px] font-black uppercase text-slate-400 tracking-widest px-2">{lang === 'ar' ? 'المبلغ' : 'Amount'}</label>
                    <input name="amount" type="number" step="0.01" required className="w-full p-4 bg-slate-50 border-2 border-slate-50 rounded-2xl focus:border-indigo-500 focus:bg-white outline-none transition-all font-black text-xl"/>
                  </div>
                </div>

                <div className="space-y-1">
                  <label className="text-[10px] font-black uppercase text-slate-400 tracking-widest px-2">{lang === 'ar' ? 'التفاصيل والبيان' : 'Description / Remarks'}</label>
                  <textarea name="description" rows={3} placeholder="..." className="w-full p-4 bg-slate-50 border-2 border-slate-50 rounded-2xl focus:border-indigo-500 focus:bg-white outline-none transition-all font-medium"></textarea>
                </div>

                <div className="space-y-1">
                  <label className="text-[10px] font-black uppercase text-slate-400 tracking-widest px-2">{lang === 'ar' ? 'تاريخ الحركة' : 'Date'}</label>
                  <input name="date" type="date" defaultValue={new Date().toISOString().split('T')[0]} className="w-full p-4 bg-slate-50 border-2 border-slate-50 rounded-2xl focus:border-indigo-500 focus:bg-white outline-none transition-all font-bold"/>
                </div>

                <button type="submit" className={`w-full p-5 text-white rounded-2xl font-black shadow-xl transition-all uppercase mt-4 ${voucherType === 'receipt' ? 'bg-emerald-600 shadow-emerald-100 hover:bg-emerald-700' : voucherType === 'payment' ? 'bg-rose-600 shadow-rose-100 hover:bg-rose-700' : 'bg-indigo-600 shadow-indigo-100 hover:bg-indigo-700'}`}>
                   {lang === 'ar' ? 'تأكيد وترحيل الحركة' : 'Post & Confirm Transaction'}
                </button>
              </form>
            </Card>
          </motion.div>
        </div>
      )}
    </div>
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

function Dashboard({ lang, onLogout, logo, onLogoUpdate, user, systemUser, companyName, onSettingsUpdate, logoTimestamp, logoError, setLogoError, backgroundImage }: { lang: 'ar' | 'en', onLogout: () => void, logo: string, onLogoUpdate: (path: string) => void, user: User | null, systemUser: SystemUser | null, companyName: string, onSettingsUpdate: (name: string, currency: string) => void, logoTimestamp: number, logoError: boolean, setLogoError: (val: boolean) => void, backgroundImage: string | null }) {
  const t = translations[lang];
  const dir = lang === 'ar' ? 'rtl' : 'ltr';
  const [accentColor, setAccentColor] = useState<string>(localStorage.getItem('accent_color') || 'emerald');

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

  const hasPermission = useCallback((permission: string) => {
    if (!systemUser) return false;
    if (systemUser.role === 'admin') return true;
    return systemUser.permissions?.includes(permission);
  }, [systemUser]);

  const [view, setView] = useState<'overview' | 'users' | 'settings' | 'sales' | 'purchases' | 'accounts' | 'inventory' | 'expenses' | 'suppliers' | 'customers' | 'held_sales' | 'reports' | 'safes' | 'categories' | 'warehouses' | 'transfers' | 'adjustments'>(
    systemUser?.role === 'employee' ? 'sales' : 'overview'
  );
  const [heldSaleToResume, setHeldSaleToResume] = useState<any>(null);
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
  const filteredResults = useMemo(() => {
    if (!searchQuery) return [];
    const q = searchQuery.toLowerCase();
    
    // Search Products, Customers, Suppliers, Invoices
    const p = products.filter(item => item.name?.toLowerCase().includes(q) || item.barcode?.includes(q));
    const c = customers.filter(item => item.name?.toLowerCase().includes(q) || item.phone?.includes(q));
    const s = suppliers.filter(item => item.name?.toLowerCase().includes(q));
    const i = summary.recentInvoices.filter((item: any) => item.invoiceNo?.toString().includes(q));

    return [
        ...p.map(x => ({ type: 'Product', name: x.name, id: x.id, view: 'inventory' })),
        ...c.map(x => ({ type: 'Customer', name: x.name, id: x.id, view: 'customers' })),
        ...s.map(x => ({ type: 'Supplier', name: x.name, id: x.id, view: 'suppliers' })),
        ...i.map(x => ({ type: 'Invoice', name: '#' + x.invoiceNo, id: x.id, view: 'sales' }))
    ];
  }, [searchQuery, products, customers, suppliers, summary.recentInvoices]);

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

    return () => { 
      unsubSales(); 
      unsubPurchases(); 
      unsubGeneralExpenses();
      unsubUsers(); 
      unsubSettings();
      unsubProducts();
      unsubCustomers();
      unsubSuppliers();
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

  return (
    <div className={`min-h-screen ${backgroundImage ? '' : 'bg-[#F8FAFC]'} font-sans ${dir === 'rtl' ? 'text-right' : 'text-left'}`} dir={dir} style={backgroundImage ? { backgroundImage: `url(${backgroundImage})`, backgroundSize: 'cover', backgroundPosition: 'center', backgroundAttachment: 'fixed' } : {}}>
      <header className="sticky top-0 z-50 bg-white/80 backdrop-blur-xl border-b border-slate-100 px-4 py-3 shadow-[0_1px_3px_rgba(0,0,0,0.02)]">
        <div className="max-w-[1600px] mx-auto flex items-center justify-between">
          <div className="flex items-center gap-6">
            <button 
              onClick={() => setView('overview')}
              className="flex items-center gap-2.5 transition-transform active:scale-95 shrink-0"
            >
              {logo && !logoError ? (
                <img 
                  src={`${logo}?t=${logoTimestamp}`} 
                  alt="Logo" 
                  className="h-9 w-auto object-contain filter drop-shadow-sm" 
                  onError={() => setLogoError(true)}
                />
              ) : (
                <div className="w-9 h-9 bg-indigo-600 rounded-xl flex items-center justify-center text-white shadow-indigo-100 shadow-lg">
                  <Building2 size={20} />
                </div>
              )}
              <span className="font-bold text-xl tracking-tight text-slate-900 hidden sm:block">{companyName || t.title}</span>
            </button>
            <nav className="hidden xl:flex items-center gap-1 bg-slate-100/50 p-1 rounded-xl border border-slate-100">
              <button 
                onClick={() => setView('overview')}
                className={`px-4 py-1.5 rounded-lg text-sm font-semibold transition-all ${view === 'overview' ? 'bg-white text-indigo-600 shadow-sm' : 'text-slate-500 hover:text-slate-900'}`}
              >
                {t.home}
              </button>
              {hasPermission('pos') && (
                <button 
                  onClick={() => setView('sales')}
                  className={`px-4 py-1.5 rounded-lg text-sm font-semibold transition-all ${view === 'sales' ? 'bg-white text-indigo-600 shadow-sm' : 'text-slate-500 hover:text-slate-900'}`}
                >
                  {t.sales}
                </button>
              )}
              {hasPermission('inventory') && (
                <button 
                  onClick={() => setView('inventory')}
                  className={`px-4 py-1.5 rounded-lg text-sm font-semibold transition-all ${view === 'inventory' ? 'bg-white text-indigo-600 shadow-sm' : 'text-slate-500 hover:text-slate-900'}`}
                >
                  {t.warehouses}
                </button>
              )}
              {hasPermission('expenses') && (
                <button 
                  onClick={() => setView('expenses')}
                  className={`px-4 py-1.5 rounded-lg text-sm font-semibold transition-all ${view === 'expenses' ? 'bg-white text-indigo-600 shadow-sm' : 'text-slate-500 hover:text-slate-900'}`}
                >
                   {lang === 'ar' ? 'المصروفات' : 'Expenses'}
                </button>
              )}
              {hasPermission('users') && (
                <button 
                  onClick={() => setView('users')}
                  className={`px-4 py-1.5 rounded-lg text-sm font-semibold transition-all ${view === 'users' ? 'bg-white text-indigo-600 shadow-sm' : 'text-slate-500 hover:text-slate-900'}`}
                >
                  {t.users}
                </button>
              )}
              {hasPermission('reports') && (
                <button 
                  onClick={() => setView('reports')}
                  className={`px-4 py-1.5 rounded-lg text-sm font-semibold transition-all ${view === 'reports' ? 'bg-white text-indigo-600 shadow-sm' : 'text-slate-500 hover:text-slate-900'}`}
                >
                  {lang === 'ar' ? 'التقارير' : 'Reports'}
                </button>
              )}
              {hasPermission('settings') && (
                <button 
                  onClick={() => setView('settings')}
                  className={`px-4 py-1.5 rounded-lg text-sm font-semibold transition-all ${view === 'settings' ? 'bg-white text-indigo-600 shadow-sm' : 'text-slate-500 hover:text-slate-900'}`}
                >
                  {t.settings}
                </button>
              )}
            </nav>
          </div>

          <div className="flex items-center gap-3">
            <div className="flex items-center gap-2.5 px-3 py-1.5 bg-slate-50 rounded-xl border border-slate-100">
              <div className="text-right hidden sm:block">
                <p className="text-[10px] font-bold text-slate-400 uppercase tracking-wider leading-none mb-1">{systemUser?.role === 'admin' ? (lang === 'ar' ? 'مسؤول' : 'Admin') : (lang === 'ar' ? 'موظف' : 'Staff')}</p>
                <p className="text-xs font-bold text-slate-700 leading-none">{systemUser?.fullName || user?.displayName?.split(' ')[0] || 'User'}</p>
              </div>
              {user?.photoURL ? (
                <img src={user.photoURL} alt="User" className="w-8 h-8 rounded-lg border-2 border-white shadow-sm" />
              ) : (
                <div className="w-8 h-8 rounded-lg bg-indigo-100 text-indigo-600 flex items-center justify-center text-xs font-black shadow-sm">
                  {(systemUser?.fullName || user?.displayName || 'U').charAt(0).toUpperCase()}
                </div>
              )}
            </div>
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

      <div className="max-w-[1600px] mx-auto px-4 py-8 flex flex-col lg:flex-row gap-10 items-start">
        <main className="flex-1 space-y-10 w-full">
          {view === 'overview' ? (
            <div className="animate-in fade-in-0 zoom-in-95 duration-1000">
              {/* Quick Stats removed from here as they moved to Sidebar */}
              <div className="relative overflow-hidden rounded-[3rem] bg-slate-950 px-8 py-16 md:px-16 md:py-24 text-white shadow-2xl shadow-slate-200 mb-12 border border-white/5">
                <div className="absolute top-0 right-0 -translate-y-12 translate-x-12 w-96 h-96 bg-emerald-500 rounded-full blur-[120px] opacity-10"></div>
                <div className="absolute bottom-0 left-0 translate-y-12 -translate-x-12 w-64 h-64 bg-violet-400 rounded-full blur-[100px] opacity-10"></div>
                
                <div className="relative z-10 grid md:grid-cols-2 items-center gap-12">
                  <div className="space-y-6">
                    <motion.div
                      initial={{ opacity: 0, scale: 0.9 }}
                      animate={{ opacity: 1, scale: 1 }}
                      transition={{ duration: 0.5 }}
                      className="inline-flex items-center gap-2 px-4 py-2 bg-white/10 backdrop-blur-md rounded-full border border-white/10 text-xs font-bold tracking-wider uppercase text-indigo-200"
                    >
                      <Zap size={14} className="text-amber-400" />
                      {lang === 'ar' ? 'نظام إدارة متكامل' : 'Global Management System'}
                    </motion.div>
                    
                    <h1 className="text-4xl md:text-6xl lg:text-7xl font-black leading-[1.1] tracking-tight">
                      {lang === 'ar' ? 'أهلاً بك في' : 'Welcome to'} <br/>
                      <span className="text-transparent bg-clip-text bg-gradient-to-r from-white via-indigo-100 to-indigo-300">
                        {companyName || "SAM ERP"}
                      </span>
                    </h1>
                    
                    <p className="text-lg md:text-xl text-indigo-100/70 max-w-lg leading-relaxed">
                      {localStorage.getItem('system_slogan') || summary?.settings?.slogan || (lang === 'ar' ? 'حلول ذكية لإدارة أعمالك بكل سهولة وأمان' : 'Smart solutions to manage your business with ease and security')}
                    </p>

                    <div className="flex flex-wrap gap-4 pt-4">
                      <button 
                        onClick={() => setView('sales')}
                        className="bg-emerald-500 text-white px-8 py-4 rounded-2xl font-bold transition-all hover:bg-emerald-400 active:scale-95 shadow-xl shadow-emerald-950/40 flex items-center gap-3"
                      >
                        <ShoppingCart size={20} />
                        {t.sales}
                      </button>
                      <button 
                        onClick={() => setView('reports')}
                        className="bg-white/10 backdrop-blur-md text-white px-8 py-4 rounded-2xl font-bold transition-all hover:bg-white/20 active:scale-95 border border-white/10 flex items-center gap-3"
                      >
                        <BarChart3 size={20} />
                        {lang === 'ar' ? 'عرض التقارير' : 'View Reports'}
                      </button>
                    </div>
                  </div>
                  
                  <div className="hidden md:flex justify-center">
                    <motion.div 
                      key={view}
                      initial={{ opacity: 0, rotate: -5, scale: 0.9 }}
                      animate={{ opacity: 1, rotate: 0, scale: 1 }}
                      className="relative w-full max-w-sm aspect-square bg-white/5 backdrop-blur-2xl rounded-[3rem] border border-white/10 p-8 flex items-center justify-center shadow-inner"
                    >
                       {logo && !logoError ? (
                         <img src={`${logo}?t=${logoTimestamp}`} alt="Logo" className="w-full h-auto object-contain max-h-[80%] drop-shadow-2xl" />
                       ) : (
                         <Building2 size={120} className="text-white/20" />
                       )}
                    </motion.div>
                  </div>
                </div>
              </div>

              <div className="grid lg:grid-cols-3 gap-8">
                {/* Recent Invoices Section */}
                <div className="lg:col-span-2">
                  <div className="flex items-center justify-between mb-6 px-2">
                    <h2 className="text-2xl font-black text-slate-900 tracking-tight flex items-center gap-3">
                       <div className="w-2 h-8 bg-emerald-600 rounded-full"></div>
                       {t.invoices}
                    </h2>
                    <button 
                      onClick={() => setView('reports')}
                      className="text-emerald-600 text-sm font-bold hover:underline"
                    >
                      {lang === 'ar' ? 'عرض الكل' : 'View All'}
                    </button>
                  </div>
                  
                  <Card className="border-none shadow-[0_20px_50px_rgba(0,0,0,0.04)] rounded-[2.5rem] overflow-hidden">
                    <div className="overflow-x-auto">
                      <table className="w-full">
                        <thead>
                          <tr className="bg-slate-50/50">
                            <th className="px-6 py-5 text-right text-[11px] font-black text-slate-400 uppercase tracking-widest leading-none">{t.invoiceTable[0]}</th>
                            <th className="px-6 py-5 text-right text-[11px] font-black text-slate-400 uppercase tracking-widest leading-none">{t.invoiceTable[3]}</th>
                            <th className="px-6 py-5 text-right text-[11px] font-black text-slate-400 uppercase tracking-widest leading-none">{t.invoiceTable[4]}</th>
                            <th className="px-6 py-5 text-center text-[11px] font-black text-slate-400 uppercase tracking-widest leading-none">{t.actions}</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-50/50">
                          {summary?.recentInvoices?.map((inv: any) => (
                            <tr key={inv.id} className="hover:bg-slate-50/30 transition-colors group">
                              <td className="px-6 py-5">
                                <div className="flex flex-col">
                                  <span className="font-mono font-black text-emerald-600">#{inv.invoiceNo}</span>
                                  <span className="text-[10px] text-slate-400 font-bold">{inv.createdAt?.seconds ? new Date(inv.createdAt.seconds * 1000).toLocaleDateString() : ''}</span>
                                </div>
                              </td>
                              <td className="px-6 py-5">
                                <span className={`inline-flex items-center gap-1.5 px-3 py-1 rounded-full text-[10px] font-bold uppercase tracking-wider ${inv.status === 'returned' ? 'bg-rose-50 text-rose-600' : 'bg-emerald-50 text-emerald-600'}`}>
                                  <div className={`w-1 h-1 rounded-full ${inv.status === 'returned' ? 'bg-rose-500' : 'bg-emerald-500'}`}></div>
                                  {inv.status === 'returned' ? (lang === 'ar' ? 'مرتجع' : 'Returned') : (lang === 'ar' ? 'مكتمل' : 'Paid')}
                                </span>
                              </td>
                              <td className="px-6 py-5">
                                <div className="text-right">
                                  <span className={`text-lg font-black tracking-tight ${inv.status === 'returned' ? 'text-slate-300 line-through' : 'text-slate-900'}`}>
                                    {(inv.amount || inv.total || 0).toLocaleString()}
                                  </span>
                                  <span className="text-[10px] text-slate-400 mr-1 font-bold">{summary?.currency}</span>
                                </div>
                              </td>
                              <td className="px-6 py-5">
                                <div className="flex justify-center items-center gap-1 opacity-0 group-hover:opacity-100 transition-opacity">
                                   <button className="p-2 text-slate-400 hover:text-emerald-600 hover:bg-emerald-50 rounded-lg transition-all"><Printer size={16}/></button>
                                   <button className="p-2 text-slate-400 hover:text-red-500 hover:bg-red-50 rounded-lg transition-all"><Trash2 size={16}/></button>
                                </div>
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </Card>
                </div>

                {/* Search & Shortcuts Section */}
                <div className="space-y-6">
                  <h2 className="text-2xl font-black text-slate-900 tracking-tight px-2 flex items-center gap-3">
                    <Search size={24} className="text-slate-300" />
                    {lang === 'ar' ? 'البحث الذكي' : 'Smart Finder'}
                  </h2>
                  <Card className="border-none shadow-[0_20px_50px_rgba(0,0,0,0.04)] rounded-[2.5rem] p-6 relative overflow-hidden">
                    <div className="absolute top-0 right-0 w-32 h-32 bg-emerald-50 rounded-full blur-3xl -translate-y-16 translate-x-16"></div>
                    <div className="relative group">
                      <Search className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400 transition-colors group-focus-within:text-emerald-600" size={18}/>
                      <input 
                         className="w-full pl-11 pr-4 py-4 rounded-2xl text-sm bg-slate-50 border border-slate-100 focus:ring-2 focus:ring-emerald-100 outline-none transition-all font-bold"
                         placeholder={lang === 'ar' ? 'ابحث عن أي شيء...' : 'Search for anything...'}
                         value={searchQuery}
                         onChange={(e) => setSearchQuery(e.target.value)}
                      />
                      {filteredResults.length > 0 && (
                        <div className="absolute top-full mt-2 left-0 w-full bg-white border border-slate-100 rounded-2xl shadow-2xl z-50 p-2 max-h-80 overflow-y-auto animate-in fade-in slide-in-from-top-2">
                           {filteredResults.map((res: any) => (
                              <div key={res.id} onClick={() => { setView(res.view as any); setSearchQuery(""); }} className="p-3 hover:bg-emerald-50 cursor-pointer text-sm rounded-xl flex justify-between items-center group transition-colors">
                                 <div className="flex items-center gap-3">
                                   <div className="w-8 h-8 rounded-lg bg-emerald-50 text-emerald-600 flex items-center justify-center"><Box size={14}/></div>
                                   <span className="font-bold text-slate-700 group-hover:text-emerald-600">{res.name}</span>
                                 </div>
                                 <span className="text-[9px] font-black uppercase text-slate-400 bg-slate-50 px-2.5 py-1 rounded-full group-hover:bg-emerald-100 group-hover:text-emerald-600 transition-colors">{res.type}</span>
                              </div>
                           ))}
                        </div>
                      )}
                    </div>
                  </Card>

                  <div className="grid grid-cols-2 sm:grid-cols-3 xl:grid-cols-2 gap-4">
                     {[
                       { icon: <PlusCircle />, label: t.sales, view: 'sales', color: 'bg-emerald-600' },
                       { icon: <Package />, label: t.inventory, view: 'inventory', color: 'bg-emerald-600' },
                       { icon: <Tag />, label: t.categories, view: 'categories', color: 'bg-amber-500' },
                       { icon: <Warehouse />, label: t.warehouses, view: 'warehouses', color: 'bg-indigo-500' },
                       { icon: <Wallet />, label: t.safes, view: 'safes', color: 'bg-rose-500' },
                       { icon: <Repeat />, label: lang === 'ar' ? 'تحويلات مخزنية' : 'Transfers', view: 'transfers', color: 'bg-emerald-500' },
                       { icon: <Settings2 />, label: lang === 'ar' ? 'تسويات' : 'Adjustments', view: 'adjustments', color: 'bg-sky-500' },
                       { icon: <Settings />, label: t.settings, view: 'settings', color: 'bg-slate-900' }
                     ].map((item, id) => (
                       <button 
                        key={id}
                        onClick={() => setView(item.view as any)}
                        className="flex flex-col items-center justify-center gap-3 p-6 bg-white rounded-[2rem] border border-slate-100 hover:border-emerald-100 hover:bg-emerald-50/30 transition-all group shadow-sm"
                       >
                         <div className={`p-3 rounded-2xl ${item.color} text-white shadow-lg transition-transform group-hover:scale-110`}>{item.icon}</div>
                         <span className="text-xs font-black text-slate-600 group-hover:text-emerald-900 tracking-tight">{item.label}</span>
                       </button>
                     ))}
                  </div>
                </div>
              </div>
            </div>
          ) : view === 'users' ? (
            <UserManagement lang={lang} currentUser={systemUser} />
          ) : view === 'sales' ? (
            <SalesView 
              lang={lang} 
              currency={summary?.currency} 
              initialHeldSale={heldSaleToResume} 
              onClearResume={() => setHeldSaleToResume(null)} 
              logo={logo}
              logoTimestamp={logoTimestamp}
              companyName={companyName}
              systemUser={systemUser}
            />
          ) : view === 'held_sales' ? (
            <HeldSalesView 
              lang={lang} 
              currency={summary?.currency} 
              onResume={(sale) => {
                setHeldSaleToResume(sale);
                setView('sales');
              }} 
            />
          ) : view === 'reports' ? (
            <ReportsView lang={lang} currency={summary?.currency} />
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
            <AccountsView lang={lang} currency={summary?.currency} />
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
          ) : (
            <SettingsView lang={lang} onLogoUpdate={onLogoUpdate} currentLogo={logo} onSettingsUpdate={onSettingsUpdate} systemUser={systemUser} accentColor={accentColor} setAccentColor={setAccentColor} />
          )}
        </main>

        {view === 'overview' && (
          <aside className="w-full lg:w-80 space-y-8 lg:sticky lg:top-24 hidden lg:block">
            {/* Quick Mode Stats */}
            <div className="space-y-4">
              <div className="px-2 flex items-center justify-between">
                <div className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'الوضع السريع' : 'Quick Mode'}</div>
                <div className="h-[1px] flex-1 bg-slate-100 ml-4"></div>
              </div>
              <div className="grid grid-cols-1 gap-4">
                {[
                  { title: t.stats[3].title, value: summary.recentInvoices?.length || 0, icon: <FileText size={20}/>, color: 'text-violet-600', bg: 'bg-violet-50', border: 'border-violet-100' },
                  { title: lang === 'ar' ? 'المنتجات' : 'Products', value: products.length, icon: <Package size={20}/>, color: 'text-emerald-600', bg: 'bg-emerald-50', border: 'border-emerald-100' }
                ].map((stat, idx) => (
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

            {/* Quick Access Navigation */}
            <div className="space-y-4">
              <div className="px-2 flex items-center justify-between">
                <div className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{lang === 'ar' ? 'الوصول السريع' : 'Quick Access'}</div>
                <div className="h-[1px] flex-1 bg-slate-100 ml-4"></div>
              </div>
              <div className="grid grid-cols-1 gap-3">
                {hasPermission('inventory') && (
                  <button 
                    onClick={() => setView('inventory')}
                    className="p-4 rounded-2xl bg-white border border-slate-100 flex items-center gap-4 hover:bg-emerald-50 hover:border-emerald-200 transition-all cursor-pointer group shadow-sm text-right w-full"
                  >
                    <div className="w-10 h-10 rounded-xl bg-emerald-100 text-emerald-600 flex items-center justify-center group-hover:scale-110 transition-transform shadow-inner"><Package size={20}/></div>
                    <span className="font-bold text-slate-700 group-hover:text-emerald-800 flex-1">{lang === 'ar' ? 'المخزن والأصناف' : 'Inventory & Items'}</span>
                    <ArrowLeft size={14} className="text-slate-300 group-hover:text-emerald-500" />
                  </button>
                )}
                {hasPermission('categories') && (
                  <button 
                    onClick={() => setView('categories')}
                    className="p-4 rounded-2xl bg-white border border-slate-100 flex items-center gap-4 hover:bg-violet-50 hover:border-violet-200 transition-all cursor-pointer group shadow-sm text-right w-full"
                  >
                    <div className="w-10 h-10 rounded-xl bg-violet-100 text-violet-600 flex items-center justify-center group-hover:scale-110 transition-transform shadow-inner"><Tag size={20}/></div>
                    <span className="font-bold text-slate-700 group-hover:text-violet-800 flex-1">{lang === 'ar' ? 'الأقسام' : 'Categories'}</span>
                    <ArrowLeft size={14} className="text-slate-300 group-hover:text-violet-500" />
                  </button>
                )}
                {hasPermission('warehouses') && (
                  <button 
                    onClick={() => setView('warehouses')}
                    className="p-4 rounded-2xl bg-white border border-slate-100 flex items-center gap-4 hover:bg-amber-50 hover:border-amber-200 transition-all cursor-pointer group shadow-sm text-right w-full"
                  >
                    <div className="w-10 h-10 rounded-xl bg-amber-100 text-amber-600 flex items-center justify-center group-hover:scale-110 transition-transform shadow-inner"><Warehouse size={20}/></div>
                    <span className="font-bold text-slate-700 group-hover:text-amber-800 flex-1">{lang === 'ar' ? 'المخازن' : 'Warehouses'}</span>
                    <ArrowLeft size={14} className="text-slate-300 group-hover:text-amber-500" />
                  </button>
                )}
                {hasPermission('users') && (
                  <button 
                    onClick={() => setView('users')}
                    className="p-4 rounded-2xl bg-white border border-slate-100 flex items-center gap-4 hover:bg-slate-50 hover:border-slate-200 transition-all cursor-pointer group shadow-sm text-right w-full"
                  >
                    <div className="w-10 h-10 rounded-xl bg-slate-100 text-slate-600 flex items-center justify-center group-hover:scale-110 transition-transform shadow-inner"><UsersIcon size={20}/></div>
                    <span className="font-bold text-slate-700 group-hover:text-slate-800 flex-1">{t.users}</span>
                    <ArrowLeft size={14} className="text-slate-300 group-hover:text-slate-500" />
                  </button>
                )}
                <button 
                  onClick={onLogout}
                  className="p-4 rounded-2xl bg-red-50/50 border border-red-100 flex items-center gap-4 hover:bg-red-50 hover:border-red-200 transition-all cursor-pointer group shadow-sm text-right w-full mt-4"
                >
                  <div className="w-10 h-10 rounded-xl bg-red-100 text-red-600 flex items-center justify-center group-hover:scale-110 transition-transform shadow-inner"><LogOut size={20}/></div>
                  <span className="font-bold text-red-700 flex-1">{t.logout}</span>
                </button>
              </div>
            </div>
          </aside>
        )}
      </div>

      {/* Mobile Bottom Navigation */}
      <div className="lg:hidden fixed bottom-0 left-0 right-0 h-16 bg-white border-t border-slate-100 flex items-center justify-around px-2 z-50 shadow-[0_-4px_20px_-5px_rgba(0,0,0,0.1)]">
        <button 
          onClick={() => setView('overview')}
          className={`flex flex-col items-center gap-1 transition-all ${view === 'overview' ? 'text-indigo-600 scale-110' : 'text-slate-400'}`}
        >
          <LayoutDashboard size={20}/>
          <span className="text-[10px] font-bold">{lang === 'ar' ? 'الرئيسية' : 'Dash'}</span>
        </button>
        <button 
          onClick={() => setView('sales')}
          className={`flex flex-col items-center gap-1 transition-all ${view === 'sales' ? 'text-green-600 scale-110' : 'text-slate-400'}`}
        >
          <DollarSign size={20}/>
          <span className="text-[10px] font-bold">{lang === 'ar' ? 'المبيعات' : 'Sales'}</span>
        </button>
        <button 
          onClick={() => setView('inventory')}
          className={`flex flex-col items-center gap-1 transition-all ${view === 'inventory' ? 'text-indigo-600 scale-110' : 'text-slate-400'}`}
        >
          <Package size={20}/>
          <span className="text-[10px] font-bold">{lang === 'ar' ? 'المخزن' : 'Stock'}</span>
        </button>
        <button 
          onClick={() => setView('customers')}
          className={`flex flex-col items-center gap-1 transition-all ${view === 'customers' ? 'text-indigo-600 scale-110' : 'text-slate-400'}`}
        >
          <UsersIcon size={20}/>
          <span className="text-[10px] font-bold">{t.nav[3]}</span>
        </button>
        <button 
          onClick={() => setView('accounts')}
          className={`flex flex-col items-center gap-1 transition-all ${view === 'accounts' ? 'text-indigo-600 scale-110' : 'text-slate-400'}`}
        >
          <Wallet size={20}/>
          <span className="text-[10px] font-bold">{lang === 'ar' ? 'الحسابات' : 'Accs'}</span>
        </button>
        <button 
          onClick={() => setView('reports')}
          className={`flex flex-col items-center gap-1 transition-all ${view === 'reports' ? 'text-indigo-600 scale-110' : 'text-slate-400'}`}
        >
          <FileText size={20}/>
          <span className="text-[10px] font-bold">{lang === 'ar' ? 'تقارير' : 'Reports'}</span>
        </button>
        <button 
          onClick={() => setView('settings')}
          className={`flex flex-col items-center gap-1 transition-all ${view === 'settings' ? 'text-indigo-600 scale-110' : 'text-slate-400'}`}
        >
          <Settings size={20}/>
          <span className="text-[10px] font-bold">{lang === 'ar' ? 'إعدادات' : 'Settings'}</span>
        </button>
      </div>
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
        alert(lang === 'ar' ? "بيانات الدخول غير صحيحة" : "Invalid login credentials");
      }
    } catch (err) {
      console.error("Internal Login Error:", err);
      handleFirestoreError(err, OperationType.GET, "users");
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
      <div className="flex min-h-screen items-center justify-center bg-slate-100 p-4">
        <Card className="p-8 w-full max-w-md space-y-6 shadow-2xl border-t-4 border-indigo-600">
          <div className="flex justify-center flex-col items-center gap-4">
            {logo && !logoError ? (
              <img 
                src={`${logo}?t=${logoTimestamp}`} 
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
      onLogout={handleLogout} 
      logo={logo} 
      onLogoUpdate={(path) => { setLogo(path); setLogoTimestamp(Date.now()); }} 
      user={user} 
      systemUser={systemUser}
      companyName={companyName} 
      onSettingsUpdate={handleSettingsUpdate} 
      logoTimestamp={logoTimestamp}
      logoError={logoError}
      setLogoError={setLogoError}
      backgroundImage={backgroundImage || null}
    />
  );
}
