import React, { useState, useEffect, useMemo } from "react";
import { collection, doc, onSnapshot } from "firebase/firestore";
import * as XLSX from "xlsx";
import {
  BarChart3,
  LayoutDashboard,
  ShoppingCart,
  RefreshCcw,
  Wallet,
  TrendingUp,
  Box,
  DollarSign,
  Users as UsersIcon,
  Building2,
  Clock,
  Printer,
  FileDown,
  Receipt,
  FileText,
  Search,
  Calendar,
  ArrowRight,
  Eye,
  RotateCcw,
} from "lucide-react";
import { Card } from "@/components/ui/card";
import { db } from "../lib/firebase";
import { getRoleLabel } from "../lib/userSettings";
import {
  DocumentPreviewModal,
  type PreviewCompanyInfo,
  type PreviewInvoiceData,
  type PreviewReportData,
  type PrintPaperFormat,
} from "./DocumentPreviewModal";

type ReportTabId =
  | "general"
  | "sales"
  | "returns"
  | "held"
  | "purchases"
  | "expenses"
  | "profit"
  | "stock"
  | "financial"
  | "customers"
  | "suppliers"
  | "users";

interface ReportsCenterProps {
  lang: "ar" | "en";
  currency?: string;
  logo?: string;
  logoTimestamp?: number;
  companyName?: string;
  defaultPeriod?: "today" | "week" | "month" | "year";
}

function toDateInputValue(d: Date): string {
  const year = d.getFullYear();
  const month = String(d.getMonth() + 1).padStart(2, "0");
  const day = String(d.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

function getInitialStartDate(period?: string): string {
  const now = new Date();
  if (period === "today") return toDateInputValue(now);
  if (period === "week") return toDateInputValue(new Date(now.getTime() - 7 * 86400000));
  if (period === "year") return toDateInputValue(new Date(now.getTime() - 365 * 86400000));
  return toDateInputValue(new Date(now.getTime() - 30 * 86400000));
}

function extractDate(item: any, field: string = "createdAt"): Date | null {
  const raw = item?.[field];
  if (!raw) return null;
  if (typeof raw?.toDate === "function") return raw.toDate();
  if (typeof raw?.seconds === "number") return new Date(raw.seconds * 1000);
  const parsed = new Date(raw);
  return isNaN(parsed.getTime()) ? null : parsed;
}

export const ReportsCenter: React.FC<ReportsCenterProps> = ({
  lang,
  currency,
  logo,
  logoTimestamp,
  companyName,
  defaultPeriod = "month",
}) => {
  const isAr = lang === "ar";
  const curr = currency || "EGP";

  const [sales, setSales] = useState<any[]>([]);
  const [salesReturns, setSalesReturns] = useState<any[]>([]);
  const [heldSales, setHeldSales] = useState<any[]>([]);
  const [purchases, setPurchases] = useState<any[]>([]);
  const [expenses, setExpenses] = useState<any[]>([]);
  const [products, setProducts] = useState<any[]>([]);
  const [customers, setCustomers] = useState<any[]>([]);
  const [suppliers, setSuppliers] = useState<any[]>([]);
  const [users, setUsers] = useState<any[]>([]);
  const [warehouses, setWarehouses] = useState<any[]>([]);
  const [safes, setSafes] = useState<any[]>([]);
  const [companySettings, setCompanySettings] = useState<any>(null);

  const [reportType, setReportType] = useState<ReportTabId>("general");
  const [startDate, setStartDate] = useState<string>(() => getInitialStartDate(defaultPeriod));
  const [endDate, setEndDate] = useState<string>(() => toDateInputValue(new Date()));
  const [allTime, setAllTime] = useState<boolean>(false);
  const [searchTerm, setSearchTerm] = useState<string>("");
  const [warehouseFilter, setWarehouseFilter] = useState<string>("all");

  // Unified Preview Modal state
  const [previewOpen, setPreviewOpen] = useState(false);
  const [previewMode, setPreviewMode] = useState<"report" | "invoice">("report");
  const [previewFormat, setPreviewFormat] = useState<PrintPaperFormat>("a4");
  const [previewInvoice, setPreviewInvoice] = useState<PreviewInvoiceData | null>(null);

  useEffect(() => {
    const colSetters: Record<string, (rows: any[]) => void> = {
      sales: setSales,
      sales_returns: setSalesReturns,
      held_sales: setHeldSales,
      purchases: setPurchases,
      expenses: setExpenses,
      products: setProducts,
      customers: setCustomers,
      suppliers: setSuppliers,
      users: setUsers,
      warehouses: setWarehouses,
      safes: setSafes,
    };

    const unsubs = Object.entries(colSetters).map(([colName, setter]) =>
      onSnapshot(
        collection(db, colName),
        (snapshot) => {
          setter(snapshot.docs.map((d) => ({ id: d.id, ...d.data() })));
        },
        (err) => console.warn(`Reports listener (${colName}):`, err.message)
      )
    );

    const unsubCfg = onSnapshot(doc(db, "settings", "config"), (snap) => {
      if (snap.exists()) setCompanySettings(snap.data());
    });

    return () => {
      unsubs.forEach((u) => u());
      unsubCfg();
    };
  }, []);

  const applyDateRange = (list: any[], field: string = "createdAt") => {
    if (allTime) return list;
    const start = startDate ? new Date(`${startDate}T00:00:00`) : null;
    const end = endDate ? new Date(`${endDate}T23:59:59.999`) : null;
    return list.filter((item) => {
      const d = extractDate(item, field);
      if (!d) return true;
      if (start && d < start) return false;
      if (end && d > end) return false;
      return true;
    });
  };

  const q = searchTerm.trim().toLowerCase();

  const filteredSales = useMemo(() => {
    return applyDateRange(sales, "createdAt")
      .filter(
        (s) =>
          !q ||
          String(s.invoiceNo || "").toLowerCase().includes(q) ||
          String(s.customerName || "").toLowerCase().includes(q)
      )
      .sort(
        (a, b) =>
          (extractDate(b, "createdAt")?.getTime() || 0) -
          (extractDate(a, "createdAt")?.getTime() || 0)
      );
  }, [sales, startDate, endDate, allTime, q]);

  const filteredReturns = useMemo(() => {
    return applyDateRange(salesReturns, "createdAt")
      .filter(
        (r) =>
          !q ||
          String(r.invoiceNo || r.originalInvoiceNo || "").toLowerCase().includes(q) ||
          String(r.customerName || "").toLowerCase().includes(q)
      )
      .sort(
        (a, b) =>
          (extractDate(b, "createdAt")?.getTime() || 0) -
          (extractDate(a, "createdAt")?.getTime() || 0)
      );
  }, [salesReturns, startDate, endDate, allTime, q]);

  const filteredHeld = useMemo(() => {
    return heldSales
      .filter(
        (h) =>
          !q ||
          String(h.customerName || "").toLowerCase().includes(q) ||
          String(h.note || "").toLowerCase().includes(q)
      )
      .sort(
        (a, b) =>
          (extractDate(b, "createdAt")?.getTime() || 0) -
          (extractDate(a, "createdAt")?.getTime() || 0)
      );
  }, [heldSales, q]);

  const filteredPurchases = useMemo(() => {
    return applyDateRange(purchases, "createdAt")
      .filter(
        (p) =>
          !q ||
          String(p.orderNo || "").toLowerCase().includes(q) ||
          String(p.supplierName || "").toLowerCase().includes(q)
      )
      .sort(
        (a, b) =>
          (extractDate(b, "createdAt")?.getTime() || 0) -
          (extractDate(a, "createdAt")?.getTime() || 0)
      );
  }, [purchases, startDate, endDate, allTime, q]);

  const filteredExpenses = useMemo(() => {
    return applyDateRange(expenses, "date").filter(
      (e) =>
        !q ||
        String(e.category || "").toLowerCase().includes(q) ||
        String(e.description || "").toLowerCase().includes(q)
    );
  }, [expenses, startDate, endDate, allTime, q]);

  const filteredProducts = useMemo(() => {
    return products.filter((p) => {
      const matchWh = warehouseFilter === "all" || p.warehouseId === warehouseFilter;
      const matchQ =
        !q ||
        String(p.name || "").toLowerCase().includes(q) ||
        String(p.code || "").toLowerCase().includes(q) ||
        String(p.barcode || "").toLowerCase().includes(q);
      return matchWh && matchQ;
    });
  }, [products, warehouseFilter, q]);

  const filteredCustomers = useMemo(() => {
    return customers.filter(
      (c) =>
        !q ||
        String(c.name || "").toLowerCase().includes(q) ||
        String(c.phone || "").toLowerCase().includes(q)
    );
  }, [customers, q]);

  const filteredSuppliers = useMemo(() => {
    return suppliers.filter(
      (s) =>
        !q ||
        String(s.name || "").toLowerCase().includes(q) ||
        String(s.phone || "").toLowerCase().includes(q)
    );
  }, [suppliers, q]);

  const filteredUsers = useMemo(() => {
    return users.filter(
      (u) =>
        !q ||
        String(u.username || "").toLowerCase().includes(q) ||
        String(u.fullName || "").toLowerCase().includes(q) ||
        String(u.role || "").toLowerCase().includes(q)
    );
  }, [users, q]);

  // Core computed metrics
  const activeSales = useMemo(
    () => filteredSales.filter((s) => s.status !== "returned"),
    [filteredSales]
  );

  const totalSales = useMemo(
    () => activeSales.reduce((acc, s) => acc + Number(s.total || s.amount || 0), 0),
    [activeSales]
  );
  const totalReturns = useMemo(
    () => filteredReturns.reduce((acc, r) => acc + Number(r.total || r.amount || 0), 0),
    [filteredReturns]
  );
  const totalHeld = useMemo(
    () => filteredHeld.reduce((acc, h) => acc + Number(h.total || 0), 0),
    [filteredHeld]
  );
  const totalPurchases = useMemo(
    () => filteredPurchases.reduce((acc, p) => acc + Number(p.total || p.amount || 0), 0),
    [filteredPurchases]
  );
  const totalExpenses = useMemo(
    () => filteredExpenses.reduce((acc, e) => acc + Number(e.amount || 0), 0),
    [filteredExpenses]
  );
  const totalStockValue = useMemo(
    () =>
      filteredProducts.reduce(
        (acc, p) => acc + Number(p.quantity || 0) * Number(p.sellingPrice || 0),
        0
      ),
    [filteredProducts]
  );
  const totalStockCost = useMemo(
    () =>
      filteredProducts.reduce(
        (acc, p) => acc + Number(p.quantity || 0) * Number(p.purchasePrice || 0),
        0
      ),
    [filteredProducts]
  );
  const totalReceivables = useMemo(
    () => customers.reduce((acc, c) => acc + Number(c.balance || 0), 0),
    [customers]
  );
  const totalPayables = useMemo(
    () => suppliers.reduce((acc, s) => acc + Number(s.balance || 0), 0),
    [suppliers]
  );
  const totalSafesBalance = useMemo(
    () => safes.reduce((acc, s) => acc + Number(s.balance || 0), 0),
    [safes]
  );

  const profitRows = useMemo(() => {
    return activeSales.map((sale) => {
      const cost = (sale.items || []).reduce(
        (acc: number, item: any) =>
          acc + Number(item.purchasePrice || 0) * Number(item.quantity || 0),
        0
      );
      const total = Number(sale.total || sale.amount || 0);
      const profit = total - cost;
      const margin = total > 0 ? ((profit / total) * 100).toFixed(1) + "%" : "0%";
      const d = extractDate(sale, "createdAt");
      return {
        id: sale.id,
        invoiceNo: sale.invoiceNo || sale.id.slice(0, 8),
        date: d ? d.toLocaleDateString() : "---",
        customer: sale.customerName || (isAr ? "عميل نقدي" : "Walk-in"),
        total,
        cost,
        profit,
        margin,
      };
    });
  }, [activeSales, isAr]);

  const totalGrossProfit = useMemo(
    () => profitRows.reduce((acc, r) => acc + r.profit, 0),
    [profitRows]
  );

  const periodLabel = allTime
    ? isAr
      ? "الفترة: جميع السجلات"
      : "Period: All Time"
    : isAr
      ? `الفترة: من ${startDate} إلى ${endDate}`
      : `Period: ${startDate} to ${endDate}`;

  const companyInfo: PreviewCompanyInfo = useMemo(
    () => ({
      name: companyName || companySettings?.companyName || "SAM ERP",
      logo: logo || companySettings?.logoPath || "",
      logoTimestamp,
      phone: companySettings?.phone,
      whatsapp: companySettings?.whatsapp,
      address: companySettings?.address,
      governorate: companySettings?.governorate,
      slogan: companySettings?.slogan,
    }),
    [companyName, companySettings, logo, logoTimestamp]
  );

  // Build structured printable/PDF report payload for the active section
  const activeReportData: PreviewReportData = useMemo(() => {
    const generatedAt = new Date().toLocaleString(isAr ? "ar-EG" : "en-US");
    const fmtMoney = (n: number) => `${Number(n || 0).toLocaleString()} ${curr}`;

    switch (reportType) {
      case "general":
        return {
          title: isAr ? "التقرير التنفيذي الشامل" : "Executive General Overview",
          subtitle: isAr ? "ملخص المبيعات والمشتريات والمصروفات والمخزون" : "Summary of sales, purchases, expenses & inventory",
          periodLabel,
          generatedAt,
          summaryCards: [
            { label: isAr ? "إجمالي المبيعات" : "Total Sales", value: fmtMoney(totalSales) },
            { label: isAr ? "إجمالي المشتريات" : "Total Purchases", value: fmtMoney(totalPurchases) },
            { label: isAr ? "إجمالي المصروفات" : "Total Expenses", value: fmtMoney(totalExpenses) },
            { label: isAr ? "صافي الربح التقديري" : "Est. Net Profit", value: fmtMoney(totalGrossProfit - totalExpenses) },
          ],
          columns: [
            { key: "metric", label: isAr ? "البند" : "Metric", isBold: true },
            { key: "count", label: isAr ? "العدد" : "Count", align: "center" },
            { key: "value", label: isAr ? "القيمة" : "Amount", align: "right", isBold: true },
          ],
          rows: [
            { metric: isAr ? "فواتير المبيعات النشطة" : "Active Sales Invoices", count: activeSales.length, value: fmtMoney(totalSales) },
            { metric: isAr ? "المرتجعات" : "Sales Returns", count: filteredReturns.length, value: fmtMoney(totalReturns) },
            { metric: isAr ? "الفواتير المحجوزة" : "Reserved / Held Invoices", count: filteredHeld.length, value: fmtMoney(totalHeld) },
            { metric: isAr ? "فواتير المشتريات" : "Purchase Orders", count: filteredPurchases.length, value: fmtMoney(totalPurchases) },
            { metric: isAr ? "المصروفات" : "Operating Expenses", count: filteredExpenses.length, value: fmtMoney(totalExpenses) },
            { metric: isAr ? "قيمة المخزون (بيع)" : "Inventory Retail Value", count: products.length, value: fmtMoney(totalStockValue) },
            { metric: isAr ? "أرصدة الخزن" : "Safes Total Balance", count: safes.length, value: fmtMoney(totalSafesBalance) },
            { metric: isAr ? "مديونيات العملاء" : "Customer Receivables", count: customers.length, value: fmtMoney(totalReceivables) },
            { metric: isAr ? "مستحقات الموردين" : "Supplier Payables", count: suppliers.length, value: fmtMoney(totalPayables) },
          ],
        };

      case "sales":
        return {
          title: isAr ? "تقرير المبيعات التفصيلي" : "Detailed Sales Report",
          periodLabel,
          generatedAt,
          summaryCards: [
            { label: isAr ? "عدد الفواتير" : "Invoices Count", value: String(filteredSales.length) },
            { label: isAr ? "إجمالي المبيعات" : "Total Sales", value: fmtMoney(totalSales) },
            {
              label: isAr ? "المدفوع" : "Paid Total",
              value: fmtMoney(activeSales.reduce((a, s) => a + Number(s.paidAmount ?? s.total ?? 0), 0)),
            },
            {
              label: isAr ? "المتبقي (آجل)" : "Remaining",
              value: fmtMoney(activeSales.reduce((a, s) => a + Number(s.remainingAmount || 0), 0)),
            },
          ],
          columns: [
            { key: "invoiceNo", label: isAr ? "رقم الفاتورة" : "Invoice #", isBold: true },
            { key: "date", label: isAr ? "التاريخ" : "Date" },
            { key: "customer", label: isAr ? "العميل" : "Customer", isBold: true },
            { key: "payment", label: isAr ? "الدفع" : "Payment", align: "center" },
            { key: "total", label: isAr ? "الإجمالي" : "Total", align: "right", isBold: true },
            { key: "status", label: isAr ? "الحالة" : "Status", align: "center" },
          ],
          rows: filteredSales.map((s) => ({
            invoiceNo: s.invoiceNo || s.id.slice(0, 8),
            date: extractDate(s, "createdAt")?.toLocaleDateString() || "---",
            customer: s.customerName || "---",
            payment: s.paymentMethod || "cash",
            total: fmtMoney(Number(s.total || s.amount || 0)),
            status: s.status || "paid",
          })),
        };

      case "returns":
        return {
          title: isAr ? "تقرير مرتجعات المبيعات" : "Sales Returns Report",
          periodLabel,
          generatedAt,
          summaryCards: [
            { label: isAr ? "عدد المرتجعات" : "Returns Count", value: String(filteredReturns.length) },
            { label: isAr ? "إجمالي المرتجعات" : "Total Returned", value: fmtMoney(totalReturns) },
          ],
          columns: [
            { key: "invoiceNo", label: isAr ? "رقم الفاتورة" : "Invoice #", isBold: true },
            { key: "date", label: isAr ? "التاريخ" : "Date" },
            { key: "customer", label: isAr ? "العميل" : "Customer", isBold: true },
            { key: "reason", label: isAr ? "السبب" : "Reason" },
            { key: "total", label: isAr ? "المبلغ" : "Amount", align: "right", isBold: true },
          ],
          rows: filteredReturns.map((r) => ({
            invoiceNo: r.originalInvoiceNo || r.invoiceNo || r.id.slice(0, 8),
            date: extractDate(r, "createdAt")?.toLocaleDateString() || "---",
            customer: r.customerName || "---",
            reason: r.reason || "---",
            total: fmtMoney(Number(r.total || r.amount || 0)),
          })),
        };

      case "held":
        return {
          title: isAr ? "تقرير حجوزات الفواتير" : "Reserved / Held Invoices Report",
          periodLabel: isAr ? "جميع الحجوزات المفتوحة حالياً" : "All Active Reservations",
          generatedAt,
          summaryCards: [
            { label: isAr ? "عدد الفواتير المحجوزة" : "Reserved Count", value: String(filteredHeld.length) },
            { label: isAr ? "إجمالي قيمة الحجوزات" : "Reserved Value", value: fmtMoney(totalHeld) },
          ],
          columns: [
            { key: "customer", label: isAr ? "العميل" : "Customer", isBold: true },
            { key: "itemsCount", label: isAr ? "الأصناف" : "Items", align: "center" },
            { key: "date", label: isAr ? "وقت الحجز" : "Reserved At" },
            { key: "note", label: isAr ? "ملاحظة" : "Note" },
            { key: "total", label: isAr ? "الإجمالي" : "Total", align: "right", isBold: true },
          ],
          rows: filteredHeld.map((h) => ({
            customer: h.customerName || "---",
            itemsCount: Array.isArray(h.items) ? h.items.length : 0,
            date: extractDate(h, "createdAt")?.toLocaleString() || "---",
            note: h.note || "---",
            total: fmtMoney(Number(h.total || 0)),
          })),
        };

      case "purchases":
        return {
          title: isAr ? "تقرير المشتريات التفصيلي" : "Detailed Purchases Report",
          periodLabel,
          generatedAt,
          summaryCards: [
            { label: isAr ? "عدد أوامر الشراء" : "Purchase Orders", value: String(filteredPurchases.length) },
            { label: isAr ? "إجمالي المشتريات" : "Total Purchases", value: fmtMoney(totalPurchases) },
          ],
          columns: [
            { key: "orderNo", label: isAr ? "رقم الطلب" : "Order #", isBold: true },
            { key: "date", label: isAr ? "التاريخ" : "Date" },
            { key: "supplier", label: isAr ? "المورد" : "Supplier", isBold: true },
            { key: "total", label: isAr ? "الإجمالي" : "Total", align: "right", isBold: true },
            { key: "status", label: isAr ? "الحالة" : "Status", align: "center" },
          ],
          rows: filteredPurchases.map((p) => ({
            orderNo: p.orderNo || p.id.slice(0, 8),
            date: extractDate(p, "createdAt")?.toLocaleDateString() || "---",
            supplier: p.supplierName || "---",
            total: fmtMoney(Number(p.total || p.amount || 0)),
            status: p.status || "paid",
          })),
        };

      case "expenses":
        return {
          title: isAr ? "تقرير المصروفات التفصيلي" : "Detailed Expenses Report",
          periodLabel,
          generatedAt,
          summaryCards: [
            { label: isAr ? "عدد المصروفات" : "Entries", value: String(filteredExpenses.length) },
            { label: isAr ? "إجمالي المصروفات" : "Total Expenses", value: fmtMoney(totalExpenses) },
          ],
          columns: [
            { key: "date", label: isAr ? "التاريخ" : "Date", isBold: true },
            { key: "category", label: isAr ? "البند / القسم" : "Category", isBold: true },
            { key: "description", label: isAr ? "الوصف" : "Description" },
            { key: "amount", label: isAr ? "المبلغ" : "Amount", align: "right", isBold: true },
          ],
          rows: filteredExpenses.map((e) => ({
            date: e.date || extractDate(e, "createdAt")?.toLocaleDateString() || "---",
            category: e.category || "---",
            description: e.description || "---",
            amount: fmtMoney(Number(e.amount || 0)),
          })),
        };

      case "profit":
        return {
          title: isAr ? "تقرير الربحية والهوامش" : "Profitability & Margins Report",
          periodLabel,
          generatedAt,
          summaryCards: [
            { label: isAr ? "إجمالي المبيعات" : "Revenue", value: fmtMoney(totalSales) },
            { label: isAr ? "مجمل الربح" : "Gross Profit", value: fmtMoney(totalGrossProfit) },
            { label: isAr ? "المصروفات" : "Expenses", value: fmtMoney(totalExpenses) },
            { label: isAr ? "صافي الربح" : "Net Profit", value: fmtMoney(totalGrossProfit - totalExpenses) },
          ],
          columns: [
            { key: "invoiceNo", label: isAr ? "الفاتورة" : "Invoice", isBold: true },
            { key: "customer", label: isAr ? "العميل" : "Customer" },
            { key: "total", label: isAr ? "البيع" : "Sales", align: "right" },
            { key: "cost", label: isAr ? "التكلفة" : "Cost", align: "right" },
            { key: "profit", label: isAr ? "الربح" : "Profit", align: "right", isBold: true },
            { key: "margin", label: isAr ? "الهامش" : "Margin", align: "center" },
          ],
          rows: profitRows.map((p) => ({
            invoiceNo: p.invoiceNo,
            customer: p.customer,
            total: fmtMoney(p.total),
            cost: fmtMoney(p.cost),
            profit: fmtMoney(p.profit),
            margin: p.margin,
          })),
        };

      case "stock":
        return {
          title: isAr ? "تقرير المخزون والأصناف" : "Inventory & Warehouses Report",
          periodLabel:
            warehouseFilter === "all"
              ? isAr
                ? "جميع المخازن"
                : "All Warehouses"
              : warehouses.find((w) => w.id === warehouseFilter)?.name || "",
          generatedAt,
          summaryCards: [
            { label: isAr ? "عدد الأصناف" : "Products", value: String(filteredProducts.length) },
            {
              label: isAr ? "إجمالي القطع" : "Total Units",
              value: filteredProducts.reduce((a, p) => a + Number(p.quantity || 0), 0).toLocaleString(),
            },
            { label: isAr ? "قيمة التكلفة" : "Cost Value", value: fmtMoney(totalStockCost) },
            { label: isAr ? "قيمة البيع" : "Retail Value", value: fmtMoney(totalStockValue) },
          ],
          columns: [
            { key: "name", label: isAr ? "الصنف" : "Product", isBold: true },
            { key: "warehouse", label: isAr ? "المخزن" : "Warehouse" },
            { key: "qty", label: isAr ? "الكمية" : "Qty", align: "center", isBold: true },
            { key: "cost", label: isAr ? "سعر الشراء" : "Cost", align: "right" },
            { key: "price", label: isAr ? "سعر البيع" : "Price", align: "right" },
            { key: "value", label: isAr ? "القيمة" : "Value", align: "right", isBold: true },
          ],
          rows: filteredProducts.map((p) => ({
            name: p.name || "---",
            warehouse: p.warehouseName || "---",
            qty: Number(p.quantity || 0),
            cost: fmtMoney(Number(p.purchasePrice || 0)),
            price: fmtMoney(Number(p.sellingPrice || 0)),
            value: fmtMoney(Number(p.quantity || 0) * Number(p.sellingPrice || 0)),
          })),
        };

      case "financial": {
        const netCash = totalSales - totalPurchases - totalExpenses;
        return {
          title: isAr ? "تقرير المالية وميزان المراجعة" : "Financials & Trial Balance",
          periodLabel,
          generatedAt,
          summaryCards: [
            { label: isAr ? "صافي التدفق النقدي" : "Net Cash Flow", value: fmtMoney(netCash) },
            { label: isAr ? "أرصدة الخزن" : "Safes Balance", value: fmtMoney(totalSafesBalance) },
            { label: isAr ? "مستحقات لنا (عملاء)" : "Receivables", value: fmtMoney(totalReceivables) },
            { label: isAr ? "مستحقات علينا (موردين)" : "Payables", value: fmtMoney(totalPayables) },
          ],
          columns: [
            { key: "account", label: isAr ? "الحساب" : "Account", isBold: true },
            { key: "debit", label: isAr ? "مدين" : "Debit", align: "right" },
            { key: "credit", label: isAr ? "دائن" : "Credit", align: "right" },
          ],
          rows: [
            { account: isAr ? "إيرادات المبيعات" : "Sales Revenue", debit: "---", credit: fmtMoney(totalSales) },
            { account: isAr ? "مرتجعات المبيعات" : "Sales Returns", debit: fmtMoney(totalReturns), credit: "---" },
            { account: isAr ? "حساب المشتريات" : "Purchases", debit: fmtMoney(totalPurchases), credit: "---" },
            { account: isAr ? "حساب المصروفات" : "Expenses", debit: fmtMoney(totalExpenses), credit: "---" },
            { account: isAr ? "العملاء (مدينون)" : "Customers (Receivables)", debit: fmtMoney(totalReceivables), credit: "---" },
            { account: isAr ? "الموردون (دائنون)" : "Suppliers (Payables)", debit: "---", credit: fmtMoney(totalPayables) },
            { account: isAr ? "الخزن والنقدية" : "Safes & Cash", debit: fmtMoney(totalSafesBalance), credit: "---" },
          ],
        };
      }

      case "customers":
        return {
          title: isAr ? "تقرير العملاء والمديونيات" : "Customers & Balances Report",
          generatedAt,
          summaryCards: [
            { label: isAr ? "عدد العملاء" : "Customers", value: String(filteredCustomers.length) },
            { label: isAr ? "إجمالي المديونيات" : "Total Receivables", value: fmtMoney(totalReceivables) },
          ],
          columns: [
            { key: "name", label: isAr ? "العميل" : "Customer", isBold: true },
            { key: "phone", label: isAr ? "الهاتف" : "Phone" },
            { key: "city", label: isAr ? "المدينة" : "City" },
            { key: "balance", label: isAr ? "الرصيد" : "Balance", align: "right", isBold: true },
          ],
          rows: filteredCustomers.map((c) => ({
            name: c.name || "---",
            phone: c.phone || "---",
            city: [c.governorate, c.city].filter(Boolean).join(" - ") || "---",
            balance: fmtMoney(Number(c.balance || 0)),
          })),
        };

      case "suppliers":
        return {
          title: isAr ? "تقرير الموردين والمستحقات" : "Suppliers & Payables Report",
          generatedAt,
          summaryCards: [
            { label: isAr ? "عدد الموردين" : "Suppliers", value: String(filteredSuppliers.length) },
            { label: isAr ? "إجمالي المستحقات" : "Total Payables", value: fmtMoney(totalPayables) },
          ],
          columns: [
            { key: "name", label: isAr ? "المورد" : "Supplier", isBold: true },
            { key: "phone", label: isAr ? "الهاتف" : "Phone" },
            { key: "address", label: isAr ? "العنوان" : "Address" },
            { key: "balance", label: isAr ? "الرصيد" : "Balance", align: "right", isBold: true },
          ],
          rows: filteredSuppliers.map((s) => ({
            name: s.name || "---",
            phone: s.phone || "---",
            address: s.address || "---",
            balance: fmtMoney(Number(s.balance || 0)),
          })),
        };

      case "users":
        return {
          title: isAr ? "تقرير المستخدمين وفريق العمل" : "Users & Team Report",
          generatedAt,
          summaryCards: [
            { label: isAr ? "إجمالي المستخدمين" : "Total Users", value: String(filteredUsers.length) },
          ],
          columns: [
            { key: "name", label: isAr ? "الاسم" : "Name", isBold: true },
            { key: "username", label: isAr ? "اسم المستخدم" : "Username" },
            { key: "role", label: isAr ? "الدور الوظيفي" : "Role", align: "center", isBold: true },
            { key: "email", label: isAr ? "البريد / الهاتف" : "Contact" },
          ],
          rows: filteredUsers.map((u) => ({
            name: u.fullName || u.username || u.displayName || "---",
            username: u.username || "---",
            role: getRoleLabel(u.role, lang),
            email: u.email || u.phone || "---",
          })),
        };
    }
  }, [
    reportType,
    isAr,
    lang,
    curr,
    periodLabel,
    totalSales,
    totalPurchases,
    totalExpenses,
    totalGrossProfit,
    totalReturns,
    totalHeld,
    totalStockValue,
    totalStockCost,
    totalSafesBalance,
    totalReceivables,
    totalPayables,
    activeSales,
    filteredSales,
    filteredReturns,
    filteredHeld,
    filteredPurchases,
    filteredExpenses,
    filteredProducts,
    filteredCustomers,
    filteredSuppliers,
    filteredUsers,
    products.length,
    safes.length,
    customers.length,
    suppliers.length,
    warehouses,
    warehouseFilter,
  ]);

  const openReportPreview = (fmt: PrintPaperFormat) => {
    setPreviewMode("report");
    setPreviewInvoice(null);
    setPreviewFormat(fmt);
    setPreviewOpen(true);
  };

  const openSaleInvoicePreview = (sale: any, fmt: PrintPaperFormat = "80mm") => {
    const matchedCustomer = customers.find(
      (c) => c.name?.toLowerCase() === String(sale.customerName || "").toLowerCase()
    );
    const items = Array.isArray(sale.items)
      ? sale.items.map((it: any) => ({
          name: it.name || it.productName || "---",
          quantity: Number(it.quantity || 1),
          price: Number(it.price || 0),
          total: Number(it.price || 0) * Number(it.quantity || 1),
        }))
      : [{ name: isAr ? "منتجات" : "Products", quantity: 1, price: Number(sale.total || sale.amount || 0) }];

    const subtotal = Number(
      sale.subtotal ?? items.reduce((a: number, it: any) => a + it.price * it.quantity, 0)
    );
    const discount = Number(sale.discount || 0);
    const taxRate = Number(sale.taxRate || 0);
    const taxAmount = ((subtotal - discount) * taxRate) / 100;
    const total = Number(sale.total ?? sale.amount ?? subtotal - discount + taxAmount);
    const paidAmount = Number(sale.paidAmount ?? total);
    const remainingAmount = Number(sale.remainingAmount ?? Math.max(0, total - paidAmount));

    setPreviewInvoice({
      invoiceNo: sale.invoiceNo || sale.id.slice(0, 8),
      date: extractDate(sale, "createdAt")?.toLocaleString() || new Date().toLocaleString(),
      customerName: sale.customerName || (isAr ? "عميل نقدي" : "Walk-in"),
      customerPhone: sale.customerPhone || matchedCustomer?.phone || "",
      customerEmail: matchedCustomer?.email || "",
      items,
      subtotal,
      discount,
      taxRate,
      taxAmount,
      total,
      paidAmount,
      remainingAmount,
      paymentMethod: sale.paymentMethod || "cash",
      status: sale.status || "paid",
      cashierName: sale.createdBy || "",
    });
    setPreviewMode("invoice");
    setPreviewFormat(fmt);
    setPreviewOpen(true);
  };

  const handleExportExcel = () => {
    const rowsForSheet = activeReportData.rows.map((r) => {
      const obj: Record<string, any> = {};
      activeReportData.columns.forEach((col) => {
        obj[col.label] = r[col.key];
      });
      return obj;
    });
    const ws = XLSX.utils.json_to_sheet(rowsForSheet);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Report");
    XLSX.writeFile(wb, `${reportType}_report_${toDateInputValue(new Date())}.xlsx`);
  };

  const applyQuickRange = (days: number | "all") => {
    if (days === "all") {
      setAllTime(true);
      return;
    }
    setAllTime(false);
    const now = new Date();
    setEndDate(toDateInputValue(now));
    setStartDate(toDateInputValue(new Date(now.getTime() - days * 86400000)));
  };

  const reportTabs: { id: ReportTabId; name: string; icon: React.ReactNode; badge?: number }[] = [
    { id: "general", name: isAr ? "نظرة عامة" : "General Overview", icon: <LayoutDashboard size={16} /> },
    { id: "sales", name: isAr ? "المبيعات" : "Sales", icon: <ShoppingCart size={16} />, badge: filteredSales.length },
    { id: "returns", name: isAr ? "المرتجعات" : "Returns", icon: <RotateCcw size={16} />, badge: filteredReturns.length },
    { id: "held", name: isAr ? "حجوزات الفواتير" : "Held Invoices", icon: <Clock size={16} />, badge: filteredHeld.length },
    { id: "purchases", name: isAr ? "المشتريات" : "Purchases", icon: <RefreshCcw size={16} />, badge: filteredPurchases.length },
    { id: "expenses", name: isAr ? "المصروفات" : "Expenses", icon: <Wallet size={16} />, badge: filteredExpenses.length },
    { id: "profit", name: isAr ? "الربحية" : "Profitability", icon: <TrendingUp size={16} /> },
    { id: "stock", name: isAr ? "المخزون والمخازن" : "Stock & Warehouses", icon: <Box size={16} />, badge: filteredProducts.length },
    { id: "financial", name: isAr ? "المالية وميزان المراجعة" : "Financials", icon: <DollarSign size={16} /> },
    { id: "customers", name: isAr ? "العملاء" : "Customers", icon: <UsersIcon size={16} />, badge: filteredCustomers.length },
    { id: "suppliers", name: isAr ? "الموردين" : "Suppliers", icon: <Building2 size={16} />, badge: filteredSuppliers.length },
    { id: "users", name: isAr ? "المستخدمين" : "Team & Users", icon: <UsersIcon size={16} />, badge: filteredUsers.length },
  ];

  return (
    <div className="space-y-6">
      <Card className="p-5 md:p-8 bg-white/90 backdrop-blur-md rounded-[2.5rem] border-slate-100 shadow-2xl relative overflow-hidden">
        <div className="absolute top-0 left-0 w-full h-1 bg-gradient-to-r from-indigo-500 via-emerald-500 to-indigo-500" />

        {/* Header & Print / PDF Toolbar */}
        <div className="flex flex-col xl:flex-row xl:items-center justify-between gap-4 mb-6">
          <div className="space-y-1">
            <h2 className="text-2xl md:text-3xl font-black text-slate-800 tracking-tight flex items-center gap-3">
              <div className="p-3 bg-indigo-600 rounded-2xl shadow-lg shadow-indigo-200">
                <BarChart3 className="text-white" size={22} />
              </div>
              {isAr ? "مركز التقارير المتقدمة والطباعة" : "Advanced Reports & Print Center"}
            </h2>
            <p className="text-slate-400 font-medium text-xs sm:text-sm">
              {isAr
                ? "معاينة وطباعة جميع التقارير بمقاس A4 و 80 مم وتحميلها PDF أو Excel"
                : "Preview & print all reports in A4 or 80mm thermal format and export PDF/Excel"}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => openReportPreview("a4")}
              className="px-4 py-2.5 rounded-xl bg-slate-900 hover:bg-black text-white text-xs font-black flex items-center gap-2 shadow-md transition-all active:scale-95"
            >
              <FileText size={15} />
              {isAr ? "معاينة وطباعة A4" : "Preview / Print A4"}
            </button>
            <button
              type="button"
              onClick={() => openReportPreview("80mm")}
              className="px-4 py-2.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-black flex items-center gap-2 shadow-md transition-all active:scale-95"
            >
              <Receipt size={15} />
              {isAr ? "طباعة 80 مم" : "Print 80mm"}
            </button>
            <button
              type="button"
              onClick={() => openReportPreview("a4")}
              className="px-4 py-2.5 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-xs font-black flex items-center gap-2 shadow-md transition-all active:scale-95"
            >
              <FileDown size={15} />
              {isAr ? "تحميل PDF" : "Download PDF"}
            </button>
            <button
              type="button"
              onClick={handleExportExcel}
              className="px-4 py-2.5 rounded-xl bg-indigo-50 hover:bg-indigo-100 text-indigo-700 border border-indigo-200 text-xs font-black flex items-center gap-2 transition-all active:scale-95"
            >
              <FileDown size={15} />
              Excel
            </button>
          </div>
        </div>

        {/* Date & Search Filter Toolbar */}
        <div className="grid grid-cols-1 md:grid-cols-12 gap-3 p-4 mb-6 rounded-2xl bg-slate-50 border border-slate-100 items-end">
          <div className="md:col-span-3 space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase flex items-center gap-1">
              <Calendar size={12} /> {isAr ? "من تاريخ" : "From Date"}
            </label>
            <input
              type="date"
              value={startDate}
              onChange={(e) => {
                setAllTime(false);
                setStartDate(e.target.value);
              }}
              className="w-full px-3 py-2 rounded-xl bg-white border border-slate-200 text-xs font-bold outline-none focus:border-indigo-500"
            />
          </div>
          <div className="md:col-span-3 space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase flex items-center gap-1">
              <Calendar size={12} /> {isAr ? "إلى تاريخ" : "To Date"}
            </label>
            <input
              type="date"
              value={endDate}
              onChange={(e) => {
                setAllTime(false);
                setEndDate(e.target.value);
              }}
              className="w-full px-3 py-2 rounded-xl bg-white border border-slate-200 text-xs font-bold outline-none focus:border-indigo-500"
            />
          </div>
          <div className="md:col-span-3 space-y-1">
            <label className="text-[10px] font-black text-slate-400 uppercase flex items-center gap-1">
              <Search size={12} /> {isAr ? "بحث سريع" : "Quick Search"}
            </label>
            <input
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              placeholder={isAr ? "اسم، رقم فاتورة، صنف..." : "Name, invoice #, item..."}
              className="w-full px-3 py-2 rounded-xl bg-white border border-slate-200 text-xs font-bold outline-none focus:border-indigo-500"
            />
          </div>
          <div className="md:col-span-3 flex flex-wrap gap-1.5">
            <button
              type="button"
              onClick={() => applyQuickRange(0)}
              className="px-2.5 py-2 rounded-lg bg-white border border-slate-200 hover:border-indigo-400 text-[11px] font-black text-slate-600"
            >
              {isAr ? "اليوم" : "Today"}
            </button>
            <button
              type="button"
              onClick={() => applyQuickRange(7)}
              className="px-2.5 py-2 rounded-lg bg-white border border-slate-200 hover:border-indigo-400 text-[11px] font-black text-slate-600"
            >
              {isAr ? "7 أيام" : "7D"}
            </button>
            <button
              type="button"
              onClick={() => applyQuickRange(30)}
              className="px-2.5 py-2 rounded-lg bg-white border border-slate-200 hover:border-indigo-400 text-[11px] font-black text-slate-600"
            >
              {isAr ? "30 يوم" : "30D"}
            </button>
            <button
              type="button"
              onClick={() => applyQuickRange("all")}
              className={`px-2.5 py-2 rounded-lg border text-[11px] font-black ${
                allTime
                  ? "bg-indigo-600 text-white border-indigo-600"
                  : "bg-white border-slate-200 text-slate-600 hover:border-indigo-400"
              }`}
            >
              {isAr ? "الكل" : "All"}
            </button>
          </div>
        </div>

        {/* Main Grid: Report Sections Sidebar (Horizontal bar on Mobile/Tablet, Vertical Sidebar on Desktop) */}
        <div className="grid grid-cols-1 lg:grid-cols-4 gap-4 lg:gap-6">
          <div className="space-y-1.5 min-w-0">
            <div className="hidden lg:block p-2 text-[10px] font-black text-slate-400 uppercase tracking-widest bg-slate-50 rounded-lg mb-2 text-center">
              {isAr ? "أقسام التقارير (12 قسم)" : "Report Sections (12)"}
            </div>
            <div className="flex lg:flex-col gap-2 overflow-x-auto lg:overflow-visible scrollbar-hide pb-2 lg:pb-0">
              {reportTabs.map((tab) => (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setReportType(tab.id)}
                  className={`shrink-0 lg:w-full min-h-[44px] flex items-center justify-between gap-2.5 px-3.5 py-2.5 lg:py-3 rounded-2xl border-2 transition-all whitespace-nowrap ${
                    reportType === tab.id
                      ? "bg-indigo-600 border-indigo-600 text-white shadow-lg shadow-indigo-100"
                      : "bg-white border-slate-100 text-slate-600 hover:border-indigo-200"
                  }`}
                >
                  <div className="flex items-center gap-2">
                    <div
                      className={`p-1.5 rounded-lg ${
                        reportType === tab.id ? "bg-white/20 text-white" : "bg-slate-100 text-slate-500"
                      }`}
                    >
                      {tab.icon}
                    </div>
                    <span className="text-xs font-black">{tab.name}</span>
                  </div>
                  <div className="flex items-center gap-1.5">
                    {typeof tab.badge === "number" && (
                      <span
                        className={`px-2 py-0.5 rounded-full text-[10px] font-black ${
                          reportType === tab.id
                            ? "bg-white/20 text-white"
                            : "bg-slate-100 text-slate-500"
                        }`}
                      >
                        {tab.badge}
                      </span>
                    )}
                    {reportType === tab.id && <ArrowRight size={13} className="hidden lg:block" />}
                  </div>
                </button>
              ))}
            </div>
          </div>

          <div className="lg:col-span-3 space-y-5 min-w-0">
            {/* Active Report Title & Summary Cards */}
            <div className="bg-white rounded-3xl p-5 sm:p-6 shadow-sm border border-slate-100 space-y-5">
              <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-4">
                <div>
                  <h3 className="text-lg font-black text-slate-900">{activeReportData.title}</h3>
                  <p className="text-xs text-slate-400 font-semibold mt-0.5">
                    {activeReportData.periodLabel || activeReportData.generatedAt}
                  </p>
                </div>

                {reportType === "stock" && warehouses.length > 0 && (
                  <select
                    value={warehouseFilter}
                    onChange={(e) => setWarehouseFilter(e.target.value)}
                    className="px-3.5 py-2 rounded-xl bg-slate-50 border border-slate-200 text-xs font-black text-slate-700 outline-none"
                  >
                    <option value="all">{isAr ? "كل المخازن" : "All Warehouses"}</option>
                    {warehouses.map((w) => (
                      <option key={w.id} value={w.id}>
                        {w.name}
                      </option>
                    ))}
                  </select>
                )}
              </div>

              {/* KPI Summary Strip */}
              <div className="grid grid-cols-2 md:grid-cols-4 gap-3">
                {activeReportData.summaryCards.map((card, i) => (
                  <div
                    key={i}
                    className="p-4 rounded-2xl bg-slate-50 border border-slate-100 flex flex-col justify-between"
                  >
                    <span className="text-[10px] font-black text-slate-400 uppercase">
                      {card.label}
                    </span>
                    <span className="text-lg font-black text-slate-900 mt-1 font-mono">
                      {card.value}
                    </span>
                  </div>
                ))}
              </div>

              {/* Warehouse Valuation Cards when on Stock tab */}
              {reportType === "stock" && warehouses.length > 0 && (
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  {warehouses.map((wh) => {
                    const whItems = products.filter((p) => p.warehouseId === wh.id);
                    const whVal = whItems.reduce(
                      (s, p) => s + Number(p.quantity || 0) * Number(p.sellingPrice || 0),
                      0
                    );
                    return (
                      <div
                        key={wh.id}
                        className="p-4 rounded-2xl bg-indigo-50/40 border border-indigo-100 flex justify-between items-center"
                      >
                        <div>
                          <p className="font-black text-slate-800 text-sm">{wh.name}</p>
                          <p className="text-[11px] font-bold text-slate-400">
                            {whItems.length} {isAr ? "صنف" : "items"}
                          </p>
                        </div>
                        <p className="font-black text-indigo-700 font-mono">
                          {whVal.toLocaleString()} {curr}
                        </p>
                      </div>
                    );
                  })}
                </div>
              )}

              {/* Data Table */}
              <div className="overflow-x-auto rounded-2xl border border-slate-100">
                <table className="w-full text-xs sm:text-sm">
                  <thead className="bg-slate-50 text-slate-500 font-black uppercase text-[11px] border-b border-slate-100">
                    <tr>
                      <th className="p-3.5 text-center w-10">#</th>
                      {activeReportData.columns.map((col) => (
                        <th
                          key={col.key}
                          className={`p-3.5 ${
                            col.align === "center"
                              ? "text-center"
                              : col.align === "right"
                                ? "text-end"
                                : "text-start"
                          }`}
                        >
                          {col.label}
                        </th>
                      ))}
                      {reportType === "sales" && (
                        <th className="p-3.5 text-center">{isAr ? "طباعة / معاينة" : "Print / View"}</th>
                      )}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {activeReportData.rows.map((row, idx) => (
                      <tr key={idx} className="hover:bg-slate-50/80 transition-colors">
                        <td className="p-3.5 text-center font-mono text-xs text-slate-400">
                          {idx + 1}
                        </td>
                        {activeReportData.columns.map((col) => (
                          <td
                            key={col.key}
                            className={`p-3.5 ${
                              col.isBold ? "font-black text-slate-900" : "text-slate-600 font-medium"
                            } ${
                              col.align === "center"
                                ? "text-center"
                                : col.align === "right"
                                  ? "text-end font-mono"
                                  : "text-start"
                            }`}
                          >
                            {String(row[col.key] ?? "---")}
                          </td>
                        ))}
                        {reportType === "sales" && filteredSales[idx] && (
                          <td className="p-3.5">
                            <div className="flex items-center justify-center gap-1">
                              <button
                                type="button"
                                onClick={() => openSaleInvoicePreview(filteredSales[idx], "80mm")}
                                title={isAr ? "معاينة 80 مم" : "Preview 80mm"}
                                className="p-1.5 rounded-lg bg-emerald-50 text-emerald-700 hover:bg-emerald-100 transition-colors"
                              >
                                <Receipt size={14} />
                              </button>
                              <button
                                type="button"
                                onClick={() => openSaleInvoicePreview(filteredSales[idx], "a4")}
                                title={isAr ? "معاينة A4 و PDF" : "Preview A4 & PDF"}
                                className="p-1.5 rounded-lg bg-indigo-50 text-indigo-700 hover:bg-indigo-100 transition-colors"
                              >
                                <Eye size={14} />
                              </button>
                            </div>
                          </td>
                        )}
                      </tr>
                    ))}
                    {activeReportData.rows.length === 0 && (
                      <tr>
                        <td
                          colSpan={activeReportData.columns.length + (reportType === "sales" ? 2 : 1)}
                          className="p-12 text-center text-slate-400 font-bold"
                        >
                          {isAr ? "لا توجد بيانات مطابقة في الفترة المحددة" : "No matching records in selected range"}
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>

              {/* Bottom quick print bar */}
              <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-100 text-xs text-slate-400">
                <span>
                  {isAr
                    ? `إجمالي السجلات المعروضة: ${activeReportData.rows.length}`
                    : `Showing ${activeReportData.rows.length} rows`}
                </span>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    onClick={() => openReportPreview("80mm")}
                    className="px-3 py-1.5 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 font-black flex items-center gap-1.5"
                  >
                    <Printer size={13} />
                    {isAr ? "معاينة 80 مم" : "80mm Preview"}
                  </button>
                  <button
                    type="button"
                    onClick={() => openReportPreview("a4")}
                    className="px-3 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white font-black flex items-center gap-1.5"
                  >
                    <Printer size={13} />
                    {isAr ? "معاينة A4 / PDF" : "A4 / PDF Preview"}
                  </button>
                </div>
              </div>
            </div>
          </div>
        </div>
      </Card>

      <DocumentPreviewModal
        isOpen={previewOpen}
        onClose={() => setPreviewOpen(false)}
        lang={lang}
        currency={curr}
        company={companyInfo}
        mode={previewMode}
        report={previewMode === "report" ? activeReportData : null}
        invoice={previewMode === "invoice" ? previewInvoice : null}
        initialFormat={previewFormat}
      />
    </div>
  );
};
