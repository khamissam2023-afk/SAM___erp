import React, { useState, useMemo, useRef } from "react";
import * as XLSX from "xlsx";
import {
  FileSpreadsheet,
  Download,
  Upload,
  Printer,
  Search,
  Plus,
  Check,
  X,
  FileText,
  DollarSign,
  Edit2,
  Trash2,
  ChevronRight,
  ChevronLeft,
  ArrowUpDown,
  CheckCircle2,
  AlertTriangle,
} from "lucide-react";

export interface CustomerStats {
  totalSales: number;
  totalPaid: number;
  balance: number;
  balanceLabel: string;
}

interface CustomersExcelSheetProps {
  customers: any[];
  lang: "ar" | "en";
  currency: string;
  getCustomerStats: (customer: any) => CustomerStats;
  onUpdateCustomerCell: (
    customerId: string,
    field: string,
    value: any
  ) => Promise<void>;
  onQuickAddRow: (row: {
    name: string;
    phone: string;
    country: string;
    province: string;
    city: string;
    street: string;
    openingBalance: number;
    balanceType: "debit" | "credit";
  }) => Promise<void>;
  onBulkImport: (
    rows: Array<{
      name: string;
      phone: string;
      country: string;
      province: string;
      city: string;
      street: string;
      openingBalance: number;
      balanceType: "debit" | "credit";
    }>
  ) => Promise<number>;
  onOpenStatement: (customer: any) => void;
  onOpenPayment: (customer: any) => void;
  onOpenFullEdit: (customer: any) => void;
  onRequestDelete: (customer: any) => void;
  searchTerm: string;
  onSearchTermChange: (val: string) => void;
}

type SheetId = "all" | "debit" | "credit" | "settled";

type EditableField =
  | "name"
  | "phone"
  | "country"
  | "province"
  | "city"
  | "street"
  | "openingBalance"
  | "balanceType";

const COLUMNS: Array<{
  letter: string;
  key: string;
  labelAr: string;
  labelEn: string;
  editable?: boolean;
  align?: "right" | "center" | "left";
  minW: string;
  sortable?: boolean;
}> = [
  { letter: "A", key: "name", labelAr: "اسم العميل", labelEn: "Customer Name", editable: true, align: "right", minW: "min-w-[180px]", sortable: true },
  { letter: "B", key: "phone", labelAr: "رقم الهاتف", labelEn: "Phone", editable: true, align: "center", minW: "min-w-[130px]", sortable: true },
  { letter: "C", key: "country", labelAr: "البلد", labelEn: "Country", editable: true, align: "center", minW: "min-w-[100px]", sortable: true },
  { letter: "D", key: "province", labelAr: "المحافظة", labelEn: "Province", editable: true, align: "center", minW: "min-w-[115px]", sortable: true },
  { letter: "E", key: "city", labelAr: "المدينة", labelEn: "City", editable: true, align: "center", minW: "min-w-[115px]", sortable: true },
  { letter: "F", key: "street", labelAr: "العنوان بالتفصيل", labelEn: "Address", editable: true, align: "right", minW: "min-w-[170px]", sortable: false },
  { letter: "G", key: "openingBalance", labelAr: "الرصيد الافتتاحي", labelEn: "Opening Bal", editable: true, align: "center", minW: "min-w-[120px]", sortable: true },
  { letter: "H", key: "balanceType", labelAr: "نوع الرصيد", labelEn: "Bal Type", editable: true, align: "center", minW: "min-w-[105px]", sortable: true },
  { letter: "I", key: "totalSales", labelAr: "إجمالي المبيعات", labelEn: "Total Sales", editable: false, align: "center", minW: "min-w-[125px]", sortable: true },
  { letter: "J", key: "totalPaid", labelAr: "إجمالي المحصل", labelEn: "Total Paid", editable: false, align: "center", minW: "min-w-[125px]", sortable: true },
  { letter: "K", key: "balance", labelAr: "الرصيد الحالي", labelEn: "Current Balance", editable: false, align: "center", minW: "min-w-[145px]", sortable: true },
  { letter: "L", key: "actions", labelAr: "إجراءات", labelEn: "Actions", editable: false, align: "center", minW: "min-w-[155px]", sortable: false },
];

export const CustomersExcelSheet: React.FC<CustomersExcelSheetProps> = ({
  customers,
  lang,
  currency,
  getCustomerStats,
  onUpdateCustomerCell,
  onQuickAddRow,
  onBulkImport,
  onOpenStatement,
  onOpenPayment,
  onOpenFullEdit,
  onRequestDelete,
  searchTerm,
  onSearchTermChange,
}) => {
  const isAr = lang === "ar";
  const [activeSheet, setActiveSheet] = useState<SheetId>("all");
  const [pageSize, setPageSize] = useState<number>(25);
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [sortCol, setSortCol] = useState<string>("name");
  const [sortDir, setSortDir] = useState<"asc" | "desc">("asc");

  // Active cell selection & inline editing
  const [selectedCell, setSelectedCell] = useState<{
    rowIdx: number;
    colIdx: number;
    customerId: string;
  } | null>(null);
  const [editingCell, setEditingCell] = useState<{
    customerId: string;
    field: EditableField;
  } | null>(null);
  const [editDraft, setEditDraft] = useState<string>("");
  const [savingCell, setSavingCell] = useState<boolean>(false);

  // Quick-add row at the bottom of the sheet
  const [quickRow, setQuickRow] = useState({
    name: "",
    phone: "",
    country: "Egypt",
    province: "",
    city: "",
    street: "",
    openingBalance: "0",
    balanceType: "debit" as "debit" | "credit",
  });
  const [savingQuickRow, setSavingQuickRow] = useState(false);
  const quickNameInputRef = useRef<HTMLInputElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const [sheetNotice, setSheetNotice] = useState<{
    type: "success" | "error";
    text: string;
  } | null>(null);

  // Enrich customers with computed financial stats once
  const enrichedCustomers = useMemo(() => {
    return customers.map((c) => {
      const stats = getCustomerStats(c);
      return {
        ...c,
        _stats: stats,
      };
    });
  }, [customers, getCustomerStats]);

  // Sheet tab counts
  const sheetCounts = useMemo(() => {
    let debit = 0;
    let credit = 0;
    let settled = 0;
    for (const c of enrichedCustomers) {
      if (c._stats.balance > 0) debit++;
      else if (c._stats.balance < 0) credit++;
      else settled++;
    }
    return {
      all: enrichedCustomers.length,
      debit,
      credit,
      settled,
    };
  }, [enrichedCustomers]);

  // Filter by sheet tab + search query + sorting
  const filteredAndSorted = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    const list = enrichedCustomers.filter((c) => {
      if (activeSheet === "debit" && !(c._stats.balance > 0)) return false;
      if (activeSheet === "credit" && !(c._stats.balance < 0)) return false;
      if (activeSheet === "settled" && c._stats.balance !== 0) return false;

      if (!q) return true;
      return (
        (c.name || "").toLowerCase().includes(q) ||
        (c.phone || "").toLowerCase().includes(q) ||
        (c.country || "").toLowerCase().includes(q) ||
        (c.province || "").toLowerCase().includes(q) ||
        (c.city || "").toLowerCase().includes(q) ||
        (c.street || "").toLowerCase().includes(q)
      );
    });

    const sorted = [...list].sort((a, b) => {
      let va: any;
      let vb: any;
      if (sortCol === "totalSales" || sortCol === "totalPaid" || sortCol === "balance") {
        va = a._stats[sortCol] || 0;
        vb = b._stats[sortCol] || 0;
      } else if (sortCol === "openingBalance") {
        va = Number(a.openingBalance || 0);
        vb = Number(b.openingBalance || 0);
      } else {
        va = (a[sortCol] || "").toString().toLowerCase();
        vb = (b[sortCol] || "").toString().toLowerCase();
      }
      if (va < vb) return sortDir === "asc" ? -1 : 1;
      if (va > vb) return sortDir === "asc" ? 1 : -1;
      return 0;
    });

    return sorted;
  }, [enrichedCustomers, activeSheet, searchTerm, sortCol, sortDir]);

  // Pagination ("صفحات إكسل")
  const effectivePageSize = pageSize <= 0 ? Math.max(1, filteredAndSorted.length) : pageSize;
  const totalPages = Math.max(1, Math.ceil(filteredAndSorted.length / effectivePageSize));
  const safePage = Math.min(currentPage, totalPages);
  const startIndex = (safePage - 1) * effectivePageSize;
  const paginatedRows = useMemo(() => {
    if (pageSize <= 0) return filteredAndSorted;
    return filteredAndSorted.slice(startIndex, startIndex + effectivePageSize);
  }, [filteredAndSorted, pageSize, startIndex, effectivePageSize]);

  // Totals for active sheet
  const sheetTotals = useMemo(() => {
    return filteredAndSorted.reduce(
      (acc, c) => {
        acc.opening += Number(c.openingBalance || 0);
        acc.sales += Number(c._stats.totalSales || 0);
        acc.paid += Number(c._stats.totalPaid || 0);
        acc.balance += Number(c._stats.balance || 0);
        return acc;
      },
      { opening: 0, sales: 0, paid: 0, balance: 0 }
    );
  }, [filteredAndSorted]);

  const handleSort = (colKey: string) => {
    if (sortCol === colKey) {
      setSortDir((d) => (d === "asc" ? "desc" : "asc"));
    } else {
      setSortCol(colKey);
      setSortDir("asc");
    }
  };

  const startEditingCell = (customer: any, field: EditableField, rowIdx: number, colIdx: number) => {
    setSelectedCell({ rowIdx, colIdx, customerId: customer.id });
    setEditingCell({ customerId: customer.id, field });
    const raw = customer[field];
    setEditDraft(raw !== undefined && raw !== null ? String(raw) : field === "balanceType" ? "debit" : "");
  };

  const commitCellEdit = async (customer: any, field: EditableField, valueToSave?: string) => {
    const valStr = valueToSave !== undefined ? valueToSave : editDraft;
    setEditingCell(null);

    let parsedValue: any = valStr.trim();
    if (field === "name") {
      if (!parsedValue) {
        setSheetNotice({
          type: "error",
          text: isAr ? "لا يمكن ترك اسم العميل فارغاً" : "Customer name cannot be empty",
        });
        return;
      }
      parsedValue = parsedValue.slice(0, 100);
    } else if (field === "phone") {
      parsedValue = parsedValue.slice(0, 30);
    } else if (field === "country" || field === "province" || field === "city") {
      parsedValue = parsedValue.slice(0, 100);
    } else if (field === "street") {
      parsedValue = parsedValue.slice(0, 200);
    } else if (field === "openingBalance") {
      parsedValue = Number(parsedValue) || 0;
    } else if (field === "balanceType") {
      parsedValue = parsedValue === "credit" ? "credit" : "debit";
    }

    const prevValue =
      field === "openingBalance"
        ? Number(customer.openingBalance || 0)
        : field === "balanceType"
          ? customer.balanceType || "debit"
          : (customer[field] || "").toString().trim();

    if (parsedValue === prevValue) return;

    setSavingCell(true);
    try {
      await onUpdateCustomerCell(customer.id, field, parsedValue);
      setSheetNotice({
        type: "success",
        text: isAr ? `تم حفظ التعديل للعميل "${field === "name" ? parsedValue : customer.name}"` : "Cell saved",
      });
    } catch {
      setSheetNotice({
        type: "error",
        text: isAr ? "تعذر حفظ التعديل، حاول مرة أخرى" : "Failed to save cell",
      });
    } finally {
      setSavingCell(false);
    }
  };

  const handleSaveQuickRow = async () => {
    if (!quickRow.name.trim()) {
      setSheetNotice({
        type: "error",
        text: isAr ? "برجاء إدخال اسم العميل في الصف الجديد" : "Enter customer name in the new row",
      });
      quickNameInputRef.current?.focus();
      return;
    }
    setSavingQuickRow(true);
    setSheetNotice(null);
    try {
      await onQuickAddRow({
        name: quickRow.name.trim().slice(0, 100),
        phone: quickRow.phone.trim().slice(0, 30),
        country: quickRow.country.trim().slice(0, 100) || "Egypt",
        province: quickRow.province.trim().slice(0, 100),
        city: quickRow.city.trim().slice(0, 100),
        street: quickRow.street.trim().slice(0, 200),
        openingBalance: Number(quickRow.openingBalance) || 0,
        balanceType: quickRow.balanceType,
      });
      setQuickRow({
        name: "",
        phone: "",
        country: "Egypt",
        province: "",
        city: "",
        street: "",
        openingBalance: "0",
        balanceType: "debit",
      });
      setSheetNotice({
        type: "success",
        text: isAr ? "تمت إضافة صف العميل الجديد وحفظه بنجاح" : "New customer row added successfully",
      });
      quickNameInputRef.current?.focus();
    } catch {
      setSheetNotice({
        type: "error",
        text: isAr ? "تعذر إضافة الصف الجديد" : "Failed to add new row",
      });
    } finally {
      setSavingQuickRow(false);
    }
  };

  // Multi-sheet Excel Workbook Export (.xlsx)
  const handleExportWorkbook = () => {
    const mapRows = (list: any[]) =>
      list.map((c, idx) => ({
        "#": idx + 1,
        [isAr ? "اسم العميل" : "Customer Name"]: c.name || "",
        [isAr ? "رقم الهاتف" : "Phone"]: c.phone || "",
        [isAr ? "البلد" : "Country"]: c.country || "",
        [isAr ? "المحافظة" : "Province"]: c.province || "",
        [isAr ? "المدينة" : "City"]: c.city || "",
        [isAr ? "العنوان" : "Address"]: c.street || "",
        [isAr ? "الرصيد الافتتاحي" : "Opening Balance"]: Number(c.openingBalance || 0),
        [isAr ? "نوع الرصيد" : "Balance Type"]:
          c.balanceType === "credit" ? (isAr ? "دائن" : "Credit") : isAr ? "مدين" : "Debit",
        [isAr ? "إجمالي المبيعات" : "Total Sales"]: Number(c._stats.totalSales || 0),
        [isAr ? "إجمالي المحصل" : "Total Paid"]: Number(c._stats.totalPaid || 0),
        [isAr ? "الرصيد الحالي" : "Current Balance"]: Number(c._stats.balance || 0),
        [isAr ? "الحالة" : "Status"]:
          c._stats.balance > 0
            ? isAr ? "مدين" : "Debit"
            : c._stats.balance < 0
              ? isAr ? "دائن" : "Credit"
              : isAr ? "متزن" : "Settled",
      }));

    const wb = XLSX.utils.book_new();
    const sheets: Array<{ title: string; rows: any[] }> = [
      { title: isAr ? "جميع العملاء" : "All Customers", rows: enrichedCustomers },
      {
        title: isAr ? "العملاء المدينون" : "Debit Customers",
        rows: enrichedCustomers.filter((c) => c._stats.balance > 0),
      },
      {
        title: isAr ? "العملاء الدائنون" : "Credit Customers",
        rows: enrichedCustomers.filter((c) => c._stats.balance < 0),
      },
      {
        title: isAr ? "أرصدة متزنة" : "Settled",
        rows: enrichedCustomers.filter((c) => c._stats.balance === 0),
      },
    ];

    sheets.forEach((s) => {
      const ws = XLSX.utils.json_to_sheet(mapRows(s.rows));
      ws["!cols"] = [
        { wch: 5 },
        { wch: 24 },
        { wch: 16 },
        { wch: 12 },
        { wch: 14 },
        { wch: 14 },
        { wch: 24 },
        { wch: 14 },
        { wch: 12 },
        { wch: 14 },
        { wch: 14 },
        { wch: 15 },
        { wch: 10 },
      ];
      XLSX.utils.book_append_sheet(wb, ws, s.title.slice(0, 31));
    });

    const dateTag = new Date().toISOString().split("T")[0];
    XLSX.writeFile(wb, `Customers_Workbook_${dateTag}.xlsx`);
    setSheetNotice({
      type: "success",
      text: isAr
        ? "تم تصدير ملف إكسل شامل (4 أوراق عمل) بنجاح"
        : "Exported multi-sheet Excel workbook successfully",
    });
  };

  // Excel / CSV Import
  const handleImportFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = "";
    if (!file) return;

    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: "array" });
      const firstSheet = wb.Sheets[wb.SheetNames[0]];
      const rawRows = XLSX.utils.sheet_to_json<Record<string, any>>(firstSheet, { defval: "" });

      const parsed = rawRows
        .map((r) => {
          const name = String(
            r["اسم العميل"] ?? r["العميل"] ?? r["الاسم"] ?? r["Customer Name"] ?? r["Name"] ?? r["name"] ?? ""
          ).trim();
          if (!name) return null;
          const phone = String(
            r["رقم الهاتف"] ?? r["الهاتف"] ?? r["الموبايل"] ?? r["Phone"] ?? r["phone"] ?? ""
          ).trim();
          const country = String(r["البلد"] ?? r["Country"] ?? r["country"] ?? "Egypt").trim() || "Egypt";
          const province = String(r["المحافظة"] ?? r["Province"] ?? r["province"] ?? "").trim();
          const city = String(r["المدينة"] ?? r["City"] ?? r["city"] ?? "").trim();
          const street = String(
            r["العنوان"] ?? r["العنوان بالتفصيل"] ?? r["Address"] ?? r["street"] ?? ""
          ).trim();
          const openingBalance = Number(
            r["الرصيد الافتتاحي"] ?? r["Opening Balance"] ?? r["openingBalance"] ?? 0
          ) || 0;
          const rawType = String(
            r["نوع الرصيد"] ?? r["Balance Type"] ?? r["balanceType"] ?? "debit"
          ).toLowerCase();
          const balanceType: "debit" | "credit" =
            rawType.includes("دائن") || rawType.includes("credit") ? "credit" : "debit";

          return {
            name: name.slice(0, 100),
            phone: phone.slice(0, 30),
            country: country.slice(0, 100),
            province: province.slice(0, 100),
            city: city.slice(0, 100),
            street: street.slice(0, 200),
            openingBalance,
            balanceType,
          };
        })
        .filter(Boolean) as Array<{
        name: string;
        phone: string;
        country: string;
        province: string;
        city: string;
        street: string;
        openingBalance: number;
        balanceType: "debit" | "credit";
      }>;

      if (parsed.length === 0) {
        setSheetNotice({
          type: "error",
          text: isAr
            ? "لم يتم العثور على صفوف صالحة في الملف (تأكد من وجود عمود اسم العميل)"
            : "No valid customer rows found in file",
        });
        return;
      }

      const addedCount = await onBulkImport(parsed);
      setSheetNotice({
        type: "success",
        text: isAr
          ? `تم استيراد ${addedCount} عميل من ملف إكسل بنجاح`
          : `Imported ${addedCount} customers from Excel successfully`,
      });
    } catch {
      setSheetNotice({
        type: "error",
        text: isAr ? "تعذر قراءة ملف إكسل، تأكد من صيغة الملف" : "Failed to parse Excel file",
      });
    }
  };

  // Print active Excel sheet cleanly via hidden iframe (no window.open)
  const handlePrintSheet = () => {
    const sheetTitle =
      activeSheet === "all"
        ? isAr ? "ورقة 1 — جميع العملاء" : "Sheet 1 — All Customers"
        : activeSheet === "debit"
          ? isAr ? "ورقة 2 — العملاء المدينون" : "Sheet 2 — Debit Customers"
          : activeSheet === "credit"
            ? isAr ? "ورقة 3 — العملاء الدائنون" : "Sheet 3 — Credit Customers"
            : isAr ? "ورقة 4 — أرصدة متزنة" : "Sheet 4 — Settled Customers";

    const rowsHtml = filteredAndSorted
      .map(
        (c, idx) => `
      <tr>
        <td style="text-align:center;background:#f8fafc;font-weight:700;">${idx + 1}</td>
        <td style="font-weight:700;">${c.name || ""}</td>
        <td style="text-align:center;direction:ltr;">${c.phone || "-"}</td>
        <td style="text-align:center;">${c.province || "-"}</td>
        <td style="text-align:center;">${c.city || "-"}</td>
        <td>${c.street || "-"}</td>
        <td style="text-align:center;">${Number(c.openingBalance || 0).toLocaleString()}</td>
        <td style="text-align:center;">${Number(c._stats.totalSales || 0).toLocaleString()}</td>
        <td style="text-align:center;">${Number(c._stats.totalPaid || 0).toLocaleString()}</td>
        <td style="text-align:center;font-weight:900;color:${c._stats.balance > 0 ? "#be123c" : c._stats.balance < 0 ? "#047857" : "#475569"};">
          ${Math.abs(c._stats.balance).toLocaleString()} ${currency} (${c._stats.balance === 0 ? (isAr ? "متزن" : "0") : c._stats.balanceLabel})
        </td>
      </tr>`
      )
      .join("");

    const iframe = document.createElement("iframe");
    iframe.style.position = "fixed";
    iframe.style.right = "0";
    iframe.style.bottom = "0";
    iframe.style.width = "0";
    iframe.style.height = "0";
    iframe.style.border = "0";
    document.body.appendChild(iframe);

    const doc = iframe.contentDocument || iframe.contentWindow?.document;
    if (!doc) return;
    doc.open();
    doc.write(`<!DOCTYPE html>
<html dir="${isAr ? "rtl" : "ltr"}">
<head>
  <meta charset="utf-8" />
  <title>${sheetTitle}</title>
  <style>
    @page { size: A4 landscape; margin: 10mm; }
    body { font-family: 'Cairo', Arial, sans-serif; color: #0f172a; margin: 0; font-size: 11px; }
    .hdr { display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid #107c41; padding-bottom: 8px; margin-bottom: 12px; }
    .hdr h2 { margin: 0; color: #107c41; font-size: 18px; }
    table { width: 100%; border-collapse: collapse; }
    th, td { border: 1px solid #cbd5e1; padding: 6px 8px; }
    th { background: #ecfdf5; color: #065f46; font-weight: 800; font-size: 11px; }
    tfoot td { background: #f1f5f9; font-weight: 900; }
  </style>
</head>
<body>
  <div class="hdr">
    <h2>${sheetTitle}</h2>
    <div>${new Date().toLocaleDateString(isAr ? "ar-EG" : "en-US")} — ${filteredAndSorted.length} ${isAr ? "عميل" : "customers"}</div>
  </div>
  <table>
    <thead>
      <tr>
        <th>#</th>
        <th>${isAr ? "اسم العميل" : "Customer Name"}</th>
        <th>${isAr ? "رقم الهاتف" : "Phone"}</th>
        <th>${isAr ? "المحافظة" : "Province"}</th>
        <th>${isAr ? "المدينة" : "City"}</th>
        <th>${isAr ? "العنوان" : "Address"}</th>
        <th>${isAr ? "الافتتاحي" : "Opening"}</th>
        <th>${isAr ? "المبيعات" : "Sales"}</th>
        <th>${isAr ? "المحصل" : "Paid"}</th>
        <th>${isAr ? "الرصيد الحالي" : "Balance"}</th>
      </tr>
    </thead>
    <tbody>${rowsHtml}</tbody>
    <tfoot>
      <tr>
        <td colspan="6" style="text-align:center;">${isAr ? "الإجمالي" : "Totals"}</td>
        <td style="text-align:center;">${sheetTotals.opening.toLocaleString()}</td>
        <td style="text-align:center;">${sheetTotals.sales.toLocaleString()}</td>
        <td style="text-align:center;">${sheetTotals.paid.toLocaleString()}</td>
        <td style="text-align:center;">${sheetTotals.balance.toLocaleString()} ${currency}</td>
      </tr>
    </tfoot>
  </table>
</body>
</html>`);
    doc.close();
    setTimeout(() => {
      iframe.contentWindow?.focus();
      iframe.contentWindow?.print();
      setTimeout(() => {
        document.body.removeChild(iframe);
      }, 1500);
    }, 250);
  };

  // Active cell metadata for the Excel Formula Bar
  const activeCellInfo = useMemo(() => {
    if (!selectedCell) {
      return {
        coord: "A1",
        formula: isAr
          ? "اضغط مرتين على أي خلية للتعديل الفوري كصفحة إكسل"
          : "Double-click any cell to edit directly like Excel",
      };
    }
    const col = COLUMNS[selectedCell.colIdx];
    const rowNum = startIndex + selectedCell.rowIdx + 1;
    const customer = paginatedRows[selectedCell.rowIdx];
    if (!col || !customer) {
      return { coord: "A1", formula: "" };
    }
    const coord = `${col.letter}${rowNum}`;
    if (col.key === "totalSales") {
      return {
        coord,
        formula: `=SUMIF(Sales!Customer, A${rowNum}, Sales!Total)  ➜  ${customer._stats.totalSales.toLocaleString()} ${currency}`,
      };
    }
    if (col.key === "totalPaid") {
      return {
        coord,
        formula: `=SUMIF(Payments!Customer, A${rowNum})  ➜  ${customer._stats.totalPaid.toLocaleString()} ${currency}`,
      };
    }
    if (col.key === "balance") {
      return {
        coord,
        formula: `=G${rowNum} + I${rowNum} - J${rowNum}  ➜  ${customer._stats.balance.toLocaleString()} ${currency}`,
      };
    }
    if (col.key === "balanceType") {
      return {
        coord,
        formula: customer.balanceType === "credit" ? (isAr ? "دائن (Credit)" : "Credit") : isAr ? "مدين (Debit)" : "Debit",
      };
    }
    return {
      coord,
      formula: String(customer[col.key] ?? ""),
    };
  }, [selectedCell, startIndex, paginatedRows, currency, isAr]);

  const sheetTabs: Array<{ id: SheetId; labelAr: string; labelEn: string; count: number; dotClass: string }> = [
    { id: "all", labelAr: "ورقة 1: جميع العملاء", labelEn: "Sheet 1: All Customers", count: sheetCounts.all, dotClass: "bg-emerald-600" },
    { id: "debit", labelAr: "ورقة 2: العملاء المدينون", labelEn: "Sheet 2: Debit", count: sheetCounts.debit, dotClass: "bg-rose-500" },
    { id: "credit", labelAr: "ورقة 3: العملاء الدائنون", labelEn: "Sheet 3: Credit", count: sheetCounts.credit, dotClass: "bg-sky-500" },
    { id: "settled", labelAr: "ورقة 4: أرصدة متزنة", labelEn: "Sheet 4: Settled", count: sheetCounts.settled, dotClass: "bg-slate-400" },
  ];

  return (
    <div className="bg-white rounded-2xl border border-slate-300 shadow-xl overflow-hidden flex flex-col">
      {/* EXCEL GREEN TITLE & RIBBON BAR */}
      <div className="bg-[#107c41] text-white px-4 py-2.5 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-2.5">
          <div className="w-8 h-8 rounded-lg bg-white/15 flex items-center justify-center">
            <FileSpreadsheet size={18} className="text-white" />
          </div>
          <div>
            <div className="font-black text-sm leading-tight">
              {isAr ? "مصنف العملاء — صفحات إكسل التفاعلية" : "Customers Workbook — Interactive Excel Sheets"}
            </div>
            <div className="text-[10px] text-emerald-100 font-bold">
              {isAr
                ? "تعديل فوري داخل الخلايا • أوراق عمل متعددة • استيراد وتصدير Excel (.xlsx)"
                : "Inline cell editing • Multi-sheet tabs • Import & Export .xlsx"}
            </div>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-1.5">
          <button
            type="button"
            onClick={() => quickNameInputRef.current?.focus()}
            className="px-3 py-1.5 rounded-lg bg-white/15 hover:bg-white/25 text-white text-xs font-black flex items-center gap-1.5 transition-all"
          >
            <Plus size={14} />
            {isAr ? "صف جديد" : "New Row"}
          </button>

          <button
            type="button"
            onClick={handleExportWorkbook}
            className="px-3 py-1.5 rounded-lg bg-white text-[#107c41] hover:bg-emerald-50 text-xs font-black flex items-center gap-1.5 shadow-sm transition-all"
          >
            <Download size={14} />
            {isAr ? "تصدير Excel" : "Export .xlsx"}
          </button>

          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="px-3 py-1.5 rounded-lg bg-white/15 hover:bg-white/25 text-white text-xs font-black flex items-center gap-1.5 transition-all"
          >
            <Upload size={14} />
            {isAr ? "استيراد Excel" : "Import .xlsx"}
          </button>
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            onChange={handleImportFile}
            className="hidden"
          />

          <button
            type="button"
            onClick={handlePrintSheet}
            className="px-3 py-1.5 rounded-lg bg-white/15 hover:bg-white/25 text-white text-xs font-black flex items-center gap-1.5 transition-all"
          >
            <Printer size={14} />
            {isAr ? "طباعة الورقة" : "Print Sheet"}
          </button>
        </div>
      </div>

      {/* EXCEL FORMULA BAR & QUICK FILTER BAR */}
      <div className="bg-slate-100 border-b border-slate-300 px-3 py-2 flex flex-wrap items-center gap-2">
        {/* Name Box (A1) */}
        <div className="px-3 py-1 bg-white border border-slate-300 rounded text-xs font-black font-mono text-slate-700 min-w-[54px] text-center shadow-inner">
          {activeCellInfo.coord}
        </div>
        {/* fx badge */}
        <div className="px-2 py-1 text-xs font-black italic text-emerald-700 select-none">fx</div>
        {/* Formula / Active Cell Content */}
        <div className="flex-1 min-w-[180px] px-3 py-1 bg-white border border-slate-300 rounded text-xs font-bold text-slate-700 truncate">
          {activeCellInfo.formula}
        </div>

        {/* Inline Sheet Search */}
        <div className="relative w-full sm:w-56">
          <Search size={13} className="absolute left-2.5 top-1/2 -translate-y-1/2 text-slate-400" />
          <input
            value={searchTerm}
            onChange={(e) => {
              onSearchTermChange(e.target.value);
              setCurrentPage(1);
            }}
            placeholder={isAr ? "بحث بالاسم، الهاتف، المدينة..." : "Filter name, phone, city..."}
            className="w-full pl-8 pr-2.5 py-1 bg-white border border-slate-300 rounded text-xs font-bold text-slate-700 outline-none focus:border-emerald-600 focus:ring-2 focus:ring-emerald-100"
          />
        </div>

        {/* Rows Per Page Selector */}
        <div className="flex items-center gap-1.5 text-[11px] font-bold text-slate-600">
          <span>{isAr ? "صف/صفحة:" : "Rows/page:"}</span>
          <select
            value={pageSize}
            onChange={(e) => {
              setPageSize(Number(e.target.value));
              setCurrentPage(1);
            }}
            className="px-2 py-1 bg-white border border-slate-300 rounded text-xs font-black text-slate-700 outline-none"
          >
            <option value={25}>25</option>
            <option value={50}>50</option>
            <option value={100}>100</option>
            <option value={0}>{isAr ? "الكل" : "All"}</option>
          </select>
        </div>
      </div>

      {/* INLINE SHEET FEEDBACK BANNER */}
      {sheetNotice && (
        <div
          className={`px-4 py-2 text-xs font-bold flex items-center justify-between border-b ${
            sheetNotice.type === "success"
              ? "bg-emerald-50 text-emerald-800 border-emerald-200"
              : "bg-rose-50 text-rose-800 border-rose-200"
          }`}
        >
          <span className="flex items-center gap-2">
            {sheetNotice.type === "success" ? <CheckCircle2 size={14} /> : <AlertTriangle size={14} />}
            {sheetNotice.text}
          </span>
          <button
            type="button"
            onClick={() => setSheetNotice(null)}
            className="opacity-60 hover:opacity-100"
          >
            <X size={14} />
          </button>
        </div>
      )}

      {/* EXCEL GRID CONTAINER WITH VISIBLE SCROLLBARS */}
      <div className="overflow-x-auto overflow-y-auto max-h-[56dvh] sm:max-h-[62dvh] pos-scrollbar bg-white">
        <table className="w-full border-collapse text-xs select-none">
          <thead className="sticky top-0 z-20">
            {/* Row 1: Excel Column Letters A..L */}
            <tr className="bg-[#f3f4f6] text-slate-500">
              <th className="border border-slate-300 w-11 min-w-[44px] py-1 text-center font-mono text-[10px] font-black bg-[#e5e7eb] sticky right-0 rtl:right-0 ltr:left-0 z-30">
                ◢
              </th>
              {COLUMNS.map((col) => (
                <th
                  key={`letter-${col.letter}`}
                  onClick={() => col.sortable && handleSort(col.key)}
                  className={`border border-slate-300 py-1 px-2 text-center font-mono text-[10px] font-black ${
                    col.sortable ? "cursor-pointer hover:bg-emerald-100/70 hover:text-emerald-800" : ""
                  } ${sortCol === col.key ? "bg-emerald-100 text-emerald-800" : ""}`}
                >
                  <span className="inline-flex items-center justify-center gap-1">
                    {col.letter}
                    {col.sortable && (
                      <ArrowUpDown
                        size={10}
                        className={sortCol === col.key ? "text-emerald-700" : "opacity-30"}
                      />
                    )}
                  </span>
                </th>
              ))}
            </tr>

            {/* Row 2: Column Titles */}
            <tr className="bg-emerald-50/90 text-emerald-950 font-black">
              <th className="border border-slate-300 py-2 px-2 text-center bg-[#e5e7eb] text-slate-600 font-mono text-[11px] sticky right-0 rtl:right-0 ltr:left-0 z-30">
                #
              </th>
              {COLUMNS.map((col) => (
                <th
                  key={col.key}
                  onClick={() => col.sortable && handleSort(col.key)}
                  className={`border border-slate-300 py-2 px-2.5 text-[11px] font-black whitespace-nowrap ${col.minW} ${
                    col.align === "right"
                      ? "text-right"
                      : col.align === "left"
                        ? "text-left"
                        : "text-center"
                  } ${col.sortable ? "cursor-pointer hover:bg-emerald-100/70" : ""}`}
                >
                  {isAr ? col.labelAr : col.labelEn}
                  {sortCol === col.key && (
                    <span className="mx-1 text-emerald-700">{sortDir === "asc" ? "▲" : "▼"}</span>
                  )}
                </th>
              ))}
            </tr>
          </thead>

          <tbody>
            {paginatedRows.map((customer, rowIdx) => {
              const displayRowNum = startIndex + rowIdx + 1;
              const stats = customer._stats;
              const isRowSelected = selectedCell?.customerId === customer.id;

              const renderEditableCell = (colIdx: number, field: EditableField, isNumeric = false) => {
                const isSelected =
                  selectedCell?.customerId === customer.id && selectedCell?.colIdx === colIdx;
                const isEditing =
                  editingCell?.customerId === customer.id && editingCell?.field === field;

                if (isEditing) {
                  if (field === "balanceType") {
                    return (
                      <td
                        key={field}
                        className="border border-emerald-600 p-0 bg-white ring-2 ring-inset ring-emerald-600"
                      >
                        <select
                          autoFocus
                          value={editDraft}
                          onChange={(e) => {
                            setEditDraft(e.target.value);
                            commitCellEdit(customer, field, e.target.value);
                          }}
                          onBlur={() => setEditingCell(null)}
                          className="w-full h-full px-2 py-2 bg-white text-xs font-bold outline-none text-center"
                        >
                          <option value="debit">{isAr ? "مدين" : "Debit"}</option>
                          <option value="credit">{isAr ? "دائن" : "Credit"}</option>
                        </select>
                      </td>
                    );
                  }

                  return (
                    <td
                      key={field}
                      className="border border-emerald-600 p-0 bg-white ring-2 ring-inset ring-emerald-600"
                    >
                      <input
                        autoFocus
                        type={isNumeric ? "number" : "text"}
                        dir={field === "phone" ? "ltr" : undefined}
                        value={editDraft}
                        onChange={(e) => setEditDraft(e.target.value)}
                        onBlur={() => commitCellEdit(customer, field)}
                        onKeyDown={(e) => {
                          if (e.key === "Enter") {
                            e.preventDefault();
                            commitCellEdit(customer, field);
                          } else if (e.key === "Escape") {
                            setEditingCell(null);
                          }
                        }}
                        className={`w-full h-full px-2.5 py-2 bg-white text-xs font-bold text-slate-900 outline-none ${
                          isNumeric || field === "phone" ? "text-center font-mono" : "text-start"
                        }`}
                      />
                    </td>
                  );
                }

                const displayValue =
                  field === "balanceType"
                    ? customer.balanceType === "credit"
                      ? isAr ? "دائن" : "Credit"
                      : isAr ? "مدين" : "Debit"
                    : field === "openingBalance"
                      ? Number(customer.openingBalance || 0).toLocaleString()
                      : customer[field] || "";

                return (
                  <td
                    key={field}
                    onClick={() => setSelectedCell({ rowIdx, colIdx, customerId: customer.id })}
                    onDoubleClick={() => startEditingCell(customer, field, rowIdx, colIdx)}
                    title={isAr ? "اضغط مرتين للتعديل المباشر" : "Double-click to edit"}
                    className={`border border-slate-300 px-2.5 py-2 cursor-cell transition-colors ${
                      isSelected ? "ring-2 ring-inset ring-emerald-600 bg-emerald-50/40" : ""
                    } ${
                      field === "name"
                        ? "font-black text-slate-900 text-start"
                        : field === "phone" || field === "openingBalance"
                          ? "font-mono font-bold text-slate-700 text-center"
                          : field === "balanceType"
                            ? "text-center font-bold"
                            : field === "street"
                              ? "text-start text-slate-600"
                              : "text-center text-slate-700"
                    }`}
                    dir={field === "phone" ? "ltr" : undefined}
                  >
                    {field === "balanceType" ? (
                      <span
                        className={`inline-block px-2 py-0.5 rounded text-[10px] font-black ${
                          customer.balanceType === "credit"
                            ? "bg-emerald-100 text-emerald-700"
                            : "bg-amber-100 text-amber-800"
                        }`}
                      >
                        {displayValue}
                      </span>
                    ) : (
                      displayValue || <span className="text-slate-300">—</span>
                    )}
                  </td>
                );
              };

              return (
                <tr
                  key={customer.id}
                  className={`${
                    rowIdx % 2 === 0 ? "bg-white" : "bg-slate-50/60"
                  } hover:bg-emerald-50/30 transition-colors`}
                >
                  {/* Sticky Excel Row Number */}
                  <td
                    className={`border border-slate-300 py-2 px-2 text-center font-mono text-[11px] font-bold sticky right-0 rtl:right-0 ltr:left-0 z-10 ${
                      isRowSelected
                        ? "bg-emerald-600 text-white"
                        : "bg-[#f3f4f6] text-slate-500"
                    }`}
                  >
                    {displayRowNum}
                  </td>

                  {renderEditableCell(0, "name")}
                  {renderEditableCell(1, "phone")}
                  {renderEditableCell(2, "country")}
                  {renderEditableCell(3, "province")}
                  {renderEditableCell(4, "city")}
                  {renderEditableCell(5, "street")}
                  {renderEditableCell(6, "openingBalance", true)}
                  {renderEditableCell(7, "balanceType")}

                  {/* Col I: Total Sales (calculated) */}
                  <td
                    onClick={() => setSelectedCell({ rowIdx, colIdx: 8, customerId: customer.id })}
                    className={`border border-slate-300 px-2.5 py-2 text-center font-mono font-bold text-indigo-700 bg-indigo-50/20 ${
                      selectedCell?.customerId === customer.id && selectedCell?.colIdx === 8
                        ? "ring-2 ring-inset ring-emerald-600"
                        : ""
                    }`}
                  >
                    {stats.totalSales.toLocaleString()}
                  </td>

                  {/* Col J: Total Paid (calculated) */}
                  <td
                    onClick={() => setSelectedCell({ rowIdx, colIdx: 9, customerId: customer.id })}
                    className={`border border-slate-300 px-2.5 py-2 text-center font-mono font-bold text-emerald-700 bg-emerald-50/20 ${
                      selectedCell?.customerId === customer.id && selectedCell?.colIdx === 9
                        ? "ring-2 ring-inset ring-emerald-600"
                        : ""
                    }`}
                  >
                    {stats.totalPaid.toLocaleString()}
                  </td>

                  {/* Col K: Current Balance (calculated) */}
                  <td
                    onClick={() => setSelectedCell({ rowIdx, colIdx: 10, customerId: customer.id })}
                    className={`border border-slate-300 px-2.5 py-2 text-center font-mono font-black ${
                      stats.balance > 0
                        ? "bg-rose-50/70 text-rose-700"
                        : stats.balance < 0
                          ? "bg-emerald-50/70 text-emerald-700"
                          : "bg-slate-50 text-slate-500"
                    } ${
                      selectedCell?.customerId === customer.id && selectedCell?.colIdx === 10
                        ? "ring-2 ring-inset ring-emerald-600"
                        : ""
                    }`}
                  >
                    <span>{Math.abs(stats.balance).toLocaleString()}</span>
                    <span className="text-[10px] font-sans font-black mx-1 opacity-75">
                      {stats.balance === 0 ? (isAr ? "متزن" : "0") : stats.balanceLabel}
                    </span>
                  </td>

                  {/* Col L: Actions */}
                  <td className="border border-slate-300 px-1.5 py-1 text-center">
                    <div className="inline-flex items-center justify-center gap-1">
                      <button
                        type="button"
                        onClick={() => onOpenStatement(customer)}
                        title={isAr ? "كشف حساب العميل" : "Customer Statement"}
                        className="min-w-[34px] min-h-[34px] sm:min-w-0 sm:min-h-0 p-2 sm:p-1.5 rounded bg-indigo-50 hover:bg-indigo-100 text-indigo-700 transition-colors flex items-center justify-center"
                      >
                        <FileText size={13} />
                      </button>
                      <button
                        type="button"
                        onClick={() => onOpenPayment(customer)}
                        title={isAr ? "تحصيل دفعة نقدية" : "Collect Payment"}
                        className="min-w-[34px] min-h-[34px] sm:min-w-0 sm:min-h-0 p-2 sm:p-1.5 rounded bg-emerald-50 hover:bg-emerald-100 text-emerald-700 transition-colors flex items-center justify-center"
                      >
                        <DollarSign size={13} />
                      </button>
                      <button
                        type="button"
                        onClick={() => onOpenFullEdit(customer)}
                        title={isAr ? "تعديل كامل" : "Full Edit"}
                        className="min-w-[34px] min-h-[34px] sm:min-w-0 sm:min-h-0 p-2 sm:p-1.5 rounded bg-slate-100 hover:bg-slate-200 text-slate-700 transition-colors flex items-center justify-center"
                      >
                        <Edit2 size={13} />
                      </button>
                      <button
                        type="button"
                        onClick={() => onRequestDelete(customer)}
                        title={isAr ? "حذف العميل" : "Delete Customer"}
                        className="min-w-[34px] min-h-[34px] sm:min-w-0 sm:min-h-0 p-2 sm:p-1.5 rounded bg-rose-50 hover:bg-rose-100 text-rose-600 transition-colors flex items-center justify-center"
                      >
                        <Trash2 size={13} />
                      </button>
                    </div>
                  </td>
                </tr>
              );
            })}

            {paginatedRows.length === 0 && (
              <tr>
                <td colSpan={COLUMNS.length + 1} className="border border-slate-300 py-10 text-center text-slate-400 font-bold">
                  {isAr
                    ? "لا توجد بيانات عملاء في هذه الورقة — يمكنك إضافة صف جديد مباشرة بالأسفل"
                    : "No customers in this sheet — add a new row directly below"}
                </td>
              </tr>
            )}

            {/* QUICK INLINE ADD ROW (Excel bottom entry row) */}
            <tr className="bg-amber-50/40">
              <td className="border border-slate-300 py-1.5 px-2 text-center font-black text-emerald-700 bg-emerald-50 sticky right-0 rtl:right-0 ltr:left-0 z-10">
                +
              </td>
              <td className="border border-slate-300 p-0">
                <input
                  ref={quickNameInputRef}
                  value={quickRow.name}
                  onChange={(e) => setQuickRow((p) => ({ ...p, name: e.target.value }))}
                  onKeyDown={(e) => e.key === "Enter" && handleSaveQuickRow()}
                  placeholder={isAr ? "+ اسم العميل الجديد..." : "+ New customer name..."}
                  className="w-full px-2.5 py-2 bg-transparent text-xs font-bold text-slate-800 outline-none focus:bg-white focus:ring-2 focus:ring-inset focus:ring-emerald-600"
                />
              </td>
              <td className="border border-slate-300 p-0">
                <input
                  dir="ltr"
                  value={quickRow.phone}
                  onChange={(e) => setQuickRow((p) => ({ ...p, phone: e.target.value }))}
                  onKeyDown={(e) => e.key === "Enter" && handleSaveQuickRow()}
                  placeholder="01xxxxxxxxx"
                  className="w-full px-2 py-2 bg-transparent text-xs font-mono font-bold text-center text-slate-700 outline-none focus:bg-white focus:ring-2 focus:ring-inset focus:ring-emerald-600"
                />
              </td>
              <td className="border border-slate-300 p-0">
                <input
                  value={quickRow.country}
                  onChange={(e) => setQuickRow((p) => ({ ...p, country: e.target.value }))}
                  onKeyDown={(e) => e.key === "Enter" && handleSaveQuickRow()}
                  placeholder={isAr ? "البلد" : "Country"}
                  className="w-full px-2 py-2 bg-transparent text-xs font-bold text-center text-slate-700 outline-none focus:bg-white focus:ring-2 focus:ring-inset focus:ring-emerald-600"
                />
              </td>
              <td className="border border-slate-300 p-0">
                <input
                  value={quickRow.province}
                  onChange={(e) => setQuickRow((p) => ({ ...p, province: e.target.value }))}
                  onKeyDown={(e) => e.key === "Enter" && handleSaveQuickRow()}
                  placeholder={isAr ? "المحافظة" : "Province"}
                  className="w-full px-2 py-2 bg-transparent text-xs font-bold text-center text-slate-700 outline-none focus:bg-white focus:ring-2 focus:ring-inset focus:ring-emerald-600"
                />
              </td>
              <td className="border border-slate-300 p-0">
                <input
                  value={quickRow.city}
                  onChange={(e) => setQuickRow((p) => ({ ...p, city: e.target.value }))}
                  onKeyDown={(e) => e.key === "Enter" && handleSaveQuickRow()}
                  placeholder={isAr ? "المدينة" : "City"}
                  className="w-full px-2 py-2 bg-transparent text-xs font-bold text-center text-slate-700 outline-none focus:bg-white focus:ring-2 focus:ring-inset focus:ring-emerald-600"
                />
              </td>
              <td className="border border-slate-300 p-0">
                <input
                  value={quickRow.street}
                  onChange={(e) => setQuickRow((p) => ({ ...p, street: e.target.value }))}
                  onKeyDown={(e) => e.key === "Enter" && handleSaveQuickRow()}
                  placeholder={isAr ? "العنوان..." : "Address..."}
                  className="w-full px-2 py-2 bg-transparent text-xs font-bold text-slate-700 outline-none focus:bg-white focus:ring-2 focus:ring-inset focus:ring-emerald-600"
                />
              </td>
              <td className="border border-slate-300 p-0">
                <input
                  type="number"
                  value={quickRow.openingBalance}
                  onChange={(e) => setQuickRow((p) => ({ ...p, openingBalance: e.target.value }))}
                  onKeyDown={(e) => e.key === "Enter" && handleSaveQuickRow()}
                  className="w-full px-2 py-2 bg-transparent text-xs font-mono font-bold text-center text-slate-700 outline-none focus:bg-white focus:ring-2 focus:ring-inset focus:ring-emerald-600"
                />
              </td>
              <td className="border border-slate-300 p-0">
                <select
                  value={quickRow.balanceType}
                  onChange={(e) =>
                    setQuickRow((p) => ({ ...p, balanceType: e.target.value as "debit" | "credit" }))
                  }
                  className="w-full px-1.5 py-2 bg-transparent text-xs font-bold text-center text-slate-700 outline-none focus:bg-white"
                >
                  <option value="debit">{isAr ? "مدين" : "Debit"}</option>
                  <option value="credit">{isAr ? "دائن" : "Credit"}</option>
                </select>
              </td>
              <td colSpan={3} className="border border-slate-300 px-2 py-1 text-center text-[10px] font-bold text-slate-400">
                {isAr ? "اضغط Enter أو حفظ لإضافة الصف فوراً" : "Press Enter or Save to add immediately"}
              </td>
              <td className="border border-slate-300 px-2 py-1 text-center">
                <button
                  type="button"
                  disabled={savingQuickRow || !quickRow.name.trim()}
                  onClick={handleSaveQuickRow}
                  className="w-full py-1.5 px-2.5 rounded bg-[#107c41] hover:bg-emerald-800 text-white text-[11px] font-black flex items-center justify-center gap-1 disabled:opacity-40 transition-all"
                >
                  <Check size={13} />
                  {isAr ? "حفظ الصف" : "Add Row"}
                </button>
              </td>
            </tr>
          </tbody>

          {/* SUMMARY TOTALS ROW */}
          <tfoot className="sticky bottom-0 z-20">
            <tr className="bg-slate-100 font-black text-slate-800 border-t-2 border-slate-400">
              <td className="border border-slate-300 py-2 px-2 text-center bg-slate-200 sticky right-0 rtl:right-0 ltr:left-0 z-30 font-mono">
                Σ
              </td>
              <td colSpan={6} className="border border-slate-300 py-2 px-3 text-start text-xs font-black text-slate-700">
                {isAr
                  ? `إجمالي الورقة (${filteredAndSorted.length} عميل)`
                  : `Sheet Totals (${filteredAndSorted.length} customers)`}
              </td>
              <td className="border border-slate-300 py-2 px-2 text-center font-mono text-slate-800">
                {sheetTotals.opening.toLocaleString()}
              </td>
              <td className="border border-slate-300 py-2 px-2 text-center text-[10px] text-slate-400">—</td>
              <td className="border border-slate-300 py-2 px-2 text-center font-mono text-indigo-700">
                {sheetTotals.sales.toLocaleString()}
              </td>
              <td className="border border-slate-300 py-2 px-2 text-center font-mono text-emerald-700">
                {sheetTotals.paid.toLocaleString()}
              </td>
              <td
                className={`border border-slate-300 py-2 px-2 text-center font-mono ${
                  sheetTotals.balance > 0 ? "text-rose-700" : "text-emerald-700"
                }`}
              >
                {sheetTotals.balance.toLocaleString()} {currency}
              </td>
              <td className="border border-slate-300 py-2 px-2 text-center text-[10px] text-slate-400">
                {currency}
              </td>
            </tr>
          </tfoot>
        </table>
      </div>

      {/* EXCEL BOTTOM WORKBOOK SHEET TABS + PAGINATION */}
      <div className="bg-[#e6e6e6] border-t border-slate-300 px-2 pt-1.5 flex flex-wrap items-end justify-between gap-2">
        {/* Excel Sheet Tabs */}
        <div className="flex items-end gap-1 overflow-x-auto">
          {sheetTabs.map((tab) => {
            const isActive = activeSheet === tab.id;
            return (
              <button
                key={tab.id}
                type="button"
                onClick={() => {
                  setActiveSheet(tab.id);
                  setCurrentPage(1);
                  setSelectedCell(null);
                  setEditingCell(null);
                }}
                className={`px-3.5 py-2 text-xs font-black rounded-t-lg border-x border-t transition-all flex items-center gap-2 whitespace-nowrap ${
                  isActive
                    ? "bg-white text-[#107c41] border-slate-300 border-b-0 -mb-[1px] shadow-sm relative z-10"
                    : "bg-slate-200/80 text-slate-600 border-slate-300/70 hover:bg-slate-100"
                }`}
              >
                <span className={`w-2 h-2 rounded-full ${tab.dotClass}`} />
                <span>{isAr ? tab.labelAr : tab.labelEn}</span>
                <span
                  className={`px-1.5 py-0.5 rounded-full text-[10px] font-mono ${
                    isActive ? "bg-emerald-100 text-emerald-800" : "bg-slate-300/70 text-slate-600"
                  }`}
                >
                  {tab.count}
                </span>
              </button>
            );
          })}
        </div>

        {/* Excel Page Navigation ("صفحات إكسل") */}
        <div className="flex items-center gap-1.5 pb-1.5 px-1">
          <span className="text-[11px] font-bold text-slate-600">
            {isAr
              ? `صفحة ${safePage} من ${totalPages}`
              : `Page ${safePage} of ${totalPages}`}
          </span>
          <button
            type="button"
            disabled={safePage <= 1}
            onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
            className="p-2 sm:p-1.5 rounded bg-white border border-slate-300 text-slate-600 hover:bg-slate-50 disabled:opacity-40"
          >
            {isAr ? <ChevronRight size={14} /> : <ChevronLeft size={14} />}
          </button>
          <button
            type="button"
            disabled={safePage >= totalPages}
            onClick={() => setCurrentPage((p) => Math.min(totalPages, p + 1))}
            className="p-2 sm:p-1.5 rounded bg-white border border-slate-300 text-slate-600 hover:bg-slate-50 disabled:opacity-40"
          >
            {isAr ? <ChevronLeft size={14} /> : <ChevronRight size={14} />}
          </button>
        </div>
      </div>

      {/* EXCEL BOTTOM STATUS BAR */}
      <div className="bg-[#107c41] text-emerald-50 px-4 py-1.5 text-[11px] font-bold flex flex-wrap items-center justify-between gap-2">
        <div className="flex items-center gap-3">
          <span>
            {savingCell || savingQuickRow
              ? isAr ? "جاري الحفظ في قاعدة البيانات..." : "Saving to database..."
              : isAr ? "جاهز • اضغط مرتين على أي خلية للتعديل" : "Ready • Double-click any cell to edit"}
          </span>
        </div>
        <div className="flex flex-wrap items-center gap-4 font-mono">
          <span>
            {isAr ? "العدد:" : "COUNT:"} {filteredAndSorted.length}
          </span>
          <span>
            {isAr ? "المبيعات:" : "SALES:"} {sheetTotals.sales.toLocaleString()} {currency}
          </span>
          <span>
            {isAr ? "المحصل:" : "PAID:"} {sheetTotals.paid.toLocaleString()} {currency}
          </span>
          <span>
            {isAr ? "الصافي:" : "NET:"} {sheetTotals.balance.toLocaleString()} {currency}
          </span>
        </div>
      </div>
    </div>
  );
};
