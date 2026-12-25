import React, { useState, useEffect } from "react";
import { collection, doc, deleteDoc, onSnapshot, orderBy, query } from "firebase/firestore";
import {
  Clock,
  Play,
  Trash2,
  Printer,
  Send,
  Search,
  Package,
  User as UserIcon,
  FileText,
  Receipt,
  AlertTriangle,
  CheckCircle2,
  PlusCircle,
  FileSpreadsheet,
  LayoutGrid,
} from "lucide-react";
import { Card } from "@/components/ui/card";
import { db } from "../lib/firebase";
import {
  DocumentPreviewModal,
  type PreviewCompanyInfo,
  type PreviewInvoiceData,
  type PrintPaperFormat,
} from "./DocumentPreviewModal";
import { ErpExcelSheet, type ExcelColumn, type ExcelSheetTab } from "./ErpExcelSheet";

interface HeldInvoicesSectionProps {
  lang: "ar" | "en";
  currency?: string;
  logo?: string;
  logoTimestamp?: number;
  companyName?: string;
  onResume: (heldSale: any) => void;
  onNewSale?: () => void;
  onError?: (err: unknown, path: string) => void;
}

export const HeldInvoicesSection: React.FC<HeldInvoicesSectionProps> = ({
  lang,
  currency,
  logo,
  logoTimestamp,
  companyName,
  onResume,
  onNewSale,
  onError,
}) => {
  const isAr = lang === "ar";
  const curr = currency || "EGP";

  const [heldSales, setHeldSales] = useState<any[]>([]);
  const [companySettings, setCompanySettings] = useState<any>(null);
  const [searchTerm, setSearchTerm] = useState("");
  const [viewMode, setViewMode] = useState<"excel" | "cards">("excel");
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);
  const [deletingId, setDeletingId] = useState<string | null>(null);
  const [feedback, setFeedback] = useState<{ type: "success" | "error"; message: string } | null>(
    null
  );

  // Preview Modal state
  const [previewInvoice, setPreviewInvoice] = useState<PreviewInvoiceData | null>(null);
  const [previewFormat, setPreviewFormat] = useState<PrintPaperFormat>("80mm");
  const [previewShowSend, setPreviewShowSend] = useState(false);

  useEffect(() => {
    const q = query(collection(db, "held_sales"), orderBy("createdAt", "desc"));
    const unsub = onSnapshot(
      q,
      (snap) => {
        setHeldSales(snap.docs.map((d) => ({ id: d.id, ...d.data() })));
      },
      (err) => {
        console.error("Failed loading held_sales:", err);
        onError?.(err, "held_sales");
      }
    );

    const unsubCfg = onSnapshot(doc(db, "settings", "config"), (snap) => {
      if (snap.exists()) setCompanySettings(snap.data());
    });

    return () => {
      unsub();
      unsubCfg();
    };
  }, []);

  const matchesSearch = (sale: any, qRaw: string) => {
    const q = qRaw.trim().toLowerCase();
    if (!q) return true;
    const resNo = `res-${String(sale.id || "").slice(0, 6).toLowerCase()}`;
    return (
      resNo.includes(q) ||
      String(sale.customerName || "").toLowerCase().includes(q) ||
      String(sale.note || "").toLowerCase().includes(q) ||
      String(sale.customerPhone || "").toLowerCase().includes(q) ||
      (Array.isArray(sale.items) &&
        sale.items.some((it: any) => String(it.name || "").toLowerCase().includes(q)))
    );
  };

  const filtered = heldSales.filter((sale) => matchesSearch(sale, searchTerm));
  const totalReservedValue = filtered.reduce((sum, s) => sum + Number(s.total || 0), 0);

  const handleConfirmDelete = async (id: string) => {
    setDeletingId(id);
    setFeedback(null);
    try {
      await deleteDoc(doc(db, "held_sales", id));
      setConfirmDeleteId(null);
      setFeedback({
        type: "success",
        message: isAr ? "تم إلغاء وحذف الحجز بنجاح" : "Reservation removed successfully",
      });
    } catch (err: any) {
      setFeedback({
        type: "error",
        message: isAr
          ? `تعذر حذف الحجز: ${err?.message || ""}`
          : `Failed to delete: ${err?.message || ""}`,
      });
      onError?.(err, `held_sales/${id}`);
    } finally {
      setDeletingId(null);
    }
  };

  const openPreview = (sale: any, fmt: PrintPaperFormat, openSend = false) => {
    const items = Array.isArray(sale.items)
      ? sale.items.map((it: any) => ({
          name: it.name || it.productName || "---",
          quantity: Number(it.quantity || 1),
          price: Number(it.price || 0),
          total: Number(it.price || 0) * Number(it.quantity || 1),
        }))
      : [];
    const subtotal = Number(
      sale.subtotal ?? items.reduce((a: number, it: any) => a + it.price * it.quantity, 0)
    );
    const discount = Number(sale.discount || 0);
    const taxRate = Number(sale.taxRate || 0);
    const taxAmount = ((subtotal - discount) * taxRate) / 100;
    const total = Number(sale.total ?? subtotal - discount + taxAmount);
    const paidAmount = Number(sale.paidAmount || 0);
    const remainingAmount = Math.max(0, total - paidAmount);

    setPreviewInvoice({
      invoiceNo: `RES-${sale.id.slice(0, 6).toUpperCase()}`,
      date: sale.createdAt?.toDate
        ? sale.createdAt.toDate().toLocaleString()
        : new Date().toLocaleString(),
      customerName: sale.customerName || (isAr ? "عميل عابر" : "Walk-in Customer"),
      customerPhone: sale.customerPhone || "",
      items,
      subtotal,
      discount,
      taxRate,
      taxAmount,
      total,
      paidAmount,
      remainingAmount,
      paymentMethod: sale.paymentMethod || "cash",
      status: "held",
      note: sale.note || "",
      cashierName: sale.createdBy || "",
      isReservation: true,
    });
    setPreviewFormat(fmt);
    setPreviewShowSend(openSend);
  };

  const companyInfo: PreviewCompanyInfo = {
    name: companyName || companySettings?.companyName || "SAM ERP",
    logo: logo || companySettings?.logoPath || "",
    logoTimestamp,
    phone: companySettings?.phone,
    whatsapp: companySettings?.whatsapp,
    address: companySettings?.address,
    governorate: companySettings?.governorate,
    slogan: companySettings?.slogan,
  };

  const excelColumns: ExcelColumn<any>[] = [
    {
      id: "resNo",
      headerAr: "رقم الحجز",
      headerEn: "Res #",
      width: "min-w-[115px]",
      exportValue: (s) => `RES-${String(s.id || "").slice(0, 6).toUpperCase()}`,
      render: (s) => (
        <span className="font-mono text-[11px] font-black px-2 py-0.5 rounded bg-amber-100 text-amber-800">
          RES-{String(s.id || "").slice(0, 6).toUpperCase()}
        </span>
      ),
    },
    {
      id: "customer",
      headerAr: "اسم العميل",
      headerEn: "Customer",
      width: "min-w-[150px]",
      exportValue: (s) => s.customerName || (isAr ? "عميل عابر" : "Walk-in"),
      render: (s) => (
        <span className="font-black text-slate-900">
          {s.customerName || (isAr ? "عميل عابر" : "Walk-in")}
        </span>
      ),
    },
    {
      id: "phone",
      headerAr: "رقم الهاتف",
      headerEn: "Phone",
      width: "min-w-[120px]",
      exportValue: (s) => s.customerPhone || "",
      render: (s) => <span className="font-mono text-slate-600">{s.customerPhone || "---"}</span>,
    },
    {
      id: "date",
      headerAr: "التاريخ والوقت",
      headerEn: "Date & Time",
      width: "min-w-[135px]",
      sortValue: (s) => s.createdAt?.toDate?.()?.getTime?.() || 0,
      exportValue: (s) =>
        s.createdAt?.toDate ? s.createdAt.toDate().toLocaleString(isAr ? "ar-EG" : "en-US") : "---",
      render: (s) => (
        <span className="font-mono text-[11px] text-slate-500">
          {s.createdAt?.toDate
            ? s.createdAt.toDate().toLocaleString(isAr ? "ar-EG" : "en-US")
            : isAr
              ? "الآن"
              : "Now"}
        </span>
      ),
    },
    {
      id: "items",
      headerAr: "الأصناف المحجوزة",
      headerEn: "Items",
      width: "min-w-[210px]",
      exportValue: (s) =>
        Array.isArray(s.items)
          ? s.items.map((it: any) => `${it.name} (${it.quantity})`).join("، ")
          : "",
      render: (s) => {
        const items = Array.isArray(s.items) ? s.items : [];
        return (
          <div className="max-w-[230px]">
            <span className="font-bold text-slate-700 text-[11px] line-clamp-2">
              {items.map((it: any) => `${it.name} ×${it.quantity}`).join(" · ") || "---"}
            </span>
          </div>
        );
      },
    },
    {
      id: "total",
      headerAr: "الإجمالي",
      headerEn: "Total",
      align: "center",
      sortValue: (s) => Number(s.total || 0),
      exportValue: (s) => Number(s.total || 0),
      render: (s) => (
        <span className="font-mono font-black text-indigo-700">
          {Number(s.total || 0).toLocaleString()} {curr}
        </span>
      ),
      footerSummary: (rows) => (
        <span className="font-mono text-[#107c41]">
          {rows.reduce((sum, r) => sum + Number(r.total || 0), 0).toLocaleString()} {curr}
        </span>
      ),
    },
    {
      id: "paid",
      headerAr: "المدفوع / عربون",
      headerEn: "Deposit Paid",
      align: "center",
      sortValue: (s) => Number(s.paidAmount || 0),
      exportValue: (s) => Number(s.paidAmount || 0),
      render: (s) => (
        <span className="font-mono font-bold text-emerald-700">
          {Number(s.paidAmount || 0).toLocaleString()}
        </span>
      ),
      footerSummary: (rows) => (
        <span className="font-mono text-emerald-700">
          {rows.reduce((sum, r) => sum + Number(r.paidAmount || 0), 0).toLocaleString()} {curr}
        </span>
      ),
    },
    {
      id: "remaining",
      headerAr: "المتبقي",
      headerEn: "Remaining",
      align: "center",
      sortValue: (s) => Math.max(0, Number(s.total || 0) - Number(s.paidAmount || 0)),
      exportValue: (s) => Math.max(0, Number(s.total || 0) - Number(s.paidAmount || 0)),
      render: (s) => {
        const rem = Math.max(0, Number(s.total || 0) - Number(s.paidAmount || 0));
        return (
          <span className={`font-mono font-black ${rem > 0 ? "text-rose-600" : "text-slate-400"}`}>
            {rem.toLocaleString()}
          </span>
        );
      },
      footerSummary: (rows) => (
        <span className="font-mono text-rose-600">
          {rows
            .reduce((sum, r) => sum + Math.max(0, Number(r.total || 0) - Number(r.paidAmount || 0)), 0)
            .toLocaleString()}{" "}
          {curr}
        </span>
      ),
    },
    {
      id: "note",
      headerAr: "ملاحظات",
      headerEn: "Notes",
      width: "min-w-[150px]",
      exportValue: (s) => s.note || "",
      render: (s) => <span className="text-slate-600 text-[11px]">{s.note || "---"}</span>,
    },
  ];

  const excelSheets: ExcelSheetTab<any>[] = [
    { id: "all", labelAr: "جميع الحجوزات", labelEn: "All Reserved", filter: () => true },
    {
      id: "with_deposit",
      labelAr: "بدفعة مقدمة (عربون)",
      labelEn: "With Deposit",
      filter: (s) => Number(s.paidAmount || 0) > 0,
    },
    {
      id: "no_deposit",
      labelAr: "بدون دفعة مقدمة",
      labelEn: "No Deposit",
      filter: (s) => Number(s.paidAmount || 0) <= 0,
    },
  ];

  return (
    <div className="space-y-5">
      {/* Header Banner */}
      <Card className="p-4 sm:p-5 rounded-3xl border border-amber-100 bg-gradient-to-br from-white to-amber-50/40 shadow-sm">
        <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
          <div className="flex items-center gap-3.5">
            <div className="w-12 h-12 rounded-2xl bg-amber-500 text-white flex items-center justify-center shadow-md shrink-0">
              <Clock size={24} />
            </div>
            <div>
              <h2 className="text-xl sm:text-2xl font-black text-slate-900">
                {isAr ? "قسم حجوزات الفواتير (إكسل)" : "Reserved & Held Invoices"}
              </h2>
              <p className="text-xs sm:text-sm text-slate-500 font-medium mt-0.5">
                {isAr
                  ? "استعرض جميع الفواتير المحجوزة كصفحة إكسل، اطبعها أو صدّرها، واستكملها في نقطة البيع في أي وقت"
                  : "Manage reserved invoices in Excel view, print or export, and resume checkout anytime"}
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2.5">
            <div className="px-3.5 py-2 rounded-xl bg-white border border-amber-200 text-center">
              <p className="text-[10px] font-black text-slate-400">
                {isAr ? "عدد الحجوزات" : "Reserved"}
              </p>
              <p className="text-base font-black text-amber-600 font-mono">{filtered.length}</p>
            </div>
            <div className="px-3.5 py-2 rounded-xl bg-white border border-slate-200 text-center">
              <p className="text-[10px] font-black text-slate-400">
                {isAr ? "إجمالي القيمة" : "Total Value"}
              </p>
              <p className="text-base font-black text-slate-900 font-mono">
                {totalReservedValue.toLocaleString()} {curr}
              </p>
            </div>

            {/* View Toggle */}
            <div className="flex items-center bg-slate-100 p-1 rounded-xl border border-slate-200">
              <button
                type="button"
                onClick={() => setViewMode("excel")}
                className={`min-h-[36px] px-3 py-1.5 rounded-lg text-xs font-black flex items-center gap-1.5 transition-colors ${
                  viewMode === "excel"
                    ? "bg-[#107c41] text-white shadow-xs"
                    : "text-slate-600 hover:text-slate-900"
                }`}
              >
                <FileSpreadsheet size={14} />
                {isAr ? "إكسل" : "Excel"}
              </button>
              <button
                type="button"
                onClick={() => setViewMode("cards")}
                className={`min-h-[36px] px-3 py-1.5 rounded-lg text-xs font-black flex items-center gap-1.5 transition-colors ${
                  viewMode === "cards"
                    ? "bg-amber-500 text-white shadow-xs"
                    : "text-slate-600 hover:text-slate-900"
                }`}
              >
                <LayoutGrid size={14} />
                {isAr ? "بطاقات" : "Cards"}
              </button>
            </div>

            {onNewSale && (
              <button
                type="button"
                onClick={onNewSale}
                className="min-h-[40px] px-4 py-2 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-black flex items-center gap-1.5 shadow-sm transition-all active:scale-95"
              >
                <PlusCircle size={15} />
                {isAr ? "فاتورة جديدة" : "New Invoice"}
              </button>
            )}
          </div>
        </div>
      </Card>

      {/* Feedback Banner */}
      {feedback && (
        <div
          className={`p-3.5 rounded-2xl text-xs font-bold flex items-center gap-2 ${
            feedback.type === "success"
              ? "bg-emerald-50 text-emerald-700 border border-emerald-200"
              : "bg-rose-50 text-rose-700 border border-rose-200"
          }`}
        >
          {feedback.type === "success" ? <CheckCircle2 size={16} /> : <AlertTriangle size={16} />}
          <span>{feedback.message}</span>
        </div>
      )}

      {/* EXCEL WORKBOOK VIEW */}
      {viewMode === "excel" ? (
        <ErpExcelSheet
          lang={lang}
          titleAr="سجل حجوزات الفواتير (إكسل)"
          titleEn="Reserved Invoices Workbook (Excel)"
          subtitleAr="ابحث برقم الحجز، اسم العميل، الهاتف، الصنف أو الملاحظة · صدّر إلى إكسل أو استكمل الفاتورة فوراً"
          subtitleEn="Search by reservation #, customer, phone, item, or note"
          fileNamePrefix="held_invoices"
          rows={heldSales}
          columns={excelColumns}
          sheets={excelSheets}
          searchValue={searchTerm}
          onSearchChange={setSearchTerm}
          searchMatcher={matchesSearch}
          searchPlaceholderAr="ابحث برقم الحجز، اسم العميل، الهاتف، اسم الصنف، أو الملاحظة..."
          searchPlaceholderEn="Search by reservation #, customer, phone, item, or note..."
          actionsWidth="min-w-[260px]"
          renderActions={(sale) => {
            const isConfirming = confirmDeleteId === sale.id;
            return (
              <div className="flex items-center justify-center gap-1">
                <button
                  type="button"
                  onClick={() => onResume(sale)}
                  className="px-2.5 py-1.5 rounded-lg bg-amber-500 hover:bg-amber-600 text-white text-[11px] font-black flex items-center gap-1"
                  title={isAr ? "استكمال الفاتورة في نقطة البيع" : "Resume in POS"}
                >
                  <Play size={11} fill="currentColor" />
                  {isAr ? "استكمال" : "Resume"}
                </button>
                <button
                  type="button"
                  onClick={() => openPreview(sale, "80mm", false)}
                  className="px-2 py-1.5 rounded-lg bg-emerald-50 hover:bg-emerald-100 text-emerald-700 text-[11px] font-black"
                  title="80mm"
                >
                  80mm
                </button>
                <button
                  type="button"
                  onClick={() => openPreview(sale, "a4", false)}
                  className="px-2 py-1.5 rounded-lg bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-[11px] font-black"
                  title="A4 / PDF"
                >
                  A4
                </button>
                <button
                  type="button"
                  onClick={() => openPreview(sale, "a4", true)}
                  className="p-1.5 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700"
                  title={isAr ? "إرسال للعميل" : "Send"}
                >
                  <Send size={13} />
                </button>
                {!isConfirming ? (
                  <button
                    type="button"
                    onClick={() => setConfirmDeleteId(sale.id)}
                    className="p-1.5 rounded-lg bg-rose-50 hover:bg-rose-100 text-rose-600"
                    title={isAr ? "حذف الحجز" : "Delete"}
                  >
                    <Trash2 size={13} />
                  </button>
                ) : (
                  <button
                    type="button"
                    disabled={deletingId === sale.id}
                    onClick={() => handleConfirmDelete(sale.id)}
                    className="px-2 py-1.5 rounded-lg bg-rose-600 hover:bg-rose-700 text-white text-[10px] font-black"
                  >
                    {isAr ? "تأكيد" : "Yes"}
                  </button>
                )}
              </div>
            );
          }}
          emptyTextAr="لا توجد فواتير محجوزة حالياً"
          emptyTextEn="No reserved invoices right now"
        />
      ) : (
        <>
          {/* Search for Cards View */}
          <div className="relative">
            <Search className="w-4 h-4 text-slate-400 absolute top-1/2 -translate-y-1/2 right-4 rtl:right-4 ltr:left-4" />
            <input
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              placeholder={
                isAr
                  ? "ابحث باسم العميل، رقم الهاتف، اسم الصنف، أو الملاحظة..."
                  : "Search by customer, phone, item name, or note..."
              }
              className="w-full px-11 py-3 rounded-2xl bg-white border border-slate-200 focus:border-amber-400 outline-none text-sm font-bold"
            />
          </div>

          {filtered.length > 0 ? (
            <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-5">
              {filtered.map((sale) => {
                const items = Array.isArray(sale.items) ? sale.items : [];
                const isConfirming = confirmDeleteId === sale.id;
                return (
                  <Card
                    key={sale.id}
                    className="p-5 rounded-3xl border border-slate-200 bg-white hover:border-amber-300 hover:shadow-xl transition-all flex flex-col justify-between gap-4"
                  >
                    <div className="space-y-3">
                      <div className="flex items-start justify-between gap-2">
                        <div className="flex items-center gap-2.5">
                          <div className="w-10 h-10 rounded-xl bg-amber-100 text-amber-700 flex items-center justify-center shrink-0">
                            <UserIcon size={18} />
                          </div>
                          <div>
                            <h3 className="font-black text-slate-900 text-base leading-tight">
                              {sale.customerName || (isAr ? "عميل عابر" : "Walk-in Customer")}
                            </h3>
                            <p className="text-[11px] font-bold text-slate-400 font-mono mt-0.5">
                              {sale.createdAt?.toDate
                                ? sale.createdAt.toDate().toLocaleString()
                                : isAr
                                  ? "الآن"
                                  : "Just now"}
                            </p>
                          </div>
                        </div>
                        <span className="px-2.5 py-1 rounded-lg bg-amber-100 text-amber-800 text-[10px] font-black">
                          RES-{sale.id.slice(0, 5).toUpperCase()}
                        </span>
                      </div>

                      {sale.note && (
                        <div className="p-2.5 rounded-xl bg-amber-50/70 border border-amber-100 text-xs font-semibold text-amber-900">
                          {sale.note}
                        </div>
                      )}

                      <div className="bg-slate-50 rounded-2xl p-3 space-y-1.5 max-h-40 overflow-y-auto border border-slate-100">
                        <div className="flex items-center justify-between text-[10px] font-black text-slate-400 uppercase pb-1 border-b border-slate-200">
                          <span className="flex items-center gap-1">
                            <Package size={12} />
                            {isAr ? `الأصناف (${items.length})` : `Items (${items.length})`}
                          </span>
                          <span>{isAr ? "القيمة" : "Total"}</span>
                        </div>
                        {items.map((it: any, idx: number) => (
                          <div key={idx} className="flex items-center justify-between text-xs">
                            <span className="font-bold text-slate-700 truncate max-w-[170px]">
                              {it.name} <span className="text-slate-400 font-mono">× {it.quantity}</span>
                            </span>
                            <span className="font-mono font-black text-slate-900">
                              {(Number(it.price || 0) * Number(it.quantity || 1)).toLocaleString()}
                            </span>
                          </div>
                        ))}
                      </div>

                      <div className="flex items-center justify-between pt-2 border-t border-slate-100">
                        <div>
                          <p className="text-[10px] font-black text-slate-400 uppercase">
                            {isAr ? "الإجمالي المحجوز" : "Reserved Total"}
                          </p>
                          <p className="text-xl font-black text-indigo-700 font-mono">
                            {Number(sale.total || 0).toLocaleString()} {curr}
                          </p>
                        </div>
                        {Number(sale.paidAmount || 0) > 0 && (
                          <div className="text-end">
                            <p className="text-[10px] font-black text-emerald-600 uppercase">
                              {isAr ? "عربون / مدفوع" : "Deposit Paid"}
                            </p>
                            <p className="text-sm font-black text-emerald-700 font-mono">
                              {Number(sale.paidAmount).toLocaleString()} {curr}
                            </p>
                          </div>
                        )}
                      </div>
                    </div>

                    <div className="space-y-2 pt-2 border-t border-slate-100">
                      <button
                        type="button"
                        onClick={() => onResume(sale)}
                        className="w-full py-3 rounded-2xl bg-amber-500 hover:bg-amber-600 text-white font-black text-xs shadow-md shadow-amber-100 flex items-center justify-center gap-2 transition-all active:scale-95"
                      >
                        <Play size={15} fill="currentColor" />
                        {isAr ? "استكمال الفاتورة في نقطة البيع" : "Resume & Complete in POS"}
                      </button>

                      <div className="grid grid-cols-2 sm:grid-cols-4 gap-2">
                        <button
                          type="button"
                          onClick={() => openPreview(sale, "80mm", false)}
                          className="min-h-[40px] py-2 rounded-xl bg-emerald-50 hover:bg-emerald-100 text-emerald-700 text-xs font-black flex items-center justify-center gap-1.5"
                        >
                          <Receipt size={14} />
                          80mm
                        </button>
                        <button
                          type="button"
                          onClick={() => openPreview(sale, "a4", false)}
                          className="min-h-[40px] py-2 rounded-xl bg-indigo-50 hover:bg-indigo-100 text-indigo-700 text-xs font-black flex items-center justify-center gap-1.5"
                        >
                          <FileText size={14} />
                          A4 / PDF
                        </button>
                        <button
                          type="button"
                          onClick={() => openPreview(sale, "a4", true)}
                          className="min-h-[40px] py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-black flex items-center justify-center gap-1.5"
                        >
                          <Send size={14} />
                          <span className="sm:hidden">{isAr ? "إرسال" : "Send"}</span>
                        </button>
                        {!isConfirming ? (
                          <button
                            type="button"
                            onClick={() => setConfirmDeleteId(sale.id)}
                            className="min-h-[40px] py-2 rounded-xl bg-rose-50 hover:bg-rose-100 text-rose-600 text-xs font-black flex items-center justify-center gap-1.5"
                          >
                            <Trash2 size={14} />
                          </button>
                        ) : (
                          <button
                            type="button"
                            onClick={() => handleConfirmDelete(sale.id)}
                            disabled={deletingId === sale.id}
                            className="py-2 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-[10px] font-black flex items-center justify-center"
                          >
                            {isAr ? "تأكيد" : "Yes"}
                          </button>
                        )}
                      </div>
                    </div>
                  </Card>
                );
              })}
            </div>
          ) : (
            <div className="text-center py-20 bg-white rounded-3xl border-2 border-dashed border-slate-200">
              <Clock className="mx-auto text-slate-200 mb-4" size={64} />
              <p className="text-slate-500 font-black text-base">
                {isAr ? "لا توجد فواتير محجوزة حالياً" : "No reserved invoices right now"}
              </p>
              {onNewSale && (
                <button
                  type="button"
                  onClick={onNewSale}
                  className="mt-5 px-6 py-3 rounded-2xl bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-black inline-flex items-center gap-2 shadow-lg"
                >
                  <Printer size={15} />
                  {isAr ? "الانتقال إلى نقطة البيع" : "Go to Point of Sale"}
                </button>
              )}
            </div>
          )}
        </>
      )}

      <DocumentPreviewModal
        isOpen={Boolean(previewInvoice)}
        onClose={() => setPreviewInvoice(null)}
        lang={lang}
        currency={curr}
        company={companyInfo}
        mode="invoice"
        invoice={previewInvoice}
        initialFormat={previewFormat}
        initialShowSend={previewShowSend}
      />
    </div>
  );
};
