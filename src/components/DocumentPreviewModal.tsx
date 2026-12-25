import React, { useState, useRef, useEffect } from "react";
import html2canvas from "html2canvas";
import { jsPDF } from "jspdf";
import {
  Printer,
  FileDown,
  Send,
  X,
  Check,
  Copy,
  MessageSquare,
  Mail,
  Share2,
  FileText,
  Receipt,
  CheckCircle2,
  AlertTriangle,
  Building2,
} from "lucide-react";
import { getLogoSrc } from "./CompanyLogoModal";

export type PrintPaperFormat = "80mm" | "a4";

export interface PreviewCompanyInfo {
  name: string;
  logo?: string;
  logoTimestamp?: number;
  phone?: string;
  whatsapp?: string;
  address?: string;
  governorate?: string;
  slogan?: string;
}

export interface PreviewInvoiceItem {
  name: string;
  quantity: number;
  price: number;
  total?: number;
}

export interface PreviewInvoiceData {
  invoiceNo: string;
  date: string;
  customerName: string;
  customerPhone?: string;
  customerEmail?: string;
  items: PreviewInvoiceItem[];
  subtotal: number;
  discount: number;
  taxRate: number;
  taxAmount: number;
  total: number;
  paidAmount: number;
  remainingAmount: number;
  paymentMethod?: string;
  status?: string;
  note?: string;
  cashierName?: string;
  isReservation?: boolean;
}

export interface PreviewReportColumn {
  key: string;
  label: string;
  align?: "left" | "right" | "center";
  isBold?: boolean;
}

export interface PreviewReportSummaryItem {
  label: string;
  value: string;
  highlight?: "emerald" | "rose" | "indigo" | "amber" | "slate";
}

export interface PreviewReportData {
  title: string;
  subtitle?: string;
  periodLabel?: string;
  generatedAt: string;
  summaryCards: PreviewReportSummaryItem[];
  columns: PreviewReportColumn[];
  rows: Record<string, string | number>[];
  footerNote?: string;
}

interface DocumentPreviewModalProps {
  isOpen: boolean;
  onClose: () => void;
  lang: "ar" | "en";
  currency: string;
  company: PreviewCompanyInfo;
  mode: "invoice" | "report";
  invoice?: PreviewInvoiceData | null;
  report?: PreviewReportData | null;
  initialFormat?: PrintPaperFormat;
  initialShowSend?: boolean;
  sendButtonLabel?: string;
  recipientLabel?: string;
  recipientPhone?: string;
  recipientEmail?: string;
  recipientPlaceholderEmail?: string;
  shareHint?: string;
}

const PAYMENT_LABELS: Record<string, { ar: string; en: string }> = {
  cash: { ar: "نقدي", en: "Cash" },
  card: { ar: "بطاقة / فيزا", en: "Card / Visa" },
  bank: { ar: "تحويل بنكي", en: "Bank Transfer" },
  vodafone: { ar: "فودافون كاش", en: "Vodafone Cash" },
  instapay: { ar: "إنستا باي", en: "InstaPay" },
};

const STATUS_LABELS: Record<string, { ar: string; en: string }> = {
  paid: { ar: "مدفوعة", en: "Paid" },
  partial: { ar: "مدفوعة جزئياً", en: "Partial" },
  unpaid: { ar: "آجل / غير مدفوعة", en: "Unpaid" },
  returned: { ar: "مرتجعة", en: "Returned" },
  held: { ar: "فاتورة محجوزة", en: "Reserved / Held" },
  booked: { ar: "محجوزة", en: "Booked" },
};

function sanitizePhoneForWhatsApp(raw: string): string {
  const digits = raw.replace(/[^\d+]/g, "");
  if (!digits) return "";
  if (digits.startsWith("+")) return digits.slice(1);
  if (digits.startsWith("00")) return digits.slice(2);
  // Egyptian local number helper (01xxxxxxxxx -> 201xxxxxxxxx)
  if (digits.length === 11 && digits.startsWith("01")) return "2" + digits;
  return digits;
}

export const DocumentPreviewModal: React.FC<DocumentPreviewModalProps> = ({
  isOpen,
  onClose,
  lang,
  currency,
  company,
  mode,
  invoice,
  report,
  initialFormat,
  initialShowSend = false,
  sendButtonLabel,
  recipientLabel,
  recipientPhone,
  recipientEmail,
  recipientPlaceholderEmail,
  shareHint,
}) => {
  const isAr = lang === "ar";
  const [format, setFormat] = useState<PrintPaperFormat>(
    initialFormat || (mode === "invoice" ? "80mm" : "a4")
  );
  const [showSendPanel, setShowSendPanel] = useState(initialShowSend);
  const [customerPhone, setCustomerPhone] = useState("");
  const [customerEmail, setCustomerEmail] = useState("");
  const [downloadingPdf, setDownloadingPdf] = useState(false);
  const [printing, setPrinting] = useState(false);
  const [copied, setCopied] = useState(false);
  const [feedback, setFeedback] = useState<{ type: "success" | "error"; message: string } | null>(
    null
  );

  const previewContentRef = useRef<HTMLDivElement | null>(null);
  const printIframeRef = useRef<HTMLIFrameElement | null>(null);

  useEffect(() => {
    if (isOpen) {
      setFormat(initialFormat || (mode === "invoice" ? "80mm" : "a4"));
      setShowSendPanel(initialShowSend);
      setCustomerPhone(recipientPhone ?? invoice?.customerPhone ?? "");
      setCustomerEmail(recipientEmail ?? invoice?.customerEmail ?? "");
      setFeedback(null);
      setCopied(false);
    }
  }, [
    isOpen,
    initialFormat,
    initialShowSend,
    mode,
    recipientPhone,
    recipientEmail,
    invoice?.customerPhone,
    invoice?.customerEmail,
  ]);

  if (!isOpen) return null;
  if (mode === "invoice" && !invoice) return null;
  if (mode === "report" && !report) return null;

  const resolvedLogo = getLogoSrc(company.logo, company.logoTimestamp);
  const curr = currency || "EGP";

  const formatPayment = (m?: string) => {
    if (!m) return isAr ? "نقدي" : "Cash";
    return PAYMENT_LABELS[m]?.[lang] || m;
  };

  const formatStatus = (s?: string) => {
    if (!s) return isAr ? "مدفوعة" : "Paid";
    return STATUS_LABELS[s]?.[lang] || s;
  };

  const buildShareText = (): string => {
    if (mode === "invoice" && invoice) {
      const itemsText = invoice.items
        .map(
          (item, i) =>
            `${i + 1}. ${item.name} × ${item.quantity} = ${(
              item.total ?? item.price * item.quantity
            ).toLocaleString()} ${curr}`
        )
        .join("\n");

      if (isAr) {
        return [
          `🏢 ${company.name || "SAM ERP"}`,
          invoice.isReservation
            ? `📌 فاتورة محجوزة رقم: ${invoice.invoiceNo}`
            : `🧾 فاتورة مبيعات رقم: ${invoice.invoiceNo}`,
          `📅 التاريخ: ${invoice.date}`,
          `👤 العميل: ${invoice.customerName}`,
          `-------------------------`,
          itemsText,
          `-------------------------`,
          `المجموع الفرعي: ${invoice.subtotal.toLocaleString()} ${curr}`,
          invoice.discount > 0 ? `الخصم: -${invoice.discount.toLocaleString()} ${curr}` : "",
          invoice.taxAmount > 0 ? `الضريبة (${invoice.taxRate}%): ${invoice.taxAmount.toLocaleString()} ${curr}` : "",
          `💰 الإجمالي النهائي: ${invoice.total.toLocaleString()} ${curr}`,
          `✅ المدفوع: ${invoice.paidAmount.toLocaleString()} ${curr}`,
          invoice.remainingAmount > 0 ? `⏳ المتبقي: ${invoice.remainingAmount.toLocaleString()} ${curr}` : "",
          `طريقة الدفع: ${formatPayment(invoice.paymentMethod)}`,
          invoice.note ? `ملاحظة: ${invoice.note}` : "",
          `شكراً لتعاملكم معنا!`,
        ]
          .filter(Boolean)
          .join("\n");
      }

      return [
        `🏢 ${company.name || "SAM ERP"}`,
        invoice.isReservation
          ? `📌 Reserved Invoice #: ${invoice.invoiceNo}`
          : `🧾 Sales Invoice #: ${invoice.invoiceNo}`,
        `📅 Date: ${invoice.date}`,
        `👤 Customer: ${invoice.customerName}`,
        `-------------------------`,
        itemsText,
        `-------------------------`,
        `Subtotal: ${invoice.subtotal.toLocaleString()} ${curr}`,
        invoice.discount > 0 ? `Discount: -${invoice.discount.toLocaleString()} ${curr}` : "",
        invoice.taxAmount > 0 ? `Tax (${invoice.taxRate}%): ${invoice.taxAmount.toLocaleString()} ${curr}` : "",
        `💰 Grand Total: ${invoice.total.toLocaleString()} ${curr}`,
        `✅ Paid: ${invoice.paidAmount.toLocaleString()} ${curr}`,
        invoice.remainingAmount > 0 ? `⏳ Remaining: ${invoice.remainingAmount.toLocaleString()} ${curr}` : "",
        `Payment: ${formatPayment(invoice.paymentMethod)}`,
        invoice.note ? `Note: ${invoice.note}` : "",
        `Thank you for your business!`,
      ]
        .filter(Boolean)
        .join("\n");
    }

    if (mode === "report" && report) {
      const summaryLines = report.summaryCards.map((c) => `• ${c.label}: ${c.value}`).join("\n");
      return [
        `📊 ${report.title} — ${company.name || "SAM ERP"}`,
        report.periodLabel ? `📅 ${report.periodLabel}` : "",
        `-------------------------`,
        summaryLines,
        `-------------------------`,
        `${isAr ? "تاريخ الإصدار" : "Generated"}: ${report.generatedAt}`,
      ]
        .filter(Boolean)
        .join("\n");
    }

    return "";
  };

  const generatePdfInstance = async (): Promise<{ pdf: jsPDF; fileName: string }> => {
    const el = previewContentRef.current;
    if (!el) throw new Error("Preview not ready");

    const canvas = await html2canvas(el, {
      scale: 2,
      useCORS: true,
      backgroundColor: "#ffffff",
      logging: false,
    });

    const imgData = canvas.toDataURL("image/png");
    const safeBaseName =
      mode === "invoice" && invoice
        ? `invoice_${invoice.invoiceNo.replace(/[^a-zA-Z0-9_-]/g, "_")}_${format}`
        : `report_${(report?.title || "report").replace(/\s+/g, "_")}_${format}`;

    if (format === "80mm") {
      const pdfWidthMm = 80;
      const pdfHeightMm = Math.max(60, (canvas.height * pdfWidthMm) / canvas.width);
      const pdf = new jsPDF({
        orientation: "portrait",
        unit: "mm",
        format: [pdfWidthMm, pdfHeightMm],
      });
      pdf.addImage(imgData, "PNG", 0, 0, pdfWidthMm, pdfHeightMm);
      return { pdf, fileName: `${safeBaseName}.pdf` };
    }

    // A4 with clean multi-page slicing
    const pdf = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });
    const pageWidth = pdf.internal.pageSize.getWidth();
    const pageHeight = pdf.internal.pageSize.getHeight();
    const margin = 8;
    const usableWidth = pageWidth - margin * 2;
    const usableHeight = pageHeight - margin * 2;
    const imgTotalHeight = (canvas.height * usableWidth) / canvas.width;

    if (imgTotalHeight <= usableHeight) {
      pdf.addImage(imgData, "PNG", margin, margin, usableWidth, imgTotalHeight);
    } else {
      // Slice canvas cleanly across A4 pages
      const pxPerMm = canvas.width / usableWidth;
      const pageSliceHeightPx = Math.floor(usableHeight * pxPerMm);
      let renderedPx = 0;
      let pageIndex = 0;

      while (renderedPx < canvas.height) {
        const sliceHeight = Math.min(pageSliceHeightPx, canvas.height - renderedPx);
        const sliceCanvas = document.createElement("canvas");
        sliceCanvas.width = canvas.width;
        sliceCanvas.height = sliceHeight;
        const ctx = sliceCanvas.getContext("2d");
        if (ctx) {
          ctx.fillStyle = "#ffffff";
          ctx.fillRect(0, 0, sliceCanvas.width, sliceCanvas.height);
          ctx.drawImage(
            canvas,
            0,
            renderedPx,
            canvas.width,
            sliceHeight,
            0,
            0,
            canvas.width,
            sliceHeight
          );
        }
        const sliceData = sliceCanvas.toDataURL("image/png");
        const sliceMm = sliceHeight / pxPerMm;
        if (pageIndex > 0) pdf.addPage();
        pdf.addImage(sliceData, "PNG", margin, margin, usableWidth, sliceMm);
        renderedPx += sliceHeight;
        pageIndex += 1;
      }
    }

    return { pdf, fileName: `${safeBaseName}.pdf` };
  };

  const handleDownloadPdf = async () => {
    setDownloadingPdf(true);
    setFeedback(null);
    try {
      const { pdf, fileName } = await generatePdfInstance();
      pdf.save(fileName);
      setFeedback({
        type: "success",
        message: isAr ? `تم تحميل ملف PDF بنجاح (${format.toUpperCase()})` : `PDF downloaded (${format.toUpperCase()})`,
      });
    } catch (err: any) {
      console.error("PDF generation error:", err);
      setFeedback({
        type: "error",
        message: isAr ? "تعذر إنشاء ملف PDF، حاول مرة أخرى." : "Failed to generate PDF.",
      });
    } finally {
      setDownloadingPdf(false);
    }
  };

  const handleSharePdfFile = async () => {
    setDownloadingPdf(true);
    setFeedback(null);
    try {
      const { pdf, fileName } = await generatePdfInstance();
      const blob = pdf.output("blob");
      const file = new File([blob], fileName, { type: "application/pdf" });
      const text = buildShareText();

      if (navigator.share && navigator.canShare && navigator.canShare({ files: [file] })) {
        await navigator.share({
          title: mode === "invoice" ? invoice?.invoiceNo : report?.title,
          text,
          files: [file],
        });
        setFeedback({
          type: "success",
          message: isAr ? "تمت مشاركة ملف PDF بنجاح" : "PDF shared successfully",
        });
      } else {
        // Fallback: download PDF & copy share summary to clipboard
        pdf.save(fileName);
        if (navigator.clipboard?.writeText) {
          await navigator.clipboard.writeText(text);
        }
        setFeedback({
          type: "success",
          message:
            shareHint ||
            (isAr
              ? "تم تحميل ملف PDF ونسخ النص — يمكنك إرفاقه وإرساله مباشرة"
              : "PDF downloaded & details copied — ready to attach and send"),
        });
      }
    } catch (err: any) {
      if (err?.name !== "AbortError") {
        setFeedback({
          type: "error",
          message: isAr ? "تعذرت المشاركة المباشرة، استخدم التحميل أو واتساب." : "Direct share unavailable, use Download or WhatsApp.",
        });
      }
    } finally {
      setDownloadingPdf(false);
    }
  };

  const handlePrintNow = () => {
    const el = previewContentRef.current;
    const iframe = printIframeRef.current;
    if (!el || !iframe) return;
    setPrinting(true);
    setFeedback(null);

    try {
      const doc = iframe.contentDocument || iframe.contentWindow?.document;
      if (!doc) throw new Error("Print frame unavailable");

      const pageRule =
        format === "80mm"
          ? `@page { size: 80mm auto; margin: 0; } body { width: 76mm; margin: 0 auto; padding: 2mm; }`
          : `@page { size: A4 portrait; margin: 10mm; } body { width: 100%; margin: 0; padding: 0; }`;

      const stylesHtml = Array.from(document.querySelectorAll('style, link[rel="stylesheet"]'))
        .map((node) => node.outerHTML)
        .join("\n");

      doc.open();
      doc.write(`<!doctype html>
<html dir="${isAr ? "rtl" : "ltr"}" lang="${lang}">
<head>
  <meta charset="UTF-8" />
  <title>${mode === "invoice" ? invoice?.invoiceNo : report?.title}</title>
  ${stylesHtml}
  <style>
    ${pageRule}
    body {
      background: #ffffff !important;
      color: #0f172a !important;
      -webkit-print-color-adjust: exact !important;
      print-color-adjust: exact !important;
      font-family: 'Cairo', system-ui, -apple-system, sans-serif;
    }
    .print-sheet-wrapper {
      box-shadow: none !important;
      border: none !important;
      width: 100% !important;
      max-width: 100% !important;
      margin: 0 !important;
    }
  </style>
</head>
<body>
  <div class="print-sheet-wrapper">${el.outerHTML}</div>
</body>
</html>`);
      doc.close();

      setTimeout(() => {
        try {
          iframe.contentWindow?.focus();
          iframe.contentWindow?.print();
        } finally {
          setPrinting(false);
        }
      }, 350);
    } catch (err) {
      console.error("Print error:", err);
      setPrinting(false);
      setFeedback({
        type: "error",
        message: isAr ? "تعذر فتح نافذة الطباعة، يمكنك تحميل PDF بدلاً من ذلك." : "Print failed. Try downloading PDF instead.",
      });
    }
  };

  const handleCopyText = async () => {
    try {
      await navigator.clipboard.writeText(buildShareText());
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    } catch {
      setFeedback({
        type: "error",
        message: isAr ? "تعذر النسخ إلى الحافظة" : "Could not copy to clipboard",
      });
    }
  };

  const shareText = buildShareText();
  const waPhone = sanitizePhoneForWhatsApp(customerPhone);
  const waHref = `https://wa.me/${waPhone}?text=${encodeURIComponent(shareText)}`;
  const mailSubject =
    mode === "invoice" && invoice
      ? `${isAr ? "فاتورة رقم" : "Invoice #"} ${invoice.invoiceNo} - ${company.name || "SAM ERP"}`
      : `${report?.title || "Report"} - ${company.name || "SAM ERP"}`;
  const mailHref = `mailto:${encodeURIComponent(customerEmail.trim())}?subject=${encodeURIComponent(
    mailSubject
  )}&body=${encodeURIComponent(shareText)}`;

  const renderInvoice80mm = (inv: PreviewInvoiceData) => (
    <div
      ref={previewContentRef}
      dir={isAr ? "rtl" : "ltr"}
      style={{ width: "302px" }}
      className="bg-white text-slate-900 p-4 mx-auto shadow-xl border border-slate-200 font-sans text-[11px] leading-snug text-center"
    >
      {/* Header */}
      <div className="text-center border-b border-dashed border-slate-400 pb-3 mb-3 flex flex-col items-center">
        {resolvedLogo ? (
          <img
            src={resolvedLogo}
            alt="Logo"
            className="h-12 w-auto mx-auto object-contain mb-1.5"
          />
        ) : (
          <div className="w-9 h-9 mx-auto mb-1.5 rounded-lg bg-slate-900 text-white flex items-center justify-center">
            <Building2 size={18} />
          </div>
        )}
        <h2 className="text-base font-black text-slate-950 text-center">{company.name || "SAM ERP"}</h2>
        {(company.governorate || company.address) && (
          <p className="text-[10px] text-slate-600 text-center">
            {[company.governorate, company.address].filter(Boolean).join(" - ")}
          </p>
        )}
        {company.phone && (
          <p className="text-[10px] text-slate-600 font-mono text-center" dir="ltr">
            {company.phone}
          </p>
        )}
        <div className="mt-2 inline-block px-3 py-0.5 rounded bg-slate-900 text-white text-[10px] font-black">
          {inv.isReservation
            ? isAr
              ? "فاتورة محجوزة (حجز)"
              : "RESERVED INVOICE"
            : isAr
              ? "فاتورة مبيعات"
              : "SALES RECEIPT"}
        </div>
      </div>

      {/* Centered Invoice & Customer Details */}
      <div className="space-y-1 border-b border-dashed border-slate-400 pb-2.5 mb-2.5 text-[10px] text-center">
        <div className="flex items-center justify-center gap-1.5">
          <span className="text-slate-500 font-bold">{isAr ? "رقم الفاتورة:" : "Invoice #:"}</span>
          <span className="font-mono font-black text-slate-950">{inv.invoiceNo}</span>
        </div>
        <div className="flex items-center justify-center gap-1.5">
          <span className="text-slate-500 font-bold">{isAr ? "التاريخ:" : "Date:"}</span>
          <span className="font-mono">{inv.date}</span>
        </div>
        <div className="flex items-center justify-center gap-1.5">
          <span className="text-slate-500 font-bold">{isAr ? "العميل:" : "Customer:"}</span>
          <span className="font-black text-slate-950">{inv.customerName}</span>
        </div>
        {inv.customerPhone && (
          <div className="flex items-center justify-center gap-1.5">
            <span className="text-slate-500 font-bold">{isAr ? "الهاتف:" : "Phone:"}</span>
            <span className="font-mono font-bold" dir="ltr">{inv.customerPhone}</span>
          </div>
        )}
        <div className="flex items-center justify-center gap-1.5">
          <span className="text-slate-500 font-bold">{isAr ? "الحالة:" : "Status:"}</span>
          <span className="font-bold">{formatStatus(inv.status)}</span>
        </div>
        {inv.cashierName && (
          <div className="flex items-center justify-center gap-1.5">
            <span className="text-slate-500 font-bold">{isAr ? "الموظف:" : "Cashier:"}</span>
            <span>{inv.cashierName}</span>
          </div>
        )}
      </div>

      {/* Centered Items Table */}
      <table className="w-full border-collapse mb-2.5 text-[10px] text-center">
        <thead>
          <tr className="border-b border-slate-900 font-black">
            <th className="py-1 text-center">{isAr ? "الصنف" : "Item"}</th>
            <th className="py-1 text-center">{isAr ? "الكمية" : "Qty"}</th>
            <th className="py-1 text-center">{isAr ? "السعر" : "Price"}</th>
            <th className="py-1 text-center">{isAr ? "الإجمالي" : "Total"}</th>
          </tr>
        </thead>
        <tbody className="divide-y divide-slate-200">
          {inv.items.map((item, idx) => (
            <tr key={idx}>
              <td className="py-1.5 font-bold text-center">{item.name}</td>
              <td className="py-1.5 text-center font-mono">{item.quantity}</td>
              <td className="py-1.5 text-center font-mono">{Number(item.price || 0).toFixed(2)}</td>
              <td className="py-1.5 text-center font-mono font-black">
                {Number(item.total ?? item.price * item.quantity).toFixed(2)}
              </td>
            </tr>
          ))}
        </tbody>
      </table>

      {/* Centered Totals Block */}
      <div className="border-t border-dashed border-slate-400 pt-2.5 space-y-1 text-[11px] text-center">
        <div className="flex items-center justify-center gap-2">
          <span>{isAr ? "المجموع الفرعي:" : "Subtotal:"}</span>
          <span className="font-mono font-bold">{inv.subtotal.toFixed(2)} {curr}</span>
        </div>
        {inv.discount > 0 && (
          <div className="flex items-center justify-center gap-2 text-rose-700">
            <span>{isAr ? "الخصم:" : "Discount:"}</span>
            <span className="font-mono font-bold">-{inv.discount.toFixed(2)} {curr}</span>
          </div>
        )}
        {inv.taxAmount > 0 && (
          <div className="flex items-center justify-center gap-2">
            <span>{isAr ? `الضريبة (${inv.taxRate}%):` : `Tax (${inv.taxRate}%):`}</span>
            <span className="font-mono font-bold">{inv.taxAmount.toFixed(2)} {curr}</span>
          </div>
        )}
        <div className="flex flex-col items-center justify-center text-sm font-black border-t border-b border-slate-900 py-1.5 my-1.5">
          <span className="text-[10px] text-slate-600">{isAr ? "الإجمالي النهائي" : "GRAND TOTAL"}</span>
          <span className="font-mono text-base">{inv.total.toFixed(2)} {curr}</span>
        </div>
        <div className="flex items-center justify-center gap-2 text-[10px] pt-0.5">
          <span>{isAr ? "المدفوع:" : "Paid:"}</span>
          <span className="font-mono font-bold">{inv.paidAmount.toFixed(2)} {curr}</span>
        </div>
        {inv.remainingAmount > 0 && (
          <div className="flex items-center justify-center gap-2 text-[10px] font-bold text-rose-700">
            <span>{isAr ? "المتبقي:" : "Remaining:"}</span>
            <span className="font-mono">{inv.remainingAmount.toFixed(2)} {curr}</span>
          </div>
        )}
        <div className="flex items-center justify-center gap-2 text-[10px] text-slate-600">
          <span>{isAr ? "طريقة الدفع:" : "Payment:"}</span>
          <span className="font-bold">{formatPayment(inv.paymentMethod)}</span>
        </div>
      </div>

      {inv.note && (
        <div className="mt-2.5 p-2 bg-slate-100 rounded text-[10px] text-slate-700 text-center">
          <span className="font-black">{isAr ? "ملاحظة: " : "Note: "}</span>
          {inv.note}
        </div>
      )}

      {/* Footer */}
      <div className="mt-3 pt-2.5 border-t border-dashed border-slate-400 text-center text-[10px] text-slate-500">
        <p className="font-black text-slate-800">
          {isAr ? "شكراً لتعاملكم معنا!" : "Thank you for your business!"}
        </p>
        {company.whatsapp && (
          <p className="mt-0.5 font-mono" dir="ltr">
            WhatsApp: {company.whatsapp}
          </p>
        )}
      </div>
    </div>
  );

  const renderInvoiceA4 = (inv: PreviewInvoiceData) => (
    <div
      ref={previewContentRef}
      dir={isAr ? "rtl" : "ltr"}
      style={{ width: "760px" }}
      className="bg-white text-slate-900 p-8 mx-auto shadow-xl border border-slate-200 font-sans"
    >
      {/* Top Banner */}
      <div className="flex items-start justify-between border-b-2 border-slate-900 pb-6 mb-6 gap-6">
        <div className="flex items-center gap-4">
          {resolvedLogo ? (
            <img src={resolvedLogo} alt="Logo" className="h-16 w-auto max-w-[140px] object-contain" />
          ) : (
            <div className="w-14 h-14 rounded-2xl bg-indigo-600 text-white flex items-center justify-center">
              <Building2 size={28} />
            </div>
          )}
          <div>
            <h1 className="text-2xl font-black text-slate-950">{company.name || "SAM ERP"}</h1>
            {company.slogan && <p className="text-xs text-slate-500 font-semibold">{company.slogan}</p>}
            {(company.governorate || company.address) && (
              <p className="text-xs text-slate-500 mt-0.5">
                {[company.governorate, company.address].filter(Boolean).join(" - ")}
              </p>
            )}
            <div className="flex gap-3 text-xs text-slate-500 mt-0.5 font-mono">
              {company.phone && <span>{company.phone}</span>}
              {company.whatsapp && <span>WA: {company.whatsapp}</span>}
            </div>
          </div>
        </div>

        <div className={isAr ? "text-left" : "text-right"}>
          <div className="inline-block px-3 py-1 rounded-lg bg-slate-900 text-white text-xs font-black uppercase tracking-wider mb-2">
            {inv.isReservation
              ? isAr
                ? "فاتورة محجوزة"
                : "RESERVED INVOICE"
              : isAr
                ? "فاتورة مبيعات"
                : "SALES INVOICE"}
          </div>
          <p className="text-lg font-mono font-black text-indigo-700">{inv.invoiceNo}</p>
          <p className="text-xs text-slate-500 font-semibold mt-0.5">{inv.date}</p>
        </div>
      </div>

      {/* Customer & Payment Metadata */}
      <div className="grid grid-cols-2 gap-4 mb-6">
        <div className="p-4 rounded-xl bg-slate-50 border border-slate-200">
          <p className="text-[10px] font-black uppercase tracking-wider text-slate-400 mb-1">
            {isAr ? "بيانات العميل" : "Bill To"}
          </p>
          <p className="text-base font-black text-slate-900">{inv.customerName}</p>
          {inv.customerPhone && (
            <p className="text-xs text-slate-600 font-mono mt-0.5">{inv.customerPhone}</p>
          )}
          {inv.customerEmail && (
            <p className="text-xs text-slate-500 mt-0.5">{inv.customerEmail}</p>
          )}
        </div>
        <div className="p-4 rounded-xl bg-slate-50 border border-slate-200 space-y-1.5 text-xs">
          <div className="flex justify-between">
            <span className="text-slate-500 font-bold">{isAr ? "حالة الفاتورة:" : "Status:"}</span>
            <span className="font-black text-slate-900">{formatStatus(inv.status)}</span>
          </div>
          <div className="flex justify-between">
            <span className="text-slate-500 font-bold">{isAr ? "طريقة الدفع:" : "Payment Method:"}</span>
            <span className="font-bold text-slate-800">{formatPayment(inv.paymentMethod)}</span>
          </div>
          {inv.cashierName && (
            <div className="flex justify-between">
              <span className="text-slate-500 font-bold">{isAr ? "الموظف المسؤول:" : "Prepared By:"}</span>
              <span className="font-bold text-slate-800">{inv.cashierName}</span>
            </div>
          )}
        </div>
      </div>

      {/* Items Table */}
      <table className="w-full border-collapse mb-6 text-sm">
        <thead>
          <tr className="bg-slate-900 text-white text-xs">
            <th className="p-3 text-center w-10">#</th>
            <th className="p-3 text-start">{isAr ? "الصنف / البيان" : "Item Description"}</th>
            <th className="p-3 text-center">{isAr ? "الكمية" : "Qty"}</th>
            <th className="p-3 text-center">{isAr ? "سعر الوحدة" : "Unit Price"}</th>
            <th className="p-3 text-end">{isAr ? "الإجمالي" : "Total"}</th>
          </tr>
        </thead>
        <tbody className="divide-y divide-slate-200 border-b border-slate-300">
          {inv.items.map((item, idx) => (
            <tr key={idx} className={idx % 2 === 1 ? "bg-slate-50/70" : ""}>
              <td className="p-3 text-center font-mono text-xs text-slate-400">{idx + 1}</td>
              <td className="p-3 font-bold text-slate-800">{item.name}</td>
              <td className="p-3 text-center font-mono font-bold">{item.quantity}</td>
              <td className="p-3 text-center font-mono">
                {Number(item.price || 0).toLocaleString(undefined, { minimumFractionDigits: 2 })} {curr}
              </td>
              <td className="p-3 text-end font-mono font-black text-slate-900">
                {Number(item.total ?? item.price * item.quantity).toLocaleString(undefined, {
                  minimumFractionDigits: 2,
                })}{" "}
                {curr}
              </td>
            </tr>
          ))}
        </tbody>
      </table>

      {/* Summary & Note */}
      <div className="flex items-start justify-between gap-6">
        <div className="flex-1">
          {inv.note && (
            <div className="p-4 rounded-xl bg-amber-50 border border-amber-200 text-xs text-amber-900">
              <p className="font-black mb-1">{isAr ? "ملاحظات:" : "Notes:"}</p>
              <p>{inv.note}</p>
            </div>
          )}
        </div>

        <div className="w-72 rounded-2xl bg-slate-50 border border-slate-200 p-4 space-y-2 text-sm">
          <div className="flex justify-between text-slate-600">
            <span>{isAr ? "المجموع الفرعي:" : "Subtotal:"}</span>
            <span className="font-mono font-bold">
              {inv.subtotal.toLocaleString(undefined, { minimumFractionDigits: 2 })} {curr}
            </span>
          </div>
          {inv.discount > 0 && (
            <div className="flex justify-between text-rose-600">
              <span>{isAr ? "الخصم:" : "Discount:"}</span>
              <span className="font-mono font-bold">
                -{inv.discount.toLocaleString(undefined, { minimumFractionDigits: 2 })} {curr}
              </span>
            </div>
          )}
          {inv.taxAmount > 0 && (
            <div className="flex justify-between text-slate-600">
              <span>{isAr ? `الضريبة (${inv.taxRate}%):` : `Tax (${inv.taxRate}%):`}</span>
              <span className="font-mono font-bold">
                {inv.taxAmount.toLocaleString(undefined, { minimumFractionDigits: 2 })} {curr}
              </span>
            </div>
          )}
          <div className="flex justify-between text-base font-black text-slate-950 border-t-2 border-slate-900 pt-2">
            <span>{isAr ? "الإجمالي النهائي:" : "Grand Total:"}</span>
            <span className="font-mono">
              {inv.total.toLocaleString(undefined, { minimumFractionDigits: 2 })} {curr}
            </span>
          </div>
          <div className="flex justify-between text-xs text-emerald-700 pt-1">
            <span>{isAr ? "المبلغ المدفوع:" : "Paid Amount:"}</span>
            <span className="font-mono font-black">
              {inv.paidAmount.toLocaleString(undefined, { minimumFractionDigits: 2 })} {curr}
            </span>
          </div>
          {inv.remainingAmount > 0 && (
            <div className="flex justify-between text-xs text-rose-600">
              <span>{isAr ? "المبلغ المتبقي:" : "Remaining:"}</span>
              <span className="font-mono font-black">
                {inv.remainingAmount.toLocaleString(undefined, { minimumFractionDigits: 2 })} {curr}
              </span>
            </div>
          )}
        </div>
      </div>

      {/* Footer */}
      <div className="mt-10 pt-4 border-t border-slate-200 flex items-center justify-between text-xs text-slate-400">
        <span>{isAr ? "شكراً لثقتكم وتعاملكم معنا" : "Thank you for your business"}</span>
        <span className="font-mono">{company.name || "SAM ERP"}</span>
      </div>
    </div>
  );

  const renderReport80mm = (rep: PreviewReportData) => (
    <div
      ref={previewContentRef}
      dir={isAr ? "rtl" : "ltr"}
      style={{ width: "302px" }}
      className="bg-white text-slate-900 p-4 mx-auto shadow-xl border border-slate-200 font-sans text-[11px] leading-snug"
    >
      <div className="text-center border-b border-dashed border-slate-400 pb-2.5 mb-2.5">
        {resolvedLogo && (
          <img src={resolvedLogo} alt="Logo" className="h-10 w-auto mx-auto object-contain mb-1" />
        )}
        <h2 className="text-sm font-black text-slate-950">{company.name || "SAM ERP"}</h2>
        <p className="text-xs font-black text-indigo-700 mt-1">{rep.title}</p>
        {rep.periodLabel && <p className="text-[10px] text-slate-500">{rep.periodLabel}</p>}
        <p className="text-[9px] text-slate-400 font-mono mt-0.5">{rep.generatedAt}</p>
      </div>

      {/* Summary block */}
      {rep.summaryCards.length > 0 && (
        <div className="border-b border-dashed border-slate-400 pb-2.5 mb-2.5 space-y-1">
          {rep.summaryCards.map((card, i) => (
            <div key={i} className="flex justify-between items-center text-[11px]">
              <span className="text-slate-600 font-bold">{card.label}:</span>
              <span className="font-mono font-black text-slate-950">{card.value}</span>
            </div>
          ))}
        </div>
      )}

      {/* Compact Rows */}
      {rep.rows.length > 0 && (
        <div className="space-y-1.5">
          {rep.rows.slice(0, 60).map((row, idx) => (
            <div key={idx} className="border-b border-slate-100 pb-1.5 text-[10px]">
              {rep.columns.slice(0, 4).map((col) => (
                <div key={col.key} className="flex justify-between gap-2">
                  <span className="text-slate-500">{col.label}:</span>
                  <span className={col.isBold ? "font-black text-slate-900" : "font-semibold"}>
                    {String(row[col.key] ?? "---")}
                  </span>
                </div>
              ))}
            </div>
          ))}
          {rep.rows.length > 60 && (
            <p className="text-center text-[9px] text-slate-400 pt-1">
              {isAr
                ? `... وعدد ${rep.rows.length - 60} سجل إضافي (استخدم A4 للتفاصيل الكاملة)`
                : `... and ${rep.rows.length - 60} more rows (use A4 for full table)`}
            </p>
          )}
        </div>
      )}

      <div className="mt-3 pt-2 border-t border-dashed border-slate-400 text-center text-[9px] text-slate-400">
        {rep.footerNote || `${isAr ? "نهاية التقرير" : "End of Report"} — ${company.name || "SAM ERP"}`}
      </div>
    </div>
  );

  const renderReportA4 = (rep: PreviewReportData) => (
    <div
      ref={previewContentRef}
      dir={isAr ? "rtl" : "ltr"}
      style={{ width: "760px" }}
      className="bg-white text-slate-900 p-8 mx-auto shadow-xl border border-slate-200 font-sans"
    >
      {/* Header */}
      <div className="flex items-start justify-between border-b-2 border-slate-900 pb-5 mb-6 gap-4">
        <div className="flex items-center gap-4">
          {resolvedLogo ? (
            <img src={resolvedLogo} alt="Logo" className="h-14 w-auto max-w-[120px] object-contain" />
          ) : (
            <div className="w-12 h-12 rounded-xl bg-indigo-600 text-white flex items-center justify-center">
              <Building2 size={24} />
            </div>
          )}
          <div>
            <h1 className="text-xl font-black text-slate-950">{company.name || "SAM ERP"}</h1>
            <p className="text-sm font-black text-indigo-700 mt-0.5">{rep.title}</p>
            {rep.subtitle && <p className="text-xs text-slate-500">{rep.subtitle}</p>}
          </div>
        </div>
        <div className={isAr ? "text-left" : "text-right"}>
          {rep.periodLabel && (
            <p className="text-xs font-black text-slate-700 bg-slate-100 px-3 py-1 rounded-lg">
              {rep.periodLabel}
            </p>
          )}
          <p className="text-[11px] text-slate-400 font-mono mt-1.5">{rep.generatedAt}</p>
        </div>
      </div>

      {/* Summary Cards */}
      {rep.summaryCards.length > 0 && (
        <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 mb-6">
          {rep.summaryCards.map((card, i) => (
            <div key={i} className="p-3.5 rounded-xl bg-slate-50 border border-slate-200">
              <p className="text-[10px] font-black text-slate-400 uppercase">{card.label}</p>
              <p className="text-base font-black text-slate-900 mt-1 font-mono">{card.value}</p>
            </div>
          ))}
        </div>
      )}

      {/* Table */}
      <table className="w-full border-collapse text-xs">
        <thead>
          <tr className="bg-slate-900 text-white">
            <th className="p-2.5 text-center w-8">#</th>
            {rep.columns.map((col) => (
              <th
                key={col.key}
                className={`p-2.5 ${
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
          </tr>
        </thead>
        <tbody className="divide-y divide-slate-200 border-b border-slate-300">
          {rep.rows.map((row, idx) => (
            <tr key={idx} className={idx % 2 === 1 ? "bg-slate-50/70" : ""}>
              <td className="p-2.5 text-center text-slate-400 font-mono">{idx + 1}</td>
              {rep.columns.map((col) => (
                <td
                  key={col.key}
                  className={`p-2.5 ${col.isBold ? "font-black text-slate-900" : "text-slate-700"} ${
                    col.align === "center"
                      ? "text-center"
                      : col.align === "right"
                        ? "text-end"
                        : "text-start"
                  }`}
                >
                  {String(row[col.key] ?? "---")}
                </td>
              ))}
            </tr>
          ))}
          {rep.rows.length === 0 && (
            <tr>
              <td colSpan={rep.columns.length + 1} className="p-8 text-center text-slate-400">
                {isAr ? "لا توجد بيانات في هذه الفترة" : "No records in this period"}
              </td>
            </tr>
          )}
        </tbody>
      </table>

      <div className="mt-8 pt-4 border-t border-slate-200 flex justify-between text-[11px] text-slate-400">
        <span>{rep.footerNote || (isAr ? "تم إنشاء التقرير آلياً من النظام" : "System generated report")}</span>
        <span className="font-mono">
          {isAr ? `إجمالي السجلات: ${rep.rows.length}` : `Total Rows: ${rep.rows.length}`}
        </span>
      </div>
    </div>
  );

  return (
    <div
      className="fixed inset-0 z-[120] bg-slate-950/75 backdrop-blur-sm flex items-center justify-center p-2 sm:p-4"
      dir={isAr ? "rtl" : "ltr"}
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div className="bg-slate-100 rounded-2xl sm:rounded-3xl shadow-2xl w-full max-w-5xl max-h-[94dvh] flex flex-col overflow-hidden border border-white/20">
        {/* Top Toolbar */}
        <div className="bg-slate-950 text-white px-3.5 sm:px-6 py-3 sm:py-4 flex flex-wrap items-center justify-between gap-3 shrink-0">
          <div className="flex items-center justify-between gap-3 w-full sm:w-auto min-w-0">
            <div className="flex items-center gap-3 min-w-0">
              <div className="w-9 h-9 sm:w-10 sm:h-10 rounded-xl bg-indigo-500/20 border border-indigo-400/30 flex items-center justify-center text-indigo-300 shrink-0">
                {mode === "invoice" ? <Receipt size={20} /> : <FileText size={20} />}
              </div>
              <div className="min-w-0">
                <h3 className="font-black text-sm sm:text-base leading-tight truncate">
                  {mode === "invoice"
                    ? isAr
                      ? `معاينة وطباعة الفاتورة — ${invoice?.invoiceNo}`
                      : `Invoice Preview & Print — ${invoice?.invoiceNo}`
                    : isAr
                      ? `معاينة وطباعة التقرير — ${report?.title}`
                      : `Report Preview & Print — ${report?.title}`}
                </h3>
                <p className="text-[11px] text-slate-400 font-medium line-clamp-1">
                  {isAr
                    ? `اختر مقاس الورق (80 مم أو A4) للطباعة أو التحميل PDF أو ${sendButtonLabel || "الإرسال للعميل"}`
                    : `Choose paper size (80mm or A4) to print, download PDF, or ${sendButtonLabel || "send to customer"}`}
                </p>
              </div>
            </div>
            <button
              type="button"
              onClick={onClose}
              className="sm:hidden min-w-[40px] min-h-[40px] p-2 rounded-xl text-slate-400 hover:text-white hover:bg-white/10 transition-colors flex items-center justify-center shrink-0"
              aria-label={isAr ? "إغلاق" : "Close"}
            >
              <X size={20} />
            </button>
          </div>

          <div className="flex flex-wrap items-center gap-2 w-full sm:w-auto justify-between sm:justify-end">
            {/* Paper size switcher */}
            <div className="flex bg-white/10 p-1 rounded-xl border border-white/10">
              <button
                type="button"
                onClick={() => setFormat("80mm")}
                className={`px-3 py-1.5 rounded-lg text-xs font-black transition-all flex items-center gap-1.5 ${
                  format === "80mm"
                    ? "bg-emerald-500 text-white shadow"
                    : "text-slate-300 hover:text-white"
                }`}
              >
                <Receipt size={14} />
                80mm
              </button>
              <button
                type="button"
                onClick={() => setFormat("a4")}
                className={`px-3 py-1.5 rounded-lg text-xs font-black transition-all flex items-center gap-1.5 ${
                  format === "a4"
                    ? "bg-indigo-500 text-white shadow"
                    : "text-slate-300 hover:text-white"
                }`}
              >
                <FileText size={14} />
                A4
              </button>
            </div>

            <button
              type="button"
              onClick={handlePrintNow}
              disabled={printing}
              className="px-3.5 py-2 rounded-xl bg-white text-slate-950 hover:bg-slate-100 text-xs font-black flex items-center gap-1.5 transition-all active:scale-95"
            >
              <Printer size={15} />
              {isAr ? "طباعة" : "Print"}
            </button>

            <button
              type="button"
              onClick={handleDownloadPdf}
              disabled={downloadingPdf}
              className="px-3.5 py-2 rounded-xl bg-rose-600 hover:bg-rose-500 text-white text-xs font-black flex items-center gap-1.5 transition-all active:scale-95 disabled:opacity-50"
            >
              <FileDown size={15} />
              {downloadingPdf ? (isAr ? "جاري التحميل..." : "Generating...") : "PDF"}
            </button>

            <button
              type="button"
              onClick={() => setShowSendPanel((v) => !v)}
              className={`px-3.5 py-2 rounded-xl text-xs font-black flex items-center gap-1.5 transition-all active:scale-95 ${
                showSendPanel
                  ? "bg-emerald-500 text-white"
                  : "bg-indigo-600 hover:bg-indigo-500 text-white"
              }`}
            >
              <Send size={15} />
              {sendButtonLabel || (isAr ? "إرسال للعميل" : "Send to Customer")}
            </button>

            <button
              type="button"
              onClick={onClose}
              className="hidden sm:flex p-2 rounded-xl text-slate-400 hover:text-white hover:bg-white/10 transition-colors"
              aria-label={isAr ? "إغلاق" : "Close"}
            >
              <X size={18} />
            </button>
          </div>
        </div>

        {/* Send Drawer */}
        {showSendPanel && (
          <div className="bg-white border-b border-slate-200 px-4 sm:px-6 py-4 space-y-3 shrink-0 animate-in slide-in-from-top-2 duration-200">
            <div className="grid sm:grid-cols-2 gap-3">
              <div className="space-y-1">
                <label className="text-[11px] font-black text-slate-500">
                  {isAr
                    ? `رقم هاتف / واتساب ${recipientLabel || "العميل"}`
                    : `${recipientLabel || "Customer"} Phone / WhatsApp`}
                </label>
                <input
                  type="tel"
                  dir="ltr"
                  value={customerPhone}
                  onChange={(e) => setCustomerPhone(e.target.value)}
                  placeholder="01xxxxxxxxx / +201xxxxxxxxx"
                  className="w-full px-3.5 py-2.5 rounded-xl bg-slate-50 border border-slate-200 focus:border-emerald-500 focus:bg-white outline-none text-xs font-bold"
                />
              </div>
              <div className="space-y-1">
                <label className="text-[11px] font-black text-slate-500">
                  {isAr
                    ? `البريد الإلكتروني ${recipientLabel ? `(${recipientLabel})` : "للعميل"} (اختياري)`
                    : `${recipientLabel || "Customer"} Email (optional)`}
                </label>
                <input
                  type="email"
                  dir="ltr"
                  value={customerEmail}
                  onChange={(e) => setCustomerEmail(e.target.value)}
                  placeholder={recipientPlaceholderEmail || "customer@example.com"}
                  className="w-full px-3.5 py-2.5 rounded-xl bg-slate-50 border border-slate-200 focus:border-indigo-500 focus:bg-white outline-none text-xs font-bold"
                />
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <a
                href={waHref}
                target="_blank"
                rel="noopener noreferrer"
                className="px-4 py-2.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-black flex items-center gap-2 transition-all shadow-sm"
              >
                <MessageSquare size={15} />
                {isAr ? "إرسال عبر واتساب" : "Send via WhatsApp"}
              </a>

              <a
                href={mailHref}
                className="px-4 py-2.5 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-black flex items-center gap-2 transition-all shadow-sm"
              >
                <Mail size={15} />
                {isAr ? "إرسال عبر البريد" : "Send via Email"}
              </a>

              <button
                type="button"
                onClick={handleSharePdfFile}
                disabled={downloadingPdf}
                className="px-4 py-2.5 rounded-xl bg-slate-900 hover:bg-slate-800 text-white text-xs font-black flex items-center gap-2 transition-all shadow-sm disabled:opacity-50"
              >
                <Share2 size={15} />
                {isAr ? "مشاركة / إرسال كملف PDF" : "Share / Send as PDF"}
              </button>

              <button
                type="button"
                onClick={handleCopyText}
                className="px-4 py-2.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-black flex items-center gap-2 transition-all"
              >
                {copied ? <Check size={15} className="text-emerald-600" /> : <Copy size={15} />}
                {copied ? (isAr ? "تم النسخ" : "Copied") : isAr ? "نسخ النص" : "Copy Text"}
              </button>
            </div>
          </div>
        )}

        {/* Feedback Banner */}
        {feedback && (
          <div
            className={`px-6 py-2.5 text-xs font-bold flex items-center gap-2 shrink-0 ${
              feedback.type === "success"
                ? "bg-emerald-50 text-emerald-700 border-b border-emerald-200"
                : "bg-rose-50 text-rose-700 border-b border-rose-200"
            }`}
          >
            {feedback.type === "success" ? <CheckCircle2 size={15} /> : <AlertTriangle size={15} />}
            <span>{feedback.message}</span>
          </div>
        )}

        {/* Scrollable Live Document Canvas */}
        <div className="flex-1 overflow-auto p-3 sm:p-6 md:p-8 bg-slate-200/70">
          <div className="min-w-fit">
            {mode === "invoice" && invoice
              ? format === "80mm"
                ? renderInvoice80mm(invoice)
                : renderInvoiceA4(invoice)
              : mode === "report" && report
                ? format === "80mm"
                  ? renderReport80mm(report)
                  : renderReportA4(report)
                : null}
          </div>
        </div>
      </div>

      {/* Hidden iframe used for clean direct printing inside embedded environments */}
      <iframe
        ref={printIframeRef}
        title="SAM ERP Document Print Frame"
        style={{ position: "fixed", width: 0, height: 0, border: 0, opacity: 0, pointerEvents: "none" }}
      />
    </div>
  );
};
