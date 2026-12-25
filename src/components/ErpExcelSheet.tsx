import React, { useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import {
  FileSpreadsheet,
  Search,
  Download,
  Upload,
  Printer,
  ArrowUpDown,
  ChevronLeft,
  ChevronRight,
  Check,
  X,
  CheckCircle2,
  AlertTriangle,
  RefreshCw,
} from "lucide-react";

export interface ExcelColumn<T> {
  id: string;
  headerAr: string;
  headerEn: string;
  width?: string;
  align?: "right" | "left" | "center";
  sortable?: boolean;
  sortValue?: (row: T) => string | number;
  exportValue: (row: T) => string | number;
  render: (row: T, rowIndex: number) => React.ReactNode;
  formulaText?: (row: T) => string;
  footerSummary?: (rows: T[]) => React.ReactNode;
  editable?: boolean;
  editType?: "text" | "number" | "date" | "select";
  editOptions?: Array<{ value: string; label: string }>;
  getEditValue?: (row: T) => string | number;
}

export interface ExcelSheetTab<T> {
  id: string;
  labelAr: string;
  labelEn: string;
  filter: (row: T) => boolean;
}

export interface ErpExcelSheetProps<T extends { id: string }> {
  lang: "ar" | "en";
  titleAr: string;
  titleEn: string;
  subtitleAr?: string;
  subtitleEn?: string;
  fileNamePrefix: string;
  rows: T[];
  columns: ExcelColumn<T>[];
  sheets: ExcelSheetTab<T>[];
  searchPlaceholderAr?: string;
  searchPlaceholderEn?: string;
  searchValue?: string;
  onSearchChange?: (val: string) => void;
  searchMatcher?: (row: T, q: string) => boolean;
  toolbarExtra?: React.ReactNode;
  filterPanel?: React.ReactNode;
  onCellSave?: (row: T, columnId: string, newValue: string) => Promise<void>;
  quickAddRow?: React.ReactNode;
  onImportRows?: (parsedRows: Record<string, any>[]) => Promise<number>;
  emptyTextAr?: string;
  emptyTextEn?: string;
  defaultPageSize?: number;
  renderActions?: (row: T) => React.ReactNode;
  actionsHeaderAr?: string;
  actionsHeaderEn?: string;
  actionsWidth?: string;
  statusSummaryText?: (rows: T[]) => string;
}

function getColumnLetter(index: number): string {
  let n = index;
  let result = "";
  while (n >= 0) {
    result = String.fromCharCode((n % 26) + 65) + result;
    n = Math.floor(n / 26) - 1;
  }
  return result;
}

export function ErpExcelSheet<T extends { id: string }>({
  lang,
  titleAr,
  titleEn,
  subtitleAr,
  subtitleEn,
  fileNamePrefix,
  rows,
  columns,
  sheets,
  searchPlaceholderAr,
  searchPlaceholderEn,
  searchValue,
  onSearchChange,
  searchMatcher,
  toolbarExtra,
  filterPanel,
  onCellSave,
  quickAddRow,
  onImportRows,
  emptyTextAr,
  emptyTextEn,
  defaultPageSize = 25,
  renderActions,
  actionsHeaderAr = "الإجراءات",
  actionsHeaderEn = "Actions",
  actionsWidth = "min-w-[165px]",
  statusSummaryText,
}: ErpExcelSheetProps<T>) {
  const isAr = lang === "ar";
  const [activeSheetId, setActiveSheetId] = useState<string>(sheets[0]?.id || "all");
  const [internalSearch, setInternalSearch] = useState("");
  const [sortColId, setSortColId] = useState<string | null>(null);
  const [sortDir, setSortDir] = useState<"asc" | "desc">("desc");
  const [pageSize, setPageSize] = useState<number>(defaultPageSize);
  const [page, setPage] = useState<number>(1);
  const [selectedCell, setSelectedCell] = useState<{
    ref: string;
    formula: string;
    rowId: string;
    colId: string;
  } | null>(null);

  const [editingCell, setEditingCell] = useState<{
    rowId: string;
    colId: string;
    value: string;
  } | null>(null);
  const [savingCell, setSavingCell] = useState(false);
  const [importing, setImporting] = useState(false);
  const [feedback, setFeedback] = useState<{ type: "success" | "error"; text: string } | null>(
    null
  );

  const fileInputRef = useRef<HTMLInputElement>(null);
  const printFrameRef = useRef<HTMLIFrameElement>(null);

  const effectiveSearch = searchValue !== undefined ? searchValue : internalSearch;
  const handleSearchUpdate = (val: string) => {
    if (onSearchChange) onSearchChange(val);
    else setInternalSearch(val);
    setPage(1);
  };

  const activeSheet = useMemo(
    () => sheets.find((s) => s.id === activeSheetId) || sheets[0],
    [sheets, activeSheetId]
  );

  // Sheet counts before search (or after external filters)
  const sheetCounts = useMemo(() => {
    const map: Record<string, number> = {};
    for (const sheet of sheets) {
      map[sheet.id] = rows.filter(sheet.filter).length;
    }
    return map;
  }, [rows, sheets]);

  // Rows filtered by active sheet + search
  const filteredRows = useMemo(() => {
    const base = activeSheet ? rows.filter(activeSheet.filter) : rows;
    const q = effectiveSearch.trim().toLowerCase();
    const searched = !q
      ? base
      : base.filter((row) => {
          if (searchMatcher) return searchMatcher(row, q);
          return columns.some((col) =>
            String(col.exportValue(row) ?? "")
              .toLowerCase()
              .includes(q)
          );
        });

    if (!sortColId) return searched;
    const sortCol = columns.find((c) => c.id === sortColId);
    if (!sortCol) return searched;

    return [...searched].sort((a, b) => {
      const va = sortCol.sortValue ? sortCol.sortValue(a) : sortCol.exportValue(a);
      const vb = sortCol.sortValue ? sortCol.sortValue(b) : sortCol.exportValue(b);
      if (typeof va === "number" && typeof vb === "number") {
        return sortDir === "asc" ? va - vb : vb - va;
      }
      const sa = String(va ?? "").toLowerCase();
      const sb = String(vb ?? "").toLowerCase();
      const cmp = sa.localeCompare(sb, isAr ? "ar" : "en", { numeric: true });
      return sortDir === "asc" ? cmp : -cmp;
    });
  }, [rows, activeSheet, effectiveSearch, searchMatcher, columns, sortColId, sortDir, isAr]);

  const totalPages =
    pageSize <= 0 ? 1 : Math.max(1, Math.ceil(filteredRows.length / pageSize));
  const safePage = Math.min(page, totalPages);

  const visibleRows = useMemo(() => {
    if (pageSize <= 0) return filteredRows;
    const start = (safePage - 1) * pageSize;
    return filteredRows.slice(start, start + pageSize);
  }, [filteredRows, pageSize, safePage]);

  const handleSort = (col: ExcelColumn<T>) => {
    if (col.sortable === false) return;
    if (sortColId === col.id) {
      setSortDir((prev) => (prev === "asc" ? "desc" : "asc"));
    } else {
      setSortColId(col.id);
      setSortDir("asc");
    }
  };

  const handleCellClick = (row: T, rowIndex: number, col: ExcelColumn<T>, colIndex: number) => {
    const colLetter = getColumnLetter(colIndex);
    const ref = `${colLetter}${rowIndex + 1}`;
    const formula = col.formulaText
      ? col.formulaText(row)
      : String(col.exportValue(row) ?? "");
    setSelectedCell({ ref, formula, rowId: row.id, colId: col.id });
  };

  const handleCellDoubleClick = (row: T, col: ExcelColumn<T>) => {
    if (!col.editable || !onCellSave) return;
    const initial =
      col.getEditValue !== undefined
        ? String(col.getEditValue(row) ?? "")
        : String(col.exportValue(row) ?? "");
    setEditingCell({ rowId: row.id, colId: col.id, value: initial });
  };

  const commitCellEdit = async (row: T) => {
    if (!editingCell || !onCellSave) return;
    setSavingCell(true);
    setFeedback(null);
    try {
      await onCellSave(row, editingCell.colId, editingCell.value);
      setEditingCell(null);
      setFeedback({
        type: "success",
        text: isAr ? "تم تحديث الخلية وحفظها بنجاح" : "Cell updated and saved",
      });
    } catch (err: any) {
      setFeedback({
        type: "error",
        text: err?.message || (isAr ? "تعذر حفظ التعديل" : "Failed to save cell"),
      });
    } finally {
      setSavingCell(false);
    }
  };

  const handleExportWorkbook = () => {
    const wb = XLSX.utils.book_new();
    for (const sheet of sheets) {
      const sheetRows = rows.filter(sheet.filter);
      const data = sheetRows.map((row, idx) => {
        const obj: Record<string, string | number> = { "#": idx + 1 };
        for (const col of columns) {
          obj[isAr ? col.headerAr : col.headerEn] = col.exportValue(row);
        }
        return obj;
      });
      const ws = XLSX.utils.json_to_sheet(
        data.length > 0
          ? data
          : [
              columns.reduce(
                (acc, c) => ({ ...acc, [isAr ? c.headerAr : c.headerEn]: "" }),
                { "#": "" } as Record<string, string>
              ),
            ]
      );
      const safeName = (isAr ? sheet.labelAr : sheet.labelEn)
        .replace(/[\\/?*[\]:]/g, "")
        .slice(0, 31) || "Sheet";
      XLSX.utils.book_append_sheet(wb, ws, safeName);
    }
    const stamp = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `${fileNamePrefix}_${stamp}.xlsx`);
    setFeedback({
      type: "success",
      text: isAr ? "تم تصدير ملف الإكسل متعدد الصفحات بنجاح" : "Multi-sheet Excel workbook exported",
    });
  };

  const handleImportFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file || !onImportRows) return;
    setImporting(true);
    setFeedback(null);
    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: "array" });
      const firstSheet = wb.Sheets[wb.SheetNames[0]];
      const jsonRows = XLSX.utils.sheet_to_json<Record<string, any>>(firstSheet);
      const count = await onImportRows(jsonRows);
      setFeedback({
        type: "success",
        text: isAr
          ? `تم استيراد ${count} سجل من ملف الإكسل بنجاح`
          : `Imported ${count} rows from Excel successfully`,
      });
    } catch (err: any) {
      setFeedback({
        type: "error",
        text: err?.message || (isAr ? "تعذر قراءة ملف الإكسل" : "Failed to parse Excel file"),
      });
    } finally {
      setImporting(false);
      if (fileInputRef.current) fileInputRef.current.value = "";
    }
  };

  const handlePrintSheet = () => {
    const frame = printFrameRef.current;
    if (!frame) return;
    const sheetTitle = activeSheet
      ? isAr
        ? `${titleAr} - ${activeSheet.labelAr}`
        : `${titleEn} - ${activeSheet.labelEn}`
      : isAr
        ? titleAr
        : titleEn;

    const headHtml = [
      `<th style="border:1px solid #cbd5e1;padding:6px 8px;background:#107c41;color:#fff;font-size:11px;">#</th>`,
      ...columns.map(
        (c) =>
          `<th style="border:1px solid #cbd5e1;padding:6px 8px;background:#107c41;color:#fff;font-size:11px;text-align:${
            c.align || (isAr ? "right" : "left")
          };">${isAr ? c.headerAr : c.headerEn}</th>`
      ),
    ].join("");

    const bodyHtml = filteredRows
      .map((row, idx) => {
        const bg = idx % 2 === 0 ? "#ffffff" : "#f8fafc";
        const cells = columns
          .map(
            (c) =>
              `<td style="border:1px solid #cbd5e1;padding:6px 8px;font-size:11px;text-align:${
                c.align || (isAr ? "right" : "left")
              };">${String(c.exportValue(row) ?? "")
                .replace(/&/g, "&amp;")
                .replace(/</g, "&lt;")
                .replace(/>/g, "&gt;")}</td>`
          )
          .join("");
        return `<tr style="background:${bg}"><td style="border:1px solid #cbd5e1;padding:6px 8px;font-size:11px;text-align:center;font-weight:700;">${
          idx + 1
        }</td>${cells}</tr>`;
      })
      .join("");

    const html = `<!DOCTYPE html>
<html dir="${isAr ? "rtl" : "ltr"}" lang="${lang}">
<head>
  <meta charset="utf-8" />
  <title>${sheetTitle}</title>
  <style>
    @page { size: A4 landscape; margin: 12mm; }
    body { font-family: Tahoma, Arial, sans-serif; color: #0f172a; margin: 0; }
    .hdr { display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid #107c41; padding-bottom: 8px; margin-bottom: 12px; }
    .hdr h2 { margin: 0; font-size: 16px; color: #107c41; }
    .meta { font-size: 11px; color: #475569; }
    table { width: 100%; border-collapse: collapse; }
  </style>
</head>
<body>
  <div class="hdr">
    <h2>${sheetTitle}</h2>
    <div class="meta">${isAr ? "عدد السجلات:" : "Rows:"} ${filteredRows.length} · ${new Date().toLocaleString(
      isAr ? "ar-EG" : "en-US"
    )}</div>
  </div>
  <table>
    <thead><tr>${headHtml}</tr></thead>
    <tbody>${bodyHtml}</tbody>
  </table>
</body>
</html>`;

    const docObj = frame.contentDocument || frame.contentWindow?.document;
    if (!docObj) return;
    docObj.open();
    docObj.write(html);
    docObj.close();
    setTimeout(() => {
      frame.contentWindow?.focus();
      frame.contentWindow?.print();
    }, 350);
  };

  const hasFooterSummary = columns.some((c) => Boolean(c.footerSummary));
  const rowOffset = pageSize <= 0 ? 0 : (safePage - 1) * pageSize;

  return (
    <div
      className="rounded-2xl border border-slate-300 bg-white shadow-sm overflow-hidden flex flex-col"
      dir={isAr ? "rtl" : "ltr"}
    >
      {/* Hidden Print Iframe */}
      <iframe
        ref={printFrameRef}
        title="excel-print-frame"
        className="hidden"
        aria-hidden="true"
      />

      {/* Hidden Excel Import Input */}
      {onImportRows && (
        <input
          ref={fileInputRef}
          type="file"
          accept=".xlsx,.xls,.csv"
          onChange={handleImportFile}
          className="hidden"
        />
      )}

      {/* 1. Excel Green Ribbon Header */}
      <div className="bg-[#107c41] text-white px-4 py-3 flex flex-col lg:flex-row lg:items-center justify-between gap-3">
        <div className="flex items-center gap-3 min-w-0">
          <div className="w-10 h-10 rounded-xl bg-white/15 border border-white/20 flex items-center justify-center shrink-0">
            <FileSpreadsheet size={20} className="text-white" />
          </div>
          <div className="min-w-0">
            <h3 className="font-black text-sm sm:text-base leading-tight truncate">
              {isAr ? titleAr : titleEn}
            </h3>
            {(subtitleAr || subtitleEn) && (
              <p className="text-[11px] text-emerald-100/90 font-medium truncate mt-0.5">
                {isAr ? subtitleAr : subtitleEn}
              </p>
            )}
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {toolbarExtra}
          {onImportRows && (
            <button
              type="button"
              disabled={importing}
              onClick={() => fileInputRef.current?.click()}
              className="min-h-[36px] px-3 py-1.5 rounded-lg bg-white/15 hover:bg-white/25 border border-white/25 text-white text-xs font-black flex items-center gap-1.5 transition-colors disabled:opacity-60"
            >
              {importing ? <RefreshCw size={14} className="animate-spin" /> : <Upload size={14} />}
              <span>{isAr ? "استيراد إكسل" : "Import Excel"}</span>
            </button>
          )}
          <button
            type="button"
            onClick={handleExportWorkbook}
            className="min-h-[36px] px-3 py-1.5 rounded-lg bg-white text-[#107c41] hover:bg-emerald-50 text-xs font-black flex items-center gap-1.5 shadow-sm transition-colors"
          >
            <Download size={14} />
            <span>{isAr ? "تصدير إكسل" : "Export .xlsx"}</span>
          </button>
          <button
            type="button"
            onClick={handlePrintSheet}
            className="min-h-[36px] px-3 py-1.5 rounded-lg bg-emerald-900/40 hover:bg-emerald-900/60 border border-white/20 text-white text-xs font-black flex items-center gap-1.5 transition-colors"
          >
            <Printer size={14} />
            <span>{isAr ? "طباعة الصفحة" : "Print Sheet"}</span>
          </button>
        </div>
      </div>

      {/* 2. Formula Bar + Search + Page Size */}
      <div className="bg-slate-50 border-b border-slate-200 px-3 py-2 flex flex-col lg:flex-row items-stretch lg:items-center gap-2">
        {/* Formula Indicator (A1 | fx) */}
        <div className="flex items-center gap-1.5 bg-white border border-slate-200 rounded-lg px-2.5 py-1.5 min-w-0 lg:w-72 shrink-0">
          <span className="font-mono text-[11px] font-black text-[#107c41] bg-emerald-50 px-1.5 py-0.5 rounded border border-emerald-200 shrink-0">
            {selectedCell?.ref || "A1"}
          </span>
          <span className="text-[11px] font-serif italic font-bold text-slate-400 px-1 border-x border-slate-200 shrink-0">
            fx
          </span>
          <span className="text-xs font-mono text-slate-700 truncate">
            {selectedCell?.formula ||
              (isAr
                ? `${activeSheet?.labelAr || titleAr} (${filteredRows.length} سجل)`
                : `${activeSheet?.labelEn || titleEn} (${filteredRows.length} rows)`)}
          </span>
        </div>

        {/* Search Box */}
        <div className="relative flex-1 min-w-0 sm:min-w-[200px]">
          <Search
            size={15}
            className={`text-slate-400 absolute top-1/2 -translate-y-1/2 ${
              isAr ? "right-3" : "left-3"
            }`}
          />
          <input
            type="text"
            value={effectiveSearch}
            onChange={(e) => handleSearchUpdate(e.target.value)}
            placeholder={
              isAr
                ? searchPlaceholderAr || "بحث سريع داخل الجدول..."
                : searchPlaceholderEn || "Quick search inside sheet..."
            }
            className={`w-full min-h-[36px] py-1.5 bg-white border border-slate-200 focus:border-[#107c41] rounded-lg text-xs font-bold outline-none ${
              isAr ? "pr-9 pl-8" : "pl-9 pr-8"
            }`}
          />
          {effectiveSearch && (
            <button
              type="button"
              onClick={() => handleSearchUpdate("")}
              className={`absolute top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700 p-1 ${
                isAr ? "left-2" : "right-2"
              }`}
              aria-label="clear search"
            >
              <X size={13} />
            </button>
          )}
        </div>

        {/* Rows Per Page */}
        <div className="flex items-center gap-2 shrink-0 justify-between lg:justify-end">
          <span className="text-[11px] font-bold text-slate-500">
            {isAr ? "صفوف الصفحة:" : "Rows/Page:"}
          </span>
          <select
            value={pageSize}
            onChange={(e) => {
              setPageSize(Number(e.target.value));
              setPage(1);
            }}
            className="min-h-[36px] px-2.5 py-1 bg-white border border-slate-200 rounded-lg text-xs font-black text-slate-700 outline-none focus:border-[#107c41]"
          >
            <option value={25}>25</option>
            <option value={50}>50</option>
            <option value={100}>100</option>
            <option value={0}>{isAr ? "الكل" : "All"}</option>
          </select>
        </div>
      </div>

      {/* Optional Advanced Filter Panel */}
      {filterPanel && (
        <div className="bg-emerald-50/40 border-b border-slate-200 px-3 py-2.5">{filterPanel}</div>
      )}

      {/* Feedback Banner */}
      {feedback && (
        <div
          className={`px-3 py-2 text-xs font-bold flex items-center justify-between gap-2 border-b ${
            feedback.type === "success"
              ? "bg-emerald-50 text-emerald-800 border-emerald-200"
              : "bg-rose-50 text-rose-700 border-rose-200"
          }`}
        >
          <span className="flex items-center gap-1.5">
            {feedback.type === "success" ? <CheckCircle2 size={14} /> : <AlertTriangle size={14} />}
            {feedback.text}
          </span>
          <button type="button" onClick={() => setFeedback(null)} className="p-0.5 opacity-70 hover:opacity-100">
            <X size={13} />
          </button>
        </div>
      )}

      {/* 3. Main Excel Spreadsheet Grid */}
      <div className="overflow-x-auto pos-scrollbar max-h-[56dvh] sm:max-h-[62dvh] overflow-y-auto bg-white">
        <table className="w-full border-collapse text-xs">
          <thead className="sticky top-0 z-20">
            {/* Column Letters Row (A, B, C...) */}
            <tr className="bg-slate-200/90 text-slate-500 border-b border-slate-300 select-none">
              <th className="w-11 min-w-[44px] py-1 text-center font-mono text-[10px] font-bold border-x border-slate-300 bg-slate-200 sticky right-0 rtl:right-0 ltr:left-0 z-30">
                #
              </th>
              {columns.map((col, idx) => (
                <th
                  key={`letter-${col.id}`}
                  className="py-1 px-2 text-center font-mono text-[10px] font-bold border-x border-slate-300"
                >
                  {getColumnLetter(idx)}
                </th>
              ))}
              {renderActions && (
                <th className="py-1 px-2 text-center font-mono text-[10px] font-bold border-x border-slate-300">
                  {getColumnLetter(columns.length)}
                </th>
              )}
            </tr>

            {/* Column Labels Row */}
            <tr className="bg-slate-100 text-slate-700 border-b-2 border-slate-300">
              <th className="w-11 min-w-[44px] py-2 text-center font-black border-x border-slate-300 bg-slate-100 sticky right-0 rtl:right-0 ltr:left-0 z-30">
                #
              </th>
              {columns.map((col) => (
                <th
                  key={col.id}
                  onClick={() => handleSort(col)}
                  className={`py-2 px-2.5 font-black border-x border-slate-300 whitespace-nowrap select-none ${
                    col.width || "min-w-[120px]"
                  } ${
                    col.sortable !== false ? "cursor-pointer hover:bg-emerald-50/70" : ""
                  } ${
                    col.align === "center"
                      ? "text-center"
                      : col.align === "left"
                        ? "text-left"
                        : isAr
                          ? "text-right"
                          : "text-left"
                  }`}
                >
                  <div
                    className={`flex items-center gap-1 ${
                      col.align === "center"
                        ? "justify-center"
                        : col.align === "left"
                          ? "justify-start"
                          : "justify-between"
                    }`}
                  >
                    <span>{isAr ? col.headerAr : col.headerEn}</span>
                    {col.sortable !== false && (
                      <ArrowUpDown
                        size={11}
                        className={
                          sortColId === col.id ? "text-[#107c41] shrink-0" : "text-slate-400 shrink-0"
                        }
                      />
                    )}
                  </div>
                </th>
              ))}
              {renderActions && (
                <th
                  className={`py-2 px-2.5 font-black border-x border-slate-300 text-center whitespace-nowrap ${actionsWidth}`}
                >
                  {isAr ? actionsHeaderAr : actionsHeaderEn}
                </th>
              )}
            </tr>
          </thead>

          <tbody>
            {visibleRows.map((row, rIdx) => {
              const absoluteIdx = rowOffset + rIdx;
              const isRowSelected = selectedCell?.rowId === row.id;
              return (
                <tr
                  key={row.id}
                  className={`border-b border-slate-200 transition-colors ${
                    isRowSelected
                      ? "bg-emerald-50/60"
                      : rIdx % 2 === 0
                        ? "bg-white hover:bg-slate-50"
                        : "bg-slate-50/40 hover:bg-slate-100/60"
                  }`}
                >
                  {/* Row Number Cell */}
                  <td className="py-2 px-1 text-center font-mono text-[11px] font-bold text-slate-500 bg-slate-100/90 border-x border-slate-300 sticky right-0 rtl:right-0 ltr:left-0 z-10">
                    {absoluteIdx + 1}
                  </td>

                  {columns.map((col, cIdx) => {
                    const isCellSelected =
                      selectedCell?.rowId === row.id && selectedCell?.colId === col.id;
                    const isEditing =
                      editingCell?.rowId === row.id && editingCell?.colId === col.id;

                    return (
                      <td
                        key={col.id}
                        onClick={() => handleCellClick(row, absoluteIdx, col, cIdx)}
                        onDoubleClick={() => handleCellDoubleClick(row, col)}
                        title={
                          col.editable && onCellSave
                            ? isAr
                              ? "اضغط مرتين للتعديل المباشر"
                              : "Double-click to edit"
                            : undefined
                        }
                        className={`py-2 px-2.5 border-x border-slate-200 align-middle ${
                          col.align === "center"
                            ? "text-center"
                            : col.align === "left"
                              ? "text-left"
                              : isAr
                                ? "text-right"
                                : "text-left"
                        } ${
                          isCellSelected ? "ring-2 ring-inset ring-[#107c41] bg-emerald-50/90" : ""
                        } ${col.editable && onCellSave ? "cursor-cell" : ""}`}
                      >
                        {isEditing ? (
                          <div className="flex items-center gap-1">
                            {col.editType === "select" && col.editOptions ? (
                              <select
                                autoFocus
                                value={editingCell.value}
                                onChange={(e) =>
                                  setEditingCell({ ...editingCell, value: e.target.value })
                                }
                                onKeyDown={(e) => {
                                  if (e.key === "Enter") commitCellEdit(row);
                                  if (e.key === "Escape") setEditingCell(null);
                                }}
                                className="w-full px-1.5 py-1 text-xs font-bold bg-white border border-[#107c41] rounded outline-none"
                              >
                                {col.editOptions.map((opt) => (
                                  <option key={opt.value} value={opt.value}>
                                    {opt.label}
                                  </option>
                                ))}
                              </select>
                            ) : (
                              <input
                                autoFocus
                                type={col.editType || "text"}
                                value={editingCell.value}
                                onChange={(e) =>
                                  setEditingCell({ ...editingCell, value: e.target.value })
                                }
                                onKeyDown={(e) => {
                                  if (e.key === "Enter") commitCellEdit(row);
                                  if (e.key === "Escape") setEditingCell(null);
                                }}
                                className="w-full px-1.5 py-1 text-xs font-bold bg-white border border-[#107c41] rounded outline-none"
                              />
                            )}
                            <button
                              type="button"
                              disabled={savingCell}
                              onClick={(e) => {
                                e.stopPropagation();
                                commitCellEdit(row);
                              }}
                              className="p-1 bg-[#107c41] text-white rounded hover:bg-emerald-800 shrink-0"
                            >
                              <Check size={12} />
                            </button>
                            <button
                              type="button"
                              onClick={(e) => {
                                e.stopPropagation();
                                setEditingCell(null);
                              }}
                              className="p-1 bg-slate-200 text-slate-600 rounded hover:bg-slate-300 shrink-0"
                            >
                              <X size={12} />
                            </button>
                          </div>
                        ) : (
                          col.render(row, absoluteIdx)
                        )}
                      </td>
                    );
                  })}

                  {renderActions && (
                    <td className="py-1.5 px-2 border-x border-slate-200 text-center align-middle whitespace-nowrap">
                      {renderActions(row)}
                    </td>
                  )}
                </tr>
              );
            })}

            {visibleRows.length === 0 && (
              <tr>
                <td
                  colSpan={columns.length + (renderActions ? 2 : 1)}
                  className="py-12 px-4 text-center text-slate-400 bg-slate-50/40"
                >
                  <FileSpreadsheet size={32} className="mx-auto mb-2 opacity-25" />
                  <p className="font-bold text-xs">
                    {isAr
                      ? emptyTextAr || "لا توجد سجلات مطابقة في هذه الصفحة"
                      : emptyTextEn || "No matching records in this sheet"}
                  </p>
                </td>
              </tr>
            )}

            {/* Optional Quick-Add Bottom Row */}
            {quickAddRow}
          </tbody>

          {/* Sticky Σ Summary Footer */}
          {hasFooterSummary && (
            <tfoot className="sticky bottom-0 z-20">
              <tr className="bg-emerald-50 border-t-2 border-[#107c41] font-black text-slate-900">
                <td className="py-2 px-1 text-center font-mono text-xs text-[#107c41] border-x border-slate-300 bg-emerald-100 sticky right-0 rtl:right-0 ltr:left-0 z-30">
                  Σ
                </td>
                {columns.map((col) => (
                  <td
                    key={`sum-${col.id}`}
                    className={`py-2 px-2.5 border-x border-slate-300 whitespace-nowrap ${
                      col.align === "center"
                        ? "text-center"
                        : col.align === "left"
                          ? "text-left"
                          : isAr
                            ? "text-right"
                            : "text-left"
                    }`}
                  >
                    {col.footerSummary ? col.footerSummary(filteredRows) : ""}
                  </td>
                ))}
                {renderActions && (
                  <td className="py-2 px-2.5 border-x border-slate-300 text-center text-[11px] text-slate-500">
                    {filteredRows.length} {isAr ? "سجل" : "rows"}
                  </td>
                )}
              </tr>
            </tfoot>
          )}
        </table>
      </div>

      {/* 4. Bottom Excel Workbook Sheet Tabs + Pagination */}
      <div className="bg-slate-100 border-t border-slate-300 px-3 py-2 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
        {/* Workbook Sheet Tabs */}
        <div className="flex items-center gap-1 overflow-x-auto scrollbar-hide pb-0.5">
          {sheets.map((sheet) => {
            const active = sheet.id === activeSheet?.id;
            const count = sheetCounts[sheet.id] ?? 0;
            return (
              <button
                key={sheet.id}
                type="button"
                onClick={() => {
                  setActiveSheetId(sheet.id);
                  setPage(1);
                }}
                className={`px-3 py-1.5 rounded-t-lg text-xs font-black whitespace-nowrap flex items-center gap-1.5 border transition-colors ${
                  active
                    ? "bg-white text-[#107c41] border-slate-300 border-b-2 border-b-[#107c41] shadow-xs"
                    : "bg-slate-200/70 text-slate-600 border-transparent hover:bg-white/70"
                }`}
              >
                <span>{isAr ? sheet.labelAr : sheet.labelEn}</span>
                <span
                  className={`px-1.5 py-0.2 rounded text-[10px] font-mono ${
                    active ? "bg-emerald-100 text-[#107c41]" : "bg-slate-300/70 text-slate-600"
                  }`}
                >
                  {count}
                </span>
              </button>
            );
          })}
        </div>

        {/* Pagination Controls */}
        <div className="flex items-center justify-between sm:justify-end gap-2 shrink-0">
          <span className="text-[11px] font-bold text-slate-600 font-mono">
            {isAr
              ? `صفحة ${safePage} من ${totalPages} (${filteredRows.length} سجل)`
              : `Page ${safePage} / ${totalPages} (${filteredRows.length} rows)`}
          </span>
          {totalPages > 1 && (
            <div className="flex items-center gap-1">
              <button
                type="button"
                disabled={safePage <= 1}
                onClick={() => setPage((p) => Math.max(1, p - 1))}
                className="p-1.5 rounded-lg bg-white border border-slate-300 text-slate-700 hover:bg-emerald-50 disabled:opacity-40"
                aria-label="prev page"
              >
                {isAr ? <ChevronRight size={14} /> : <ChevronLeft size={14} />}
              </button>
              <button
                type="button"
                disabled={safePage >= totalPages}
                onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                className="p-1.5 rounded-lg bg-white border border-slate-300 text-slate-700 hover:bg-emerald-50 disabled:opacity-40"
                aria-label="next page"
              >
                {isAr ? <ChevronLeft size={14} /> : <ChevronRight size={14} />}
              </button>
            </div>
          )}
        </div>
      </div>

      {/* 5. Excel Green Status Bar */}
      <div className="bg-[#107c41] text-emerald-50 px-3 py-1 text-[10px] font-bold flex flex-wrap items-center justify-between gap-2">
        <span>
          {isAr
            ? `جاهز · الورقة النشطة: ${activeSheet?.labelAr || titleAr}${
                onCellSave ? " · اضغط مرتين على أي خلية قابلة للتعديل لتحديثها فوراً" : ""
              }`
            : `Ready · Active Sheet: ${activeSheet?.labelEn || titleEn}${
                onCellSave ? " · Double-click editable cells to update inline" : ""
              }`}
        </span>
        {statusSummaryText && <span className="font-mono">{statusSummaryText(filteredRows)}</span>}
      </div>
    </div>
  );
}
