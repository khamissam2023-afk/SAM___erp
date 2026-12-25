import React, { useState, useEffect, useMemo } from "react";
import * as XLSX from "xlsx";
import {
  collection,
  addDoc,
  updateDoc,
  deleteDoc,
  doc,
  onSnapshot,
  serverTimestamp,
  increment,
  writeBatch,
} from "firebase/firestore";
import {
  Users,
  Plus,
  Edit2,
  Trash2,
  Printer,
  FileDown,
  Send,
  Wallet,
  Warehouse,
  TrendingUp,
  ArrowDownLeft,
  ArrowUpRight,
  Search,
  X,
  FileSpreadsheet,
  AlertTriangle,
  CheckCircle2,
  Eye,
  Percent,
  Phone,
  Mail,
  Package,
} from "lucide-react";
import { db } from "../lib/firebase";
import {
  DocumentPreviewModal,
  type PreviewCompanyInfo,
  type PreviewReportData,
} from "./DocumentPreviewModal";

export type PartnerTxType =
  | "capital_deposit"
  | "profit_payout"
  | "withdrawal"
  | "loan_in"
  | "loan_repayment"
  | "expense";

export interface PartnerRecord {
  id: string;
  name: string;
  phone?: string;
  email?: string;
  percentage: number;
  capitalAmount: number;
  safeId?: string;
  safeName?: string;
  warehouseId?: string;
  warehouseName?: string;
  status: "active" | "inactive";
  notes?: string;
  createdAt?: any;
  updatedAt?: any;
}

export interface PartnerTransaction {
  id: string;
  partnerId: string;
  partnerName?: string;
  type: PartnerTxType;
  amount: number;
  date: string;
  safeId?: string;
  safeName?: string;
  syncWithSafe?: boolean;
  note?: string;
  createdAt?: any;
}

interface PartnersManagerProps {
  lang: "ar" | "en";
  currency: string;
  company: PreviewCompanyInfo;
  onLog?: (action: string, details: string, entity: string) => void;
  onError?: (err: unknown, op: "read" | "write" | "delete", path: string) => void;
}

const TX_TYPE_META: Record<
  PartnerTxType,
  { ar: string; en: string; accountSign: 1 | -1; safeSign: 1 | -1; color: string }
> = {
  capital_deposit: {
    ar: "إيداع رأس مال",
    en: "Capital Deposit",
    accountSign: 1,
    safeSign: 1,
    color: "text-emerald-700",
  },
  loan_in: {
    ar: "تمويل / قرض من الشريك",
    en: "Partner Loan In",
    accountSign: 1,
    safeSign: 1,
    color: "text-teal-700",
  },
  profit_payout: {
    ar: "توزيع / صرف أرباح",
    en: "Profit Payout",
    accountSign: -1,
    safeSign: -1,
    color: "text-indigo-700",
  },
  withdrawal: {
    ar: "مسحوبات شخصية",
    en: "Personal Withdrawal",
    accountSign: -1,
    safeSign: -1,
    color: "text-rose-700",
  },
  loan_repayment: {
    ar: "سداد مستحقات للشريك",
    en: "Partner Repayment",
    accountSign: -1,
    safeSign: -1,
    color: "text-amber-700",
  },
  expense: {
    ar: "مصروف على حساب الشريك",
    en: "Partner Expense",
    accountSign: -1,
    safeSign: -1,
    color: "text-rose-700",
  },
};

function toDateInputValue(date: Date): string {
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, "0");
  const d = String(date.getDate()).padStart(2, "0");
  return `${y}-${m}-${d}`;
}

function parseDocDate(item: any, field: string = "createdAt"): Date | null {
  const val = item?.[field] ?? item?.date ?? item?.createdAt;
  if (!val) return null;
  if (typeof val?.toDate === "function") return val.toDate();
  if (typeof val?.seconds === "number") return new Date(val.seconds * 1000);
  if (typeof val === "string") {
    const parsed = new Date(val.length === 10 ? `${val}T12:00:00` : val);
    return Number.isNaN(parsed.getTime()) ? null : parsed;
  }
  if (val instanceof Date) return val;
  return null;
}

export const PartnersManager: React.FC<PartnersManagerProps> = ({
  lang,
  currency,
  company,
  onLog,
  onError,
}) => {
  const isAr = lang === "ar";
  const curr = currency || "EGP";

  // Live collections
  const [partners, setPartners] = useState<PartnerRecord[]>([]);
  const [partnerTxs, setPartnerTxs] = useState<PartnerTransaction[]>([]);
  const [safes, setSafes] = useState<any[]>([]);
  const [warehouses, setWarehouses] = useState<any[]>([]);
  const [products, setProducts] = useState<any[]>([]);
  const [sales, setSales] = useState<any[]>([]);
  const [salesReturns, setSalesReturns] = useState<any[]>([]);
  const [purchases, setPurchases] = useState<any[]>([]);
  const [expenses, setExpenses] = useState<any[]>([]);
  const [loading, setLoading] = useState(true);

  // Filters & UI state
  const [searchTerm, setSearchTerm] = useState("");
  const [allTime, setAllTime] = useState(true);
  const [startDate, setStartDate] = useState(() => {
    const d = new Date();
    d.setDate(1);
    return toDateInputValue(d);
  });
  const [endDate, setEndDate] = useState(() => toDateInputValue(new Date()));
  const [feedback, setFeedback] = useState<{ type: "success" | "error"; message: string } | null>(
    null
  );

  // Add/Edit Partner Modal
  const [partnerModalOpen, setPartnerModalOpen] = useState(false);
  const [editingPartner, setEditingPartner] = useState<PartnerRecord | null>(null);
  const [savingPartner, setSavingPartner] = useState(false);
  const [formName, setFormName] = useState("");
  const [formPhone, setFormPhone] = useState("");
  const [formEmail, setFormEmail] = useState("");
  const [formPercentage, setFormPercentage] = useState("");
  const [formCapital, setFormCapital] = useState("");
  const [formStatus, setFormStatus] = useState<"active" | "inactive">("active");
  const [formNotes, setFormNotes] = useState("");
  const [safeMode, setSafeMode] = useState<"existing" | "new" | "none">("new");
  const [formSafeId, setFormSafeId] = useState("");
  const [newSafeName, setNewSafeName] = useState("");
  const [newSafeBalance, setNewSafeBalance] = useState("0");
  const [whMode, setWhMode] = useState<"existing" | "new" | "none">("new");
  const [formWhId, setFormWhId] = useState("");
  const [newWhName, setNewWhName] = useState("");
  const [newWhLocation, setNewWhLocation] = useState("");

  // Partner Detail / Ledger Modal
  const [selectedPartnerId, setSelectedPartnerId] = useState<string | null>(null);
  const [detailTab, setDetailTab] = useState<"ledger" | "assets">("ledger");

  // Transaction Modal
  const [txModalOpen, setTxModalOpen] = useState(false);
  const [txPartner, setTxPartner] = useState<PartnerRecord | null>(null);
  const [txType, setTxType] = useState<PartnerTxType>("capital_deposit");
  const [txAmount, setTxAmount] = useState("");
  const [txDate, setTxDate] = useState(() => toDateInputValue(new Date()));
  const [txSafeId, setTxSafeId] = useState("");
  const [txSyncSafe, setTxSyncSafe] = useState(true);
  const [txNote, setTxNote] = useState("");
  const [savingTx, setSavingTx] = useState(false);

  // Confirm delete modal
  const [confirmDelete, setConfirmDelete] = useState<
    | { kind: "partner"; partner: PartnerRecord }
    | { kind: "tx"; tx: PartnerTransaction }
    | null
  >(null);
  const [deleting, setDeleting] = useState(false);

  // Document Preview / PDF / Print / Send Modal
  const [previewOpen, setPreviewOpen] = useState(false);
  const [previewReport, setPreviewReport] = useState<PreviewReportData | null>(null);
  const [previewInitialSend, setPreviewInitialSend] = useState(false);
  const [previewRecipient, setPreviewRecipient] = useState<{ phone?: string; email?: string }>({});

  const flash = (type: "success" | "error", message: string) => {
    setFeedback({ type, message });
    window.setTimeout(() => {
      setFeedback((prev) => (prev?.message === message ? null : prev));
    }, 4500);
  };

  useEffect(() => {
    let loaded = 0;
    const markLoaded = () => {
      loaded += 1;
      if (loaded >= 3) setLoading(false);
    };

    const unsubPartners = onSnapshot(
      collection(db, "partners"),
      (snap) => {
        const list = snap.docs
          .map((d) => ({ id: d.id, ...(d.data() as any) } as PartnerRecord))
          .sort((a, b) => {
            const ta = a.createdAt?.seconds || 0;
            const tb = b.createdAt?.seconds || 0;
            return tb - ta;
          });
        setPartners(list);
        markLoaded();
      },
      (err) => {
        console.warn("partners listener:", err.message);
        markLoaded();
      }
    );

    const unsubTxs = onSnapshot(
      collection(db, "partner_transactions"),
      (snap) => {
        const list = snap.docs
          .map((d) => ({ id: d.id, ...(d.data() as any) } as PartnerTransaction))
          .sort((a, b) => String(b.date || "").localeCompare(String(a.date || "")));
        setPartnerTxs(list);
        markLoaded();
      },
      (err) => console.warn("partner_transactions listener:", err.message)
    );

    const unsubSafes = onSnapshot(
      collection(db, "safes"),
      (snap) => {
        setSafes(snap.docs.map((d) => ({ id: d.id, ...(d.data() as any) })));
        markLoaded();
      },
      (err) => console.warn("safes listener:", err.message)
    );

    const unsubWh = onSnapshot(
      collection(db, "warehouses"),
      (snap) => setWarehouses(snap.docs.map((d) => ({ id: d.id, ...(d.data() as any) }))),
      (err) => console.warn("warehouses listener:", err.message)
    );

    const unsubProducts = onSnapshot(
      collection(db, "products"),
      (snap) => setProducts(snap.docs.map((d) => ({ id: d.id, ...(d.data() as any) }))),
      (err) => console.warn("products listener:", err.message)
    );

    const unsubSales = onSnapshot(
      collection(db, "sales"),
      (snap) => setSales(snap.docs.map((d) => ({ id: d.id, ...(d.data() as any) }))),
      (err) => console.warn("sales listener:", err.message)
    );

    const unsubReturns = onSnapshot(
      collection(db, "sales_returns"),
      (snap) => setSalesReturns(snap.docs.map((d) => ({ id: d.id, ...(d.data() as any) }))),
      (err) => console.warn("sales_returns listener:", err.message)
    );

    const unsubPurchases = onSnapshot(
      collection(db, "purchases"),
      (snap) => setPurchases(snap.docs.map((d) => ({ id: d.id, ...(d.data() as any) }))),
      (err) => console.warn("purchases listener:", err.message)
    );

    const unsubExpenses = onSnapshot(
      collection(db, "expenses"),
      (snap) => setExpenses(snap.docs.map((d) => ({ id: d.id, ...(d.data() as any) }))),
      (err) => console.warn("expenses listener:", err.message)
    );

    return () => {
      unsubPartners();
      unsubTxs();
      unsubSafes();
      unsubWh();
      unsubProducts();
      unsubSales();
      unsubReturns();
      unsubPurchases();
      unsubExpenses();
    };
  }, []);

  const fmtMoney = (n: number) =>
    `${Number(n || 0).toLocaleString(undefined, {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    })} ${curr}`;

  const fmtNum = (n: number) =>
    Number(n || 0).toLocaleString(undefined, {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    });

  const periodFilter = (list: any[], field: string = "createdAt") => {
    if (allTime) return list;
    const start = startDate ? new Date(`${startDate}T00:00:00`) : null;
    const end = endDate ? new Date(`${endDate}T23:59:59.999`) : null;
    return list.filter((item) => {
      const dt = parseDocDate(item, field);
      if (!dt) return false;
      if (start && dt < start) return false;
      if (end && dt > end) return false;
      return true;
    });
  };

  const periodLabel = useMemo(() => {
    if (allTime) return isAr ? "كل الفترات" : "All Time";
    return isAr ? `من ${startDate} إلى ${endDate}` : `${startDate} to ${endDate}`;
  }, [allTime, startDate, endDate, isAr]);

  // Company-level totals for the selected period (profit share basis)
  const companyMetrics = useMemo(() => {
    const filteredSales = periodFilter(sales, "createdAt");
    const filteredReturns = periodFilter(salesReturns, "createdAt");
    const filteredPurchases = periodFilter(purchases, "createdAt");
    const filteredExpenses = periodFilter(expenses, "date");

    const grossSales = filteredSales.reduce((s, x) => s + Number(x.total ?? x.amount ?? 0), 0);
    const totalReturns = filteredReturns.reduce((s, x) => s + Number(x.total ?? x.amount ?? 0), 0);
    const netSales = grossSales - totalReturns;
    const totalPurchases = filteredPurchases.reduce(
      (s, x) => s + Number(x.total ?? x.amount ?? 0),
      0
    );
    const totalExpenses = filteredExpenses.reduce((s, x) => s + Number(x.amount ?? 0), 0);
    const netProfit = netSales - totalPurchases - totalExpenses;

    return {
      grossSales,
      totalReturns,
      netSales,
      totalPurchases,
      totalExpenses,
      netProfit,
      salesList: filteredSales,
    };
  }, [sales, salesReturns, purchases, expenses, allTime, startDate, endDate]);

  // Map safes & warehouses by ID for quick lookup
  const safesById = useMemo(() => {
    const map: Record<string, any> = {};
    safes.forEach((s) => {
      map[s.id] = s;
    });
    return map;
  }, [safes]);

  const warehousesById = useMemo(() => {
    const map: Record<string, any> = {};
    warehouses.forEach((w) => {
      map[w.id] = w;
    });
    return map;
  }, [warehouses]);

  // Compute rich accounting stats for every partner
  const partnerStats = useMemo(() => {
    const filteredTxs = periodFilter(partnerTxs, "date");

    return partners.map((partner) => {
      const pTxs = filteredTxs.filter((t) => t.partnerId === partner.id);
      const allPartnerTxs = partnerTxs.filter((t) => t.partnerId === partner.id);

      const sumBy = (arr: PartnerTransaction[], type: PartnerTxType) =>
        arr.filter((t) => t.type === type).reduce((acc, t) => acc + Number(t.amount || 0), 0);

      const deposits = sumBy(pTxs, "capital_deposit");
      const loansIn = sumBy(pTxs, "loan_in");
      const profitPayouts = sumBy(pTxs, "profit_payout");
      const withdrawals = sumBy(pTxs, "withdrawal");
      const loanRepayments = sumBy(pTxs, "loan_repayment");
      const partnerExpenses = sumBy(pTxs, "expense");

      const pct = Number(partner.percentage || 0);
      const capital = Number(partner.capitalAmount || 0);
      const profitShare = (companyMetrics.netProfit * pct) / 100;

      const netAdditions = capital + deposits + loansIn + profitShare;
      const netDeductions = profitPayouts + withdrawals + loanRepayments + partnerExpenses;
      const netBalance = netAdditions - netDeductions;

      const safe = partner.safeId ? safesById[partner.safeId] : null;
      const safeBalance = safe ? Number(safe.balance || 0) : 0;

      const warehouse = partner.warehouseId ? warehousesById[partner.warehouseId] : null;
      const whProducts = partner.warehouseId
        ? products.filter((p) => p.warehouseId === partner.warehouseId)
        : [];
      const whQty = whProducts.reduce((s, p) => s + Number(p.quantity || 0), 0);
      const whCostValue = whProducts.reduce(
        (s, p) => s + Number(p.quantity || 0) * Number(p.purchasePrice || 0),
        0
      );
      const whRetailValue = whProducts.reduce(
        (s, p) => s + Number(p.quantity || 0) * Number(p.sellingPrice || 0),
        0
      );
      const whSalesTotal = partner.warehouseId
        ? companyMetrics.salesList
            .filter((s) => s.warehouseId === partner.warehouseId)
            .reduce((sum, s) => sum + Number(s.total ?? s.amount ?? 0), 0)
        : 0;

      return {
        partner,
        txs: pTxs,
        totalTxCount: allPartnerTxs.length,
        deposits,
        loansIn,
        profitPayouts,
        withdrawals,
        loanRepayments,
        partnerExpenses,
        profitShare,
        netBalance,
        safe,
        safeBalance,
        warehouse,
        whProducts,
        whQty,
        whCostValue,
        whRetailValue,
        whSalesTotal,
      };
    });
  }, [
    partners,
    partnerTxs,
    companyMetrics,
    safesById,
    warehousesById,
    products,
    allTime,
    startDate,
    endDate,
  ]);

  const filteredStats = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    if (!q) return partnerStats;
    return partnerStats.filter(
      (st) =>
        st.partner.name?.toLowerCase().includes(q) ||
        st.partner.phone?.toLowerCase().includes(q) ||
        st.partner.email?.toLowerCase().includes(q) ||
        st.safe?.name?.toLowerCase().includes(q) ||
        st.warehouse?.name?.toLowerCase().includes(q)
    );
  }, [partnerStats, searchTerm]);

  const totals = useMemo(() => {
    const allocatedPct = partners.reduce(
      (sum, p) => sum + (p.status !== "inactive" ? Number(p.percentage || 0) : 0),
      0
    );
    const totalCapital = partnerStats.reduce(
      (sum, st) => sum + Number(st.partner.capitalAmount || 0) + st.deposits,
      0
    );
    const totalPartnerSafes = partnerStats.reduce((sum, st) => sum + st.safeBalance, 0);
    const totalWhValue = partnerStats.reduce((sum, st) => sum + st.whCostValue, 0);
    return { allocatedPct, totalCapital, totalPartnerSafes, totalWhValue };
  }, [partners, partnerStats]);

  const selectedStat = useMemo(
    () => partnerStats.find((st) => st.partner.id === selectedPartnerId) || null,
    [partnerStats, selectedPartnerId]
  );

  // Open modal for Add / Edit partner
  const openAddPartnerModal = () => {
    setEditingPartner(null);
    setFormName("");
    setFormPhone("");
    setFormEmail("");
    setFormPercentage("");
    setFormCapital("");
    setFormStatus("active");
    setFormNotes("");
    setSafeMode("new");
    setFormSafeId("");
    setNewSafeName("");
    setNewSafeBalance("0");
    setWhMode("new");
    setFormWhId("");
    setNewWhName("");
    setNewWhLocation("");
    setPartnerModalOpen(true);
  };

  const openEditPartnerModal = (p: PartnerRecord) => {
    setEditingPartner(p);
    setFormName(p.name || "");
    setFormPhone(p.phone || "");
    setFormEmail(p.email || "");
    setFormPercentage(String(p.percentage ?? 0));
    setFormCapital(String(p.capitalAmount ?? 0));
    setFormStatus(p.status === "inactive" ? "inactive" : "active");
    setFormNotes(p.notes || "");
    if (p.safeId) {
      setSafeMode("existing");
      setFormSafeId(p.safeId);
    } else {
      setSafeMode("none");
      setFormSafeId("");
    }
    setNewSafeName("");
    setNewSafeBalance("0");
    if (p.warehouseId) {
      setWhMode("existing");
      setFormWhId(p.warehouseId);
    } else {
      setWhMode("none");
      setFormWhId("");
    }
    setNewWhName("");
    setNewWhLocation("");
    setPartnerModalOpen(true);
  };

  const handleSavePartner = async (e: React.FormEvent) => {
    e.preventDefault();
    const trimmedName = formName.trim().slice(0, 150);
    if (!trimmedName) {
      flash("error", isAr ? "يرجى إدخال اسم الشريك" : "Please enter partner name");
      return;
    }

    const pct = Number(formPercentage);
    const cap = Number(formCapital || 0);
    if (Number.isNaN(pct) || pct < 0 || pct > 100) {
      flash("error", isAr ? "النسبة يجب أن تكون بين 0 و 100%" : "Percentage must be between 0 and 100%");
      return;
    }
    if (Number.isNaN(cap) || cap < 0) {
      flash("error", isAr ? "رأس المال يجب أن يكون رقمًا موجبًا" : "Capital must be a non-negative number");
      return;
    }

    setSavingPartner(true);
    try {
      let resolvedSafeId = "";
      let resolvedSafeName = "";
      let resolvedWhId = "";
      let resolvedWhName = "";

      // Create or link Safe
      if (safeMode === "new") {
        const sName = (newSafeName.trim() || (isAr ? `خزنة الشريك - ${trimmedName}` : `Partner Safe - ${trimmedName}`)).slice(0, 100);
        const sBalance = Number(newSafeBalance || 0);
        const safeRef = await addDoc(collection(db, "safes"), {
          name: sName,
          balance: Number.isNaN(sBalance) ? 0 : sBalance,
          currency: curr,
          createdAt: serverTimestamp(),
        });
        resolvedSafeId = safeRef.id;
        resolvedSafeName = sName;
        onLog?.("SAFE_CREATED", `Created partner safe: ${sName}`, "safes");
      } else if (safeMode === "existing" && formSafeId) {
        resolvedSafeId = formSafeId;
        resolvedSafeName = safesById[formSafeId]?.name || "";
      }

      // Create or link Warehouse
      if (whMode === "new") {
        const wName = (newWhName.trim() || (isAr ? `مخزن الشريك - ${trimmedName}` : `Partner Warehouse - ${trimmedName}`)).slice(0, 100);
        const wLoc = newWhLocation.trim().slice(0, 200);
        const whRef = await addDoc(collection(db, "warehouses"), {
          name: wName,
          location: wLoc,
          createdAt: serverTimestamp(),
        });
        resolvedWhId = whRef.id;
        resolvedWhName = wName;
        onLog?.("WAREHOUSE_CREATED", `Created partner warehouse: ${wName}`, "warehouses");
      } else if (whMode === "existing" && formWhId) {
        resolvedWhId = formWhId;
        resolvedWhName = warehousesById[formWhId]?.name || "";
      }

      const payload = {
        name: trimmedName,
        phone: formPhone.trim().slice(0, 40),
        email: formEmail.trim().slice(0, 150),
        percentage: pct,
        capitalAmount: cap,
        safeId: resolvedSafeId,
        safeName: resolvedSafeName,
        warehouseId: resolvedWhId,
        warehouseName: resolvedWhName,
        status: formStatus,
        notes: formNotes.trim().slice(0, 1000),
        updatedAt: serverTimestamp(),
      };

      if (editingPartner) {
        await updateDoc(doc(db, "partners", editingPartner.id), payload);
        onLog?.("PARTNER_UPDATED", `Updated partner: ${trimmedName} (${pct}%)`, "partners");
        flash("success", isAr ? "تم تحديث بيانات الشريك بنجاح" : "Partner updated successfully");
      } else {
        await addDoc(collection(db, "partners"), {
          ...payload,
          createdAt: serverTimestamp(),
        });
        onLog?.("PARTNER_CREATED", `Created partner: ${trimmedName} (${pct}%)`, "partners");
        flash(
          "success",
          isAr
            ? "تم إضافة الشريك وربط الخزنة والمخزن بنجاح"
            : "Partner created with linked safe and warehouse"
        );
      }

      setPartnerModalOpen(false);
    } catch (err: any) {
      console.error("Partner save error:", err);
      onError?.(err, "write", "partners");
      flash("error", isAr ? `تعذر حفظ بيانات الشريك: ${err?.message || ""}` : `Failed to save partner: ${err?.message || ""}`);
    } finally {
      setSavingPartner(false);
    }
  };

  // Open Transaction Modal
  const openTxModal = (partner: PartnerRecord, defaultType: PartnerTxType = "capital_deposit") => {
    setTxPartner(partner);
    setTxType(defaultType);
    setTxAmount("");
    setTxDate(toDateInputValue(new Date()));
    setTxSafeId(partner.safeId || safes[0]?.id || "");
    setTxSyncSafe(Boolean(partner.safeId));
    setTxNote("");
    setTxModalOpen(true);
  };

  const handleSaveTx = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!txPartner) return;
    const amt = Number(txAmount);
    if (Number.isNaN(amt) || amt <= 0) {
      flash("error", isAr ? "يرجى إدخال مبلغ صحيح أكبر من صفر" : "Enter a valid amount greater than 0");
      return;
    }

    const shouldSyncSafe = txSyncSafe && Boolean(txSafeId);
    const chosenSafe = txSafeId ? safesById[txSafeId] : null;
    const meta = TX_TYPE_META[txType];

    setSavingTx(true);
    try {
      const batch = writeBatch(db);
      const txRef = doc(collection(db, "partner_transactions"));
      batch.set(txRef, {
        partnerId: txPartner.id,
        partnerName: txPartner.name,
        type: txType,
        amount: amt,
        date: txDate || toDateInputValue(new Date()),
        safeId: txSafeId || "",
        safeName: chosenSafe?.name || "",
        syncWithSafe: shouldSyncSafe,
        note: txNote.trim().slice(0, 500),
        createdAt: serverTimestamp(),
      });

      if (shouldSyncSafe && txSafeId) {
        batch.update(doc(db, "safes", txSafeId), {
          balance: increment(amt * meta.safeSign),
          updatedAt: serverTimestamp(),
        });
      }

      await batch.commit();
      onLog?.(
        "PARTNER_TX_CREATED",
        `${txPartner.name}: ${meta.en} ${amt} ${curr}`,
        "partner_transactions"
      );
      flash("success", isAr ? "تم تسجيل الحركة المالية وتحديث الحساب بنجاح" : "Transaction recorded successfully");
      setTxModalOpen(false);
    } catch (err: any) {
      console.error("Partner tx save error:", err);
      onError?.(err, "write", "partner_transactions");
      flash("error", isAr ? `تعذر حفظ الحركة: ${err?.message || ""}` : `Failed to save transaction: ${err?.message || ""}`);
    } finally {
      setSavingTx(false);
    }
  };

  const handleConfirmDeleteAction = async () => {
    if (!confirmDelete) return;
    setDeleting(true);
    try {
      if (confirmDelete.kind === "partner") {
        await deleteDoc(doc(db, "partners", confirmDelete.partner.id));
        if (selectedPartnerId === confirmDelete.partner.id) {
          setSelectedPartnerId(null);
        }
        onLog?.("PARTNER_DELETED", `Deleted partner: ${confirmDelete.partner.name}`, "partners");
        flash("success", isAr ? "تم حذف الشريك" : "Partner deleted");
      } else {
        const tx = confirmDelete.tx;
        const batch = writeBatch(db);
        batch.delete(doc(db, "partner_transactions", tx.id));
        if (tx.syncWithSafe && tx.safeId) {
          const meta = TX_TYPE_META[tx.type];
          batch.update(doc(db, "safes", tx.safeId), {
            balance: increment(-Number(tx.amount || 0) * meta.safeSign),
            updatedAt: serverTimestamp(),
          });
        }
        await batch.commit();
        onLog?.("PARTNER_TX_DELETED", `Deleted tx ${tx.id} (${tx.amount} ${curr})`, "partner_transactions");
        flash("success", isAr ? "تم حذف الحركة المالية وعكس تأثيرها على الخزنة" : "Transaction deleted");
      }
      setConfirmDelete(null);
    } catch (err: any) {
      console.error("Delete error:", err);
      onError?.(err, "delete", confirmDelete.kind === "partner" ? "partners" : "partner_transactions");
      flash("error", isAr ? `فشل الحذف: ${err?.message || ""}` : `Delete failed: ${err?.message || ""}`);
    } finally {
      setDeleting(false);
    }
  };

  // --- Report Builders ---
  const openPartnerStatementReport = (
    stat: (typeof partnerStats)[number],
    showSend = false
  ) => {
    const p = stat.partner;
    const rows = [
      {
        date: "-",
        type: isAr ? "رأس المال التأسيسي" : "Initial Capital",
        safe: stat.safe?.name || p.safeName || "-",
        amount: fmtMoney(p.capitalAmount),
        note: isAr ? `نسبة الشراكة: ${p.percentage}%` : `Share: ${p.percentage}%`,
      },
      {
        date: periodLabel,
        type: isAr ? "حصة الشريك من صافي الربح" : "Profit Share",
        safe: isAr ? "حساب الأرباح" : "Profit Pool",
        amount: fmtMoney(stat.profitShare),
        note: isAr
          ? `${p.percentage}% من صافي ربح الشركة (${fmtMoney(companyMetrics.netProfit)})`
          : `${p.percentage}% of company net profit (${fmtMoney(companyMetrics.netProfit)})`,
      },
      ...stat.txs.map((t) => {
        const meta = TX_TYPE_META[t.type];
        const sign = meta.accountSign > 0 ? "+" : "-";
        return {
          date: t.date || "-",
          type: isAr ? meta.ar : meta.en,
          safe: t.safeName || (t.safeId ? safesById[t.safeId]?.name : "-") || "-",
          amount: `${sign}${fmtMoney(t.amount)}`,
          note: t.note || "-",
        };
      }),
    ];

    const report: PreviewReportData = {
      title: isAr ? `كشف حساب الشريك — ${p.name}` : `Partner Statement — ${p.name}`,
      subtitle: isAr
        ? `نسبة الشراكة: ${p.percentage}% | الخزنة: ${stat.safe?.name || p.safeName || "غير محددة"} | المخزن: ${stat.warehouse?.name || p.warehouseName || "غير محدد"}`
        : `Share: ${p.percentage}% | Safe: ${stat.safe?.name || p.safeName || "N/A"} | Warehouse: ${stat.warehouse?.name || p.warehouseName || "N/A"}`,
      periodLabel,
      generatedAt: new Date().toLocaleString(isAr ? "ar-EG" : "en-US"),
      summaryCards: [
        { label: isAr ? "نسبة الشريك" : "Share %", value: `${p.percentage}%`, highlight: "indigo" },
        { label: isAr ? "رأس المال + الإيداعات" : "Capital + Deposits", value: fmtMoney(p.capitalAmount + stat.deposits), highlight: "emerald" },
        { label: isAr ? "حصة الأرباح" : "Profit Share", value: fmtMoney(stat.profitShare), highlight: "emerald" },
        { label: isAr ? "صافي الرصيد المستحق" : "Net Partner Balance", value: fmtMoney(stat.netBalance), highlight: stat.netBalance >= 0 ? "indigo" : "rose" },
        { label: isAr ? "رصيد خزنة الشريك" : "Partner Safe Balance", value: fmtMoney(stat.safeBalance), highlight: "slate" },
        { label: isAr ? "قيمة مخزن الشريك (تكلفة)" : "Warehouse Stock Value", value: fmtMoney(stat.whCostValue), highlight: "amber" },
        { label: isAr ? "المسحوبات والمصروفات" : "Withdrawals & Expenses", value: fmtMoney(stat.withdrawals + stat.partnerExpenses), highlight: "rose" },
        { label: isAr ? "الأرباح المصروفة" : "Profit Paid Out", value: fmtMoney(stat.profitPayouts), highlight: "slate" },
      ],
      columns: [
        { key: "date", label: isAr ? "التاريخ" : "Date", align: "center" },
        { key: "type", label: isAr ? "نوع الحركة" : "Type", isBold: true },
        { key: "safe", label: isAr ? "الخزنة / المصدر" : "Safe / Source" },
        { key: "amount", label: isAr ? "المبلغ" : "Amount", align: "right", isBold: true },
        { key: "note", label: isAr ? "ملاحظات" : "Notes" },
      ],
      rows,
      footerNote: isAr
        ? `تقرير خاص بالشريك ${p.name} — صادر من نظام ${company.name || "SAM ERP"}`
        : `Partner Statement for ${p.name} — Generated by ${company.name || "SAM ERP"}`,
    };

    setPreviewReport(report);
    setPreviewRecipient({ phone: p.phone || "", email: p.email || "" });
    setPreviewInitialSend(showSend);
    setPreviewOpen(true);
  };

  const openPartnerAssetsReport = (
    stat: (typeof partnerStats)[number],
    showSend = false
  ) => {
    const p = stat.partner;
    const report: PreviewReportData = {
      title: isAr ? `تقرير مخزن وخزنة الشريك — ${p.name}` : `Partner Safe & Warehouse Report — ${p.name}`,
      subtitle: isAr
        ? `الخزنة: ${stat.safe?.name || "غير مرتبطة"} | المخزن: ${stat.warehouse?.name || "غير مرتبط"}`
        : `Safe: ${stat.safe?.name || "Unlinked"} | Warehouse: ${stat.warehouse?.name || "Unlinked"}`,
      periodLabel,
      generatedAt: new Date().toLocaleString(isAr ? "ar-EG" : "en-US"),
      summaryCards: [
        { label: isAr ? "رصيد خزنة الشريك" : "Safe Balance", value: fmtMoney(stat.safeBalance), highlight: "emerald" },
        { label: isAr ? "عدد الأصناف بالمخزن" : "Warehouse Items", value: String(stat.whProducts.length), highlight: "indigo" },
        { label: isAr ? "قيمة المخزون (تكلفة)" : "Stock Value (Cost)", value: fmtMoney(stat.whCostValue), highlight: "amber" },
        { label: isAr ? "قيمة المخزون (بيع)" : "Stock Value (Retail)", value: fmtMoney(stat.whRetailValue), highlight: "slate" },
      ],
      columns: [
        { key: "name", label: isAr ? "اسم الصنف" : "Product", isBold: true },
        { key: "qty", label: isAr ? "الكمية" : "Qty", align: "center" },
        { key: "cost", label: isAr ? "سعر التكلفة" : "Cost Price", align: "right" },
        { key: "price", label: isAr ? "سعر البيع" : "Selling Price", align: "right" },
        { key: "totalCost", label: isAr ? "إجمالي التكلفة" : "Total Cost", align: "right", isBold: true },
      ],
      rows: stat.whProducts.map((prod) => ({
        name: prod.name || "-",
        qty: Number(prod.quantity || 0),
        cost: fmtMoney(prod.purchasePrice || 0),
        price: fmtMoney(prod.sellingPrice || 0),
        totalCost: fmtMoney(Number(prod.quantity || 0) * Number(prod.purchasePrice || 0)),
      })),
      footerNote: isAr
        ? `مبيعات مخزن الشريك خلال الفترة: ${fmtMoney(stat.whSalesTotal)}`
        : `Partner warehouse sales in period: ${fmtMoney(stat.whSalesTotal)}`,
    };

    setPreviewReport(report);
    setPreviewRecipient({ phone: p.phone || "", email: p.email || "" });
    setPreviewInitialSend(showSend);
    setPreviewOpen(true);
  };

  const openAllPartnersReport = () => {
    const report: PreviewReportData = {
      title: isAr ? "تقرير توزيع الشركاء والحصص" : "All Partners Distribution Report",
      subtitle: isAr
        ? `صافي مبيعات الفترة: ${fmtMoney(companyMetrics.netSales)} | صافي ربح الفترة: ${fmtMoney(companyMetrics.netProfit)}`
        : `Period Net Sales: ${fmtMoney(companyMetrics.netSales)} | Period Net Profit: ${fmtMoney(companyMetrics.netProfit)}`,
      periodLabel,
      generatedAt: new Date().toLocaleString(isAr ? "ar-EG" : "en-US"),
      summaryCards: [
        { label: isAr ? "عدد الشركاء" : "Partners", value: String(partners.length), highlight: "indigo" },
        { label: isAr ? "مجموع النسب النشطة" : "Allocated %", value: `${totals.allocatedPct.toFixed(1)}%`, highlight: totals.allocatedPct > 100 ? "rose" : "emerald" },
        { label: isAr ? "إجمالي رأس المال" : "Total Capital", value: fmtMoney(totals.totalCapital), highlight: "slate" },
        { label: isAr ? "أرصدة خزن الشركاء" : "Partner Safes", value: fmtMoney(totals.totalPartnerSafes), highlight: "amber" },
      ],
      columns: [
        { key: "name", label: isAr ? "الشريك" : "Partner", isBold: true },
        { key: "pct", label: isAr ? "النسبة" : "Share %", align: "center" },
        { key: "capital", label: isAr ? "رأس المال" : "Capital", align: "right" },
        { key: "profit", label: isAr ? "حصة الربح" : "Profit Share", align: "right" },
        { key: "safe", label: isAr ? "رصيد الخزنة" : "Safe Balance", align: "right" },
        { key: "warehouse", label: isAr ? "قيمة المخزن" : "Warehouse Value", align: "right" },
        { key: "net", label: isAr ? "الصافي المستحق" : "Net Balance", align: "right", isBold: true },
      ],
      rows: partnerStats.map((st) => ({
        name: st.partner.name,
        pct: `${st.partner.percentage}%`,
        capital: fmtMoney(st.partner.capitalAmount + st.deposits),
        profit: fmtMoney(st.profitShare),
        safe: fmtMoney(st.safeBalance),
        warehouse: fmtMoney(st.whCostValue),
        net: fmtMoney(st.netBalance),
      })),
    };

    setPreviewReport(report);
    setPreviewRecipient({ phone: "", email: "" });
    setPreviewInitialSend(false);
    setPreviewOpen(true);
  };

  const handleExportExcel = (single?: (typeof partnerStats)[number]) => {
    const wb = XLSX.utils.book_new();
    if (single) {
      const summaryRows = [
        [isAr ? "الشريك" : "Partner", single.partner.name],
        [isAr ? "النسبة %" : "Share %", single.partner.percentage],
        [isAr ? "رأس المال التأسيسي" : "Initial Capital", single.partner.capitalAmount],
        [isAr ? "إجمالي الإيداعات" : "Capital Deposits", single.deposits],
        [isAr ? "حصة الأرباح" : "Profit Share", single.profitShare],
        [isAr ? "صافي المسحوبات والمصروفات" : "Withdrawals & Expenses", single.withdrawals + single.partnerExpenses],
        [isAr ? "الأرباح المصروفة" : "Profit Payouts", single.profitPayouts],
        [isAr ? "صافي الرصيد المستحق" : "Net Balance", single.netBalance],
        [isAr ? "رصيد خزنة الشريك" : "Safe Balance", single.safeBalance],
        [isAr ? "قيمة مخزن الشريك" : "Warehouse Value (Cost)", single.whCostValue],
      ];
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(summaryRows), "Summary");

      const txRows = single.txs.map((t) => ({
        Date: t.date,
        Type: isAr ? TX_TYPE_META[t.type].ar : TX_TYPE_META[t.type].en,
        Amount: t.amount,
        Safe: t.safeName || "",
        Note: t.note || "",
      }));
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(txRows), "Transactions");
      XLSX.writeFile(wb, `partner_${single.partner.name.replace(/\s+/g, "_")}.xlsx`);
    } else {
      const rows = partnerStats.map((st) => ({
        Partner: st.partner.name,
        Phone: st.partner.phone || "",
        Email: st.partner.email || "",
        Percentage: st.partner.percentage,
        Capital: st.partner.capitalAmount,
        Deposits: st.deposits,
        ProfitShare: st.profitShare,
        Withdrawals: st.withdrawals,
        ProfitPayouts: st.profitPayouts,
        Safe: st.safe?.name || st.partner.safeName || "",
        SafeBalance: st.safeBalance,
        Warehouse: st.warehouse?.name || st.partner.warehouseName || "",
        WarehouseCostValue: st.whCostValue,
        NetBalance: st.netBalance,
      }));
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), "Partners");
      XLSX.writeFile(wb, `partners_report_${toDateInputValue(new Date())}.xlsx`);
    }
    flash("success", isAr ? "تم تصدير ملف Excel بنجاح" : "Excel exported successfully");
  };

  const pctOver = totals.allocatedPct > 100;
  const pctRemaining = Math.max(0, 100 - totals.allocatedPct);

  return (
    <div className="space-y-6" dir={isAr ? "rtl" : "ltr"}>
      {/* Header Row */}
      <div className="bg-white border border-slate-200 rounded-2xl p-4 sm:p-6 flex flex-col lg:flex-row lg:items-center justify-between gap-4">
        <div className="min-w-0">
          <h2 className="text-xl sm:text-2xl font-bold text-slate-900 flex items-center gap-2.5">
            <Users size={22} className="text-indigo-600 shrink-0" />
            <span>{isAr ? "إدارة الشركاء وحساباتهم" : "Partners & Share Management"}</span>
          </h2>
          <p className="text-xs sm:text-sm text-slate-500 mt-1 flex flex-wrap items-center gap-x-2 gap-y-0.5 tabular-nums">
            <span>
              {isAr ? `${partners.length} شريك` : `${partners.length} partners`}
            </span>
            <span aria-hidden="true">·</span>
            <span className={pctOver ? "text-rose-600 font-semibold" : ""}>
              {isAr
                ? `المخصص: ${totals.allocatedPct.toFixed(1)}%`
                : `Allocated: ${totals.allocatedPct.toFixed(1)}%`}
            </span>
            <span aria-hidden="true">·</span>
            <span>
              {pctOver
                ? isAr
                  ? `تجاوز بنسبة ${(totals.allocatedPct - 100).toFixed(1)}%`
                  : `Over by ${(totals.allocatedPct - 100).toFixed(1)}%`
                : isAr
                  ? `المتبقي: ${pctRemaining.toFixed(1)}%`
                  : `Remaining: ${pctRemaining.toFixed(1)}%`}
            </span>
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={openAllPartnersReport}
            disabled={partners.length === 0}
            className="min-h-[40px] px-4 py-2 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-slate-800 text-xs font-bold flex items-center gap-1.5 whitespace-nowrap shrink-0 transition-colors disabled:opacity-40"
          >
            <Printer size={15} />
            {isAr ? "تقرير / PDF / طباعة" : "Report / PDF / Print"}
          </button>

          <button
            type="button"
            onClick={() => handleExportExcel()}
            disabled={partners.length === 0}
            className="min-h-[40px] px-4 py-2 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-emerald-700 text-xs font-bold flex items-center gap-1.5 whitespace-nowrap shrink-0 transition-colors disabled:opacity-40"
          >
            <FileSpreadsheet size={15} />
            Excel
          </button>

          <button
            type="button"
            onClick={openAddPartnerModal}
            className="min-h-[40px] px-4 py-2 rounded-xl bg-slate-900 hover:bg-slate-800 text-white text-xs font-bold flex items-center gap-1.5 whitespace-nowrap shrink-0 transition-colors"
          >
            <Plus size={16} />
            {isAr ? "إضافة شريك جديد" : "Add Partner"}
          </button>
        </div>
      </div>

      {/* Inline Feedback Banner */}
      {feedback && (
        <div
          className={`px-4 py-3 rounded-xl text-xs font-semibold flex items-center justify-between gap-3 border ${
            feedback.type === "success"
              ? "bg-emerald-50 border-emerald-200 text-emerald-800"
              : "bg-rose-50 border-rose-200 text-rose-800"
          }`}
        >
          <div className="flex items-center gap-2">
            {feedback.type === "success" ? <CheckCircle2 size={16} /> : <AlertTriangle size={16} />}
            <span>{feedback.message}</span>
          </div>
          <button type="button" onClick={() => setFeedback(null)} className="p-1 opacity-70 hover:opacity-100">
            <X size={14} />
          </button>
        </div>
      )}

      {/* Allocation Over 100% Warning */}
      {pctOver && (
        <div className="px-4 py-3 rounded-xl bg-amber-50 border border-amber-200 text-amber-900 text-xs font-semibold flex items-center gap-2">
          <AlertTriangle size={16} className="shrink-0 text-amber-600" />
          <span>
            {isAr
              ? `تنبيه: مجموع نسب الشركاء النشطين (${totals.allocatedPct.toFixed(1)}%) يتجاوز 100%. يرجى مراجعة النسب لتكون حسابات الأرباح دقيقة.`
              : `Warning: Active partner shares total ${totals.allocatedPct.toFixed(1)}%, exceeding 100%. Please review percentages.`}
          </span>
        </div>
      )}

      {/* 4-Column Summary KPI Strip */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3 sm:gap-4">
        <div className="bg-white border border-slate-200 rounded-2xl p-4 sm:p-5">
          <p className="text-xs font-medium text-slate-500">
            {isAr ? "إجمالي رأس المال والإيداعات" : "Total Capital & Deposits"}
          </p>
          <p className="text-lg sm:text-xl font-bold text-slate-900 mt-1.5 font-mono tabular-nums truncate">
            {fmtNum(totals.totalCapital)}{" "}
            <span className="text-xs font-sans font-semibold text-slate-400">{curr}</span>
          </p>
        </div>

        <div className="bg-white border border-slate-200 rounded-2xl p-4 sm:p-5">
          <p className="text-xs font-medium text-slate-500">
            {isAr ? "صافي ربح الفترة (للتوزيع)" : "Period Net Profit"}
          </p>
          <p
            className={`text-lg sm:text-xl font-bold mt-1.5 font-mono tabular-nums truncate ${
              companyMetrics.netProfit >= 0 ? "text-emerald-700" : "text-rose-700"
            }`}
          >
            {fmtNum(companyMetrics.netProfit)}{" "}
            <span className="text-xs font-sans font-semibold text-slate-400">{curr}</span>
          </p>
        </div>

        <div className="bg-white border border-slate-200 rounded-2xl p-4 sm:p-5">
          <p className="text-xs font-medium text-slate-500">
            {isAr ? "أرصدة خزن الشركاء" : "Linked Partner Safes"}
          </p>
          <p className="text-lg sm:text-xl font-bold text-slate-900 mt-1.5 font-mono tabular-nums truncate">
            {fmtNum(totals.totalPartnerSafes)}{" "}
            <span className="text-xs font-sans font-semibold text-slate-400">{curr}</span>
          </p>
        </div>

        <div className="bg-white border border-slate-200 rounded-2xl p-4 sm:p-5">
          <p className="text-xs font-medium text-slate-500">
            {isAr ? "قيمة مخازن الشركاء (تكلفة)" : "Linked Warehouses Value"}
          </p>
          <p className="text-lg sm:text-xl font-bold text-slate-900 mt-1.5 font-mono tabular-nums truncate">
            {fmtNum(totals.totalWhValue)}{" "}
            <span className="text-xs font-sans font-semibold text-slate-400">{curr}</span>
          </p>
        </div>
      </div>

      {/* Filters Toolbar */}
      <div className="bg-white border border-slate-200 rounded-2xl p-3 sm:p-4 flex flex-col md:flex-row md:items-center justify-between gap-3">
        <div className="relative flex-1 min-w-0">
          <Search
            size={16}
            className={`absolute top-1/2 -translate-y-1/2 text-slate-400 ${isAr ? "right-3" : "left-3"}`}
          />
          <input
            type="text"
            value={searchTerm}
            onChange={(e) => setSearchTerm(e.target.value)}
            placeholder={
              isAr ? "ابحث باسم الشريك، الهاتف، الخزنة، أو المخزن..." : "Search partner, phone, safe, or warehouse..."
            }
            className={`w-full min-h-[40px] py-2 bg-slate-50 border border-slate-200 rounded-xl text-sm outline-none focus:bg-white focus:border-indigo-500 transition-colors ${
              isAr ? "pr-9 pl-3" : "pl-9 pr-3"
            }`}
          />
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="flex items-center p-1 bg-slate-100 rounded-xl">
            <button
              type="button"
              onClick={() => setAllTime(true)}
              className={`px-3 py-1.5 text-xs font-semibold rounded-lg whitespace-nowrap transition-colors ${
                allTime ? "bg-white text-slate-900 shadow-sm" : "text-slate-600 hover:text-slate-900"
              }`}
            >
              {isAr ? "كل الفترات" : "All Time"}
            </button>
            <button
              type="button"
              onClick={() => setAllTime(false)}
              className={`px-3 py-1.5 text-xs font-semibold rounded-lg whitespace-nowrap transition-colors ${
                !allTime ? "bg-white text-slate-900 shadow-sm" : "text-slate-600 hover:text-slate-900"
              }`}
            >
              {isAr ? "فترة محددة" : "Custom Range"}
            </button>
          </div>

          {!allTime && (
            <div className="flex flex-wrap items-center gap-2">
              <input
                type="date"
                value={startDate}
                onChange={(e) => setStartDate(e.target.value)}
                className="min-h-[38px] px-2.5 py-1.5 rounded-xl border border-slate-200 bg-slate-50 text-xs font-mono"
              />
              <span className="text-xs text-slate-400">—</span>
              <input
                type="date"
                value={endDate}
                onChange={(e) => setEndDate(e.target.value)}
                className="min-h-[38px] px-2.5 py-1.5 rounded-xl border border-slate-200 bg-slate-50 text-xs font-mono"
              />
            </div>
          )}
        </div>
      </div>

      {/* Partners Content */}
      {loading ? (
        <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-4">
          {[1, 2, 3].map((i) => (
            <div
              key={i}
              className="bg-white border border-slate-200 rounded-2xl p-5 h-56 animate-pulse"
            />
          ))}
        </div>
      ) : filteredStats.length === 0 ? (
        <div className="bg-white border border-slate-200 rounded-2xl p-10 text-center space-y-3">
          <div className="w-12 h-12 rounded-2xl bg-slate-100 text-slate-500 mx-auto flex items-center justify-center">
            <Users size={24} />
          </div>
          <h3 className="text-base font-bold text-slate-900">
            {partners.length === 0
              ? isAr
                ? "لا يوجد شركاء مسجلين بعد"
                : "No partners added yet"
              : isAr
                ? "لا توجد نتائج مطابقة للبحث"
                : "No matching partners found"}
          </h3>
          <p className="text-sm text-slate-500 max-w-md mx-auto">
            {isAr
              ? "أضف أول شريك وحدد نسبته ومبلغ رأس المال، ويمكنك إنشاء خزنة ومخزن مخصصين له لمتابعة الحسابات والتقارير والطباعة وإرسال الكشف مباشرة."
              : "Add your first partner with share percentage and capital, and assign a dedicated safe and warehouse to track accounts, PDFs, printing, and sharing."}
          </p>
          {partners.length === 0 && (
            <button
              type="button"
              onClick={openAddPartnerModal}
              className="mt-2 min-h-[42px] px-5 py-2.5 rounded-xl bg-slate-900 hover:bg-slate-800 text-white text-xs font-bold inline-flex items-center gap-2 transition-colors"
            >
              <Plus size={16} />
              {isAr ? "إضافة أول شريك" : "Add First Partner"}
            </button>
          )}
        </div>
      ) : (
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
          {filteredStats.map((st) => {
            const p = st.partner;
            const shareWidth = Math.max(0, Math.min(100, Number(p.percentage || 0)));
            return (
              <div
                key={p.id}
                className="bg-white border border-slate-200 rounded-2xl p-5 flex flex-col gap-4 hover:border-slate-300 transition-colors"
              >
                {/* Partner Top Row */}
                <div className="flex items-start justify-between gap-3">
                  <div className="min-w-0">
                    <h3 className="text-base sm:text-lg font-bold text-slate-900 truncate">
                      {p.name}
                    </h3>
                    <div className="text-xs text-slate-500 mt-0.5 flex flex-wrap items-center gap-x-2 gap-y-0.5">
                      <span
                        className={
                          p.status === "inactive" ? "text-amber-700 font-medium" : "text-emerald-700 font-medium"
                        }
                      >
                        {p.status === "inactive"
                          ? isAr
                            ? "غير نشط"
                            : "Inactive"
                          : isAr
                            ? "نشط"
                            : "Active"}
                      </span>
                      {p.phone && (
                        <>
                          <span aria-hidden="true">·</span>
                          <span className="font-mono" dir="ltr">
                            {p.phone}
                          </span>
                        </>
                      )}
                      {p.email && (
                        <>
                          <span aria-hidden="true">·</span>
                          <span className="truncate max-w-[180px]" dir="ltr">
                            {p.email}
                          </span>
                        </>
                      )}
                    </div>
                  </div>

                  <div className="text-end shrink-0">
                    <p className="text-xs text-slate-500">{isAr ? "النسبة" : "Share"}</p>
                    <p className="text-xl font-bold text-indigo-700 font-mono tabular-nums">
                      {p.percentage}%
                    </p>
                  </div>
                </div>

                {/* Slim hairline share bar */}
                <div className="h-1.5 w-full rounded-full bg-slate-100 overflow-hidden">
                  <div
                    className="h-full bg-indigo-600 rounded-full transition-all"
                    style={{ width: `${shareWidth}%` }}
                  />
                </div>

                {/* Key Numeric Rows */}
                <div className="grid grid-cols-2 sm:grid-cols-3 gap-x-4 gap-y-3 text-xs border-t border-b border-slate-100 py-3.5">
                  <div>
                    <p className="text-slate-500">{isAr ? "رأس المال + الإيداعات" : "Capital + Deposits"}</p>
                    <p className="font-bold text-slate-900 font-mono tabular-nums mt-0.5">
                      {fmtNum(p.capitalAmount + st.deposits)} {curr}
                    </p>
                  </div>
                  <div>
                    <p className="text-slate-500">{isAr ? "حصة الأرباح" : "Profit Share"}</p>
                    <p
                      className={`font-bold font-mono tabular-nums mt-0.5 ${
                        st.profitShare >= 0 ? "text-emerald-700" : "text-rose-700"
                      }`}
                    >
                      {fmtNum(st.profitShare)} {curr}
                    </p>
                  </div>
                  <div className="col-span-2 sm:col-span-1">
                    <p className="text-slate-500">{isAr ? "صافي الحساب المستحق" : "Net Account Balance"}</p>
                    <p
                      className={`font-bold font-mono tabular-nums mt-0.5 ${
                        st.netBalance >= 0 ? "text-indigo-700" : "text-rose-700"
                      }`}
                    >
                      {fmtNum(st.netBalance)} {curr}
                    </p>
                  </div>
                </div>

                {/* Linked Safe & Warehouse info (clean unboxed text rows) */}
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5 text-xs">
                  <div className="flex items-center justify-between gap-2 text-slate-600">
                    <span className="flex items-center gap-1.5 min-w-0">
                      <Wallet size={14} className="text-slate-400 shrink-0" />
                      <span className="truncate">
                        {st.safe?.name || p.safeName || (isAr ? "بدون خزنة" : "No safe linked")}
                      </span>
                    </span>
                    <span className="font-mono tabular-nums font-bold text-slate-900 shrink-0">
                      {st.safe ? `${fmtNum(st.safeBalance)} ${curr}` : "—"}
                    </span>
                  </div>

                  <div className="flex items-center justify-between gap-2 text-slate-600">
                    <span className="flex items-center gap-1.5 min-w-0">
                      <Warehouse size={14} className="text-slate-400 shrink-0" />
                      <span className="truncate">
                        {st.warehouse?.name || p.warehouseName || (isAr ? "بدون مخزن" : "No warehouse")}
                      </span>
                    </span>
                    <span className="font-mono tabular-nums font-bold text-slate-900 shrink-0">
                      {st.warehouse ? `${fmtNum(st.whCostValue)} ${curr}` : "—"}
                    </span>
                  </div>
                </div>

                {/* Action Bar (Touch-Friendly >= 40px, Always Visible) */}
                <div className="flex flex-wrap items-center gap-2 pt-1 mt-auto">
                  <button
                    type="button"
                    onClick={() => {
                      setSelectedPartnerId(p.id);
                      setDetailTab("ledger");
                    }}
                    className="min-h-[40px] px-3 py-1.5 rounded-xl bg-slate-900 hover:bg-slate-800 text-white text-xs font-bold flex items-center gap-1.5 whitespace-nowrap shrink-0 transition-colors"
                  >
                    <Eye size={14} />
                    {isAr ? "كشف الحساب" : "Statement"}
                  </button>

                  <button
                    type="button"
                    onClick={() => openTxModal(p, "capital_deposit")}
                    className="min-h-[40px] px-3 py-1.5 rounded-xl border border-slate-200 hover:bg-slate-50 text-slate-800 text-xs font-bold flex items-center gap-1.5 whitespace-nowrap shrink-0 transition-colors"
                  >
                    <Plus size={14} />
                    {isAr ? "حركة مالية" : "Transaction"}
                  </button>

                  <button
                    type="button"
                    onClick={() => openPartnerStatementReport(st, false)}
                    className="min-h-[40px] px-3 py-1.5 rounded-xl border border-slate-200 hover:bg-slate-50 text-slate-700 text-xs font-bold flex items-center gap-1.5 whitespace-nowrap shrink-0 transition-colors"
                    title={isAr ? "PDF / طباعة" : "PDF / Print"}
                  >
                    <FileDown size={14} />
                    PDF
                  </button>

                  <button
                    type="button"
                    onClick={() => openPartnerStatementReport(st, true)}
                    className="min-h-[40px] px-3 py-1.5 rounded-xl border border-emerald-200 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 text-xs font-bold flex items-center gap-1.5 whitespace-nowrap shrink-0 transition-colors"
                  >
                    <Send size={14} />
                    {isAr ? "إرسال" : "Send"}
                  </button>

                  <div className={`flex items-center gap-1 ${isAr ? "mr-auto" : "ml-auto"}`}>
                    <button
                      type="button"
                      onClick={() => openEditPartnerModal(p)}
                      className="min-w-[40px] min-h-[40px] rounded-xl border border-slate-200 hover:bg-slate-50 text-slate-600 flex items-center justify-center transition-colors"
                      aria-label={isAr ? "تعديل" : "Edit"}
                    >
                      <Edit2 size={15} />
                    </button>
                    <button
                      type="button"
                      onClick={() => setConfirmDelete({ kind: "partner", partner: p })}
                      className="min-w-[40px] min-h-[40px] rounded-xl border border-slate-200 hover:bg-rose-50 hover:border-rose-200 text-rose-600 flex items-center justify-center transition-colors"
                      aria-label={isAr ? "حذف" : "Delete"}
                    >
                      <Trash2 size={15} />
                    </button>
                  </div>
                </div>
              </div>
            );
          })}
        </div>
      )}

      {/* Detailed Comparison Table on Desktop/Tablet */}
      {filteredStats.length > 0 && (
        <div className="bg-white border border-slate-200 rounded-2xl overflow-hidden">
          <div className="px-4 sm:px-5 py-3.5 border-b border-slate-100 flex flex-wrap items-center justify-between gap-2">
            <h3 className="text-sm font-bold text-slate-900">
              {isAr ? "ملخص حصص وأرصدة جميع الشركاء" : "All Partners Summary Table"}
            </h3>
            <span className="text-xs text-slate-500">{periodLabel}</span>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-xs sm:text-sm border-collapse min-w-[720px]">
              <thead>
                <tr className="bg-slate-50 text-slate-600 border-b border-slate-200 text-xs">
                  <th className="py-3 px-4 text-start font-semibold">{isAr ? "الشريك" : "Partner"}</th>
                  <th className="py-3 px-3 text-center font-semibold">{isAr ? "النسبة" : "Share %"}</th>
                  <th className="py-3 px-3 text-end font-semibold">{isAr ? "رأس المال" : "Capital"}</th>
                  <th className="py-3 px-3 text-end font-semibold">{isAr ? "حصة الربح" : "Profit Share"}</th>
                  <th className="py-3 px-3 text-end font-semibold">{isAr ? "المسحوبات" : "Withdrawals"}</th>
                  <th className="py-3 px-3 text-end font-semibold">{isAr ? "رصيد الخزنة" : "Safe Balance"}</th>
                  <th className="py-3 px-3 text-end font-semibold">{isAr ? "قيمة المخزن" : "Warehouse"}</th>
                  <th className="py-3 px-4 text-end font-semibold">{isAr ? "الصافي المستحق" : "Net Balance"}</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {filteredStats.map((st) => (
                  <tr
                    key={st.partner.id}
                    onClick={() => {
                      setSelectedPartnerId(st.partner.id);
                      setDetailTab("ledger");
                    }}
                    className="hover:bg-slate-50 cursor-pointer transition-colors"
                  >
                    <td className="py-3 px-4 font-semibold text-slate-900 text-start">
                      {st.partner.name}
                    </td>
                    <td className="py-3 px-3 text-center font-mono tabular-nums font-semibold text-indigo-700">
                      {st.partner.percentage}%
                    </td>
                    <td className="py-3 px-3 text-end font-mono tabular-nums text-slate-700">
                      {fmtNum(st.partner.capitalAmount + st.deposits)}
                    </td>
                    <td
                      className={`py-3 px-3 text-end font-mono tabular-nums font-semibold ${
                        st.profitShare >= 0 ? "text-emerald-700" : "text-rose-700"
                      }`}
                    >
                      {fmtNum(st.profitShare)}
                    </td>
                    <td className="py-3 px-3 text-end font-mono tabular-nums text-rose-600">
                      {fmtNum(st.withdrawals + st.profitPayouts + st.partnerExpenses)}
                    </td>
                    <td className="py-3 px-3 text-end font-mono tabular-nums text-slate-700">
                      {st.safe ? fmtNum(st.safeBalance) : "—"}
                    </td>
                    <td className="py-3 px-3 text-end font-mono tabular-nums text-slate-700">
                      {st.warehouse ? fmtNum(st.whCostValue) : "—"}
                    </td>
                    <td
                      className={`py-3 px-4 text-end font-mono tabular-nums font-bold ${
                        st.netBalance >= 0 ? "text-slate-900" : "text-rose-700"
                      }`}
                    >
                      {fmtNum(st.netBalance)} {curr}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* ==================== Add / Edit Partner Modal ==================== */}
      {partnerModalOpen && (
        <div
          className="fixed inset-0 z-[110] bg-slate-950/60 backdrop-blur-sm flex items-center justify-center p-3 sm:p-4"
          dir={isAr ? "rtl" : "ltr"}
          onClick={(e) => {
            if (e.target === e.currentTarget && !savingPartner) setPartnerModalOpen(false);
          }}
        >
          <div className="bg-white rounded-2xl shadow-2xl w-full max-w-2xl max-h-[92dvh] flex flex-col overflow-hidden border border-slate-200">
            <div className="px-5 py-4 border-b border-slate-100 flex items-center justify-between shrink-0">
              <h3 className="text-lg font-bold text-slate-900">
                {editingPartner
                  ? isAr
                    ? "تعديل بيانات الشريك"
                    : "Edit Partner"
                  : isAr
                    ? "إضافة شريك جديد"
                    : "Add New Partner"}
              </h3>
              <button
                type="button"
                onClick={() => setPartnerModalOpen(false)}
                className="min-w-[40px] min-h-[40px] rounded-xl hover:bg-slate-100 flex items-center justify-center text-slate-500"
                aria-label={isAr ? "إغلاق" : "Close"}
              >
                <X size={20} />
              </button>
            </div>

            <form onSubmit={handleSavePartner} className="overflow-y-auto p-5 space-y-5 flex-1">
              {/* Basic Info */}
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                <div className="space-y-1.5 sm:col-span-2">
                  <label className="text-xs font-semibold text-slate-700">
                    {isAr ? "اسم الشريك *" : "Partner Name *"}
                  </label>
                  <input
                    required
                    maxLength={150}
                    value={formName}
                    onChange={(e) => setFormName(e.target.value)}
                    placeholder={isAr ? "الاسم الكامل للشريك" : "Full partner name"}
                    className="w-full min-h-[42px] px-3.5 py-2 rounded-xl border border-slate-200 bg-slate-50 focus:bg-white focus:border-indigo-500 outline-none text-sm font-medium"
                  />
                </div>

                <div className="space-y-1.5">
                  <label className="text-xs font-semibold text-slate-700 flex items-center gap-1">
                    <Percent size={13} />
                    {isAr ? "نسبة الشريك من الأرباح (%) *" : "Share Percentage (%) *"}
                  </label>
                  <input
                    type="number"
                    step="0.01"
                    min="0"
                    max="100"
                    required
                    value={formPercentage}
                    onChange={(e) => setFormPercentage(e.target.value)}
                    placeholder="25"
                    className="w-full min-h-[42px] px-3.5 py-2 rounded-xl border border-slate-200 bg-slate-50 focus:bg-white focus:border-indigo-500 outline-none text-sm font-mono"
                  />
                  <p className="text-[11px] text-slate-500">
                    {isAr
                      ? `المتبقي المتاح من 100%: ${(
                          100 -
                          partners
                            .filter((x) => x.id !== editingPartner?.id && x.status !== "inactive")
                            .reduce((s, x) => s + Number(x.percentage || 0), 0)
                        ).toFixed(1)}%`
                      : `Available out of 100%: ${(
                          100 -
                          partners
                            .filter((x) => x.id !== editingPartner?.id && x.status !== "inactive")
                            .reduce((s, x) => s + Number(x.percentage || 0), 0)
                        ).toFixed(1)}%`}
                  </p>
                </div>

                <div className="space-y-1.5">
                  <label className="text-xs font-semibold text-slate-700">
                    {isAr ? `مبلغ رأس المال / الحصة (${curr}) *` : `Capital Amount (${curr}) *`}
                  </label>
                  <input
                    type="number"
                    step="0.01"
                    min="0"
                    required
                    value={formCapital}
                    onChange={(e) => setFormCapital(e.target.value)}
                    placeholder="100000"
                    className="w-full min-h-[42px] px-3.5 py-2 rounded-xl border border-slate-200 bg-slate-50 focus:bg-white focus:border-indigo-500 outline-none text-sm font-mono"
                  />
                </div>

                <div className="space-y-1.5">
                  <label className="text-xs font-semibold text-slate-700 flex items-center gap-1">
                    <Phone size={13} />
                    {isAr ? "رقم الهاتف / واتساب" : "Phone / WhatsApp"}
                  </label>
                  <input
                    type="tel"
                    dir="ltr"
                    maxLength={40}
                    value={formPhone}
                    onChange={(e) => setFormPhone(e.target.value)}
                    placeholder="01xxxxxxxxx"
                    className="w-full min-h-[42px] px-3.5 py-2 rounded-xl border border-slate-200 bg-slate-50 focus:bg-white focus:border-indigo-500 outline-none text-sm font-mono"
                  />
                </div>

                <div className="space-y-1.5">
                  <label className="text-xs font-semibold text-slate-700 flex items-center gap-1">
                    <Mail size={13} />
                    {isAr ? "البريد الإلكتروني" : "Email"}
                  </label>
                  <input
                    type="email"
                    dir="ltr"
                    maxLength={150}
                    value={formEmail}
                    onChange={(e) => setFormEmail(e.target.value)}
                    placeholder="partner@example.com"
                    className="w-full min-h-[42px] px-3.5 py-2 rounded-xl border border-slate-200 bg-slate-50 focus:bg-white focus:border-indigo-500 outline-none text-sm"
                  />
                </div>

                <div className="space-y-1.5 sm:col-span-2">
                  <label className="text-xs font-semibold text-slate-700">
                    {isAr ? "حالة الشريك" : "Status"}
                  </label>
                  <div className="grid grid-cols-2 gap-2 p-1 bg-slate-100 rounded-xl w-full sm:w-64">
                    <button
                      type="button"
                      onClick={() => setFormStatus("active")}
                      className={`py-2 text-xs font-semibold rounded-lg transition-colors ${
                        formStatus === "active"
                          ? "bg-white text-emerald-700 shadow-sm"
                          : "text-slate-600"
                      }`}
                    >
                      {isAr ? "نشط" : "Active"}
                    </button>
                    <button
                      type="button"
                      onClick={() => setFormStatus("inactive")}
                      className={`py-2 text-xs font-semibold rounded-lg transition-colors ${
                        formStatus === "inactive"
                          ? "bg-white text-amber-700 shadow-sm"
                          : "text-slate-600"
                      }`}
                    >
                      {isAr ? "غير نشط" : "Inactive"}
                    </button>
                  </div>
                </div>
              </div>

              {/* Dedicated Safe Assignment */}
              <div className="pt-4 border-t border-slate-100 space-y-3">
                <label className="text-xs font-bold text-slate-900 flex items-center gap-1.5">
                  <Wallet size={15} className="text-slate-600" />
                  {isAr ? "خزنة الشريك المخصصة" : "Partner Dedicated Safe"}
                </label>
                <div className="grid grid-cols-3 gap-1.5 p-1 bg-slate-100 rounded-xl">
                  <button
                    type="button"
                    onClick={() => setSafeMode("new")}
                    className={`py-2 px-2 text-xs font-semibold rounded-lg transition-colors ${
                      safeMode === "new" ? "bg-white text-slate-900 shadow-sm" : "text-slate-600"
                    }`}
                  >
                    {isAr ? "إنشاء جديدة" : "Create New"}
                  </button>
                  <button
                    type="button"
                    onClick={() => setSafeMode("existing")}
                    className={`py-2 px-2 text-xs font-semibold rounded-lg transition-colors ${
                      safeMode === "existing" ? "bg-white text-slate-900 shadow-sm" : "text-slate-600"
                    }`}
                  >
                    {isAr ? "اختيار موجودة" : "Link Existing"}
                  </button>
                  <button
                    type="button"
                    onClick={() => setSafeMode("none")}
                    className={`py-2 px-2 text-xs font-semibold rounded-lg transition-colors ${
                      safeMode === "none" ? "bg-white text-slate-900 shadow-sm" : "text-slate-600"
                    }`}
                  >
                    {isAr ? "بدون خزنة" : "None"}
                  </button>
                </div>

                {safeMode === "new" && (
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <input
                      value={newSafeName}
                      onChange={(e) => setNewSafeName(e.target.value)}
                      placeholder={
                        formName.trim()
                          ? isAr
                            ? `خزنة الشريك - ${formName.trim()}`
                            : `Partner Safe - ${formName.trim()}`
                          : isAr
                            ? "اسم الخزنة الجديدة"
                            : "New safe name"
                      }
                      className="min-h-[40px] px-3 py-2 rounded-xl border border-slate-200 bg-slate-50 text-xs focus:bg-white outline-none"
                    />
                    <input
                      type="number"
                      step="0.01"
                      value={newSafeBalance}
                      onChange={(e) => setNewSafeBalance(e.target.value)}
                      placeholder={isAr ? "الرصيد الافتتاحي للخزنة" : "Opening balance"}
                      className="min-h-[40px] px-3 py-2 rounded-xl border border-slate-200 bg-slate-50 text-xs font-mono focus:bg-white outline-none"
                    />
                  </div>
                )}

                {safeMode === "existing" && (
                  <select
                    value={formSafeId}
                    onChange={(e) => setFormSafeId(e.target.value)}
                    className="w-full min-h-[40px] px-3 py-2 rounded-xl border border-slate-200 bg-slate-50 text-xs font-medium outline-none"
                  >
                    <option value="">{isAr ? "اختر خزنة..." : "Select safe..."}</option>
                    {safes.map((s) => (
                      <option key={s.id} value={s.id}>
                        {s.name} ({fmtNum(s.balance || 0)} {s.currency || curr})
                      </option>
                    ))}
                  </select>
                )}
              </div>

              {/* Dedicated Warehouse Assignment */}
              <div className="pt-4 border-t border-slate-100 space-y-3">
                <label className="text-xs font-bold text-slate-900 flex items-center gap-1.5">
                  <Warehouse size={15} className="text-slate-600" />
                  {isAr ? "مخزن الشريك المخصص" : "Partner Dedicated Warehouse"}
                </label>
                <div className="grid grid-cols-3 gap-1.5 p-1 bg-slate-100 rounded-xl">
                  <button
                    type="button"
                    onClick={() => setWhMode("new")}
                    className={`py-2 px-2 text-xs font-semibold rounded-lg transition-colors ${
                      whMode === "new" ? "bg-white text-slate-900 shadow-sm" : "text-slate-600"
                    }`}
                  >
                    {isAr ? "إنشاء جديد" : "Create New"}
                  </button>
                  <button
                    type="button"
                    onClick={() => setWhMode("existing")}
                    className={`py-2 px-2 text-xs font-semibold rounded-lg transition-colors ${
                      whMode === "existing" ? "bg-white text-slate-900 shadow-sm" : "text-slate-600"
                    }`}
                  >
                    {isAr ? "اختيار موجود" : "Link Existing"}
                  </button>
                  <button
                    type="button"
                    onClick={() => setWhMode("none")}
                    className={`py-2 px-2 text-xs font-semibold rounded-lg transition-colors ${
                      whMode === "none" ? "bg-white text-slate-900 shadow-sm" : "text-slate-600"
                    }`}
                  >
                    {isAr ? "بدون مخزن" : "None"}
                  </button>
                </div>

                {whMode === "new" && (
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <input
                      value={newWhName}
                      onChange={(e) => setNewWhName(e.target.value)}
                      placeholder={
                        formName.trim()
                          ? isAr
                            ? `مخزن الشريك - ${formName.trim()}`
                            : `Partner Warehouse - ${formName.trim()}`
                          : isAr
                            ? "اسم المخزن الجديد"
                            : "New warehouse name"
                      }
                      className="min-h-[40px] px-3 py-2 rounded-xl border border-slate-200 bg-slate-50 text-xs focus:bg-white outline-none"
                    />
                    <input
                      value={newWhLocation}
                      onChange={(e) => setNewWhLocation(e.target.value)}
                      placeholder={isAr ? "موقع / عنوان المخزن (اختياري)" : "Location (optional)"}
                      className="min-h-[40px] px-3 py-2 rounded-xl border border-slate-200 bg-slate-50 text-xs focus:bg-white outline-none"
                    />
                  </div>
                )}

                {whMode === "existing" && (
                  <select
                    value={formWhId}
                    onChange={(e) => setFormWhId(e.target.value)}
                    className="w-full min-h-[40px] px-3 py-2 rounded-xl border border-slate-200 bg-slate-50 text-xs font-medium outline-none"
                  >
                    <option value="">{isAr ? "اختر مخزن..." : "Select warehouse..."}</option>
                    {warehouses.map((w) => (
                      <option key={w.id} value={w.id}>
                        {w.name} {w.location ? `(${w.location})` : ""}
                      </option>
                    ))}
                  </select>
                )}
              </div>

              {/* Notes */}
              <div className="space-y-1.5">
                <label className="text-xs font-semibold text-slate-700">
                  {isAr ? "ملاحظات اتفاق الشراكة" : "Agreement Notes"}
                </label>
                <textarea
                  rows={2}
                  maxLength={1000}
                  value={formNotes}
                  onChange={(e) => setFormNotes(e.target.value)}
                  className="w-full px-3.5 py-2 rounded-xl border border-slate-200 bg-slate-50 focus:bg-white focus:border-indigo-500 outline-none text-xs resize-none"
                  placeholder={isAr ? "أي تفاصيل إضافية حول الاتفاق أو طريقة التسوية..." : "Optional notes on share agreement..."}
                />
              </div>

              <div className="flex items-center justify-end gap-2 pt-3 border-t border-slate-100">
                <button
                  type="button"
                  onClick={() => setPartnerModalOpen(false)}
                  className="min-h-[42px] px-4 py-2 rounded-xl border border-slate-200 text-xs font-bold text-slate-700 hover:bg-slate-50"
                >
                  {isAr ? "إلغاء" : "Cancel"}
                </button>
                <button
                  type="submit"
                  disabled={savingPartner}
                  className="min-h-[42px] px-6 py-2 rounded-xl bg-slate-900 hover:bg-slate-800 text-white text-xs font-bold disabled:opacity-50"
                >
                  {savingPartner
                    ? isAr
                      ? "جاري الحفظ..."
                      : "Saving..."
                    : editingPartner
                      ? isAr
                        ? "حفظ التعديلات"
                        : "Save Changes"
                      : isAr
                        ? "إضافة الشريك"
                        : "Create Partner"}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* ==================== Add Financial Movement Modal ==================== */}
      {txModalOpen && txPartner && (
        <div
          className="fixed inset-0 z-[115] bg-slate-950/60 backdrop-blur-sm flex items-center justify-center p-3 sm:p-4"
          dir={isAr ? "rtl" : "ltr"}
          onClick={(e) => {
            if (e.target === e.currentTarget && !savingTx) setTxModalOpen(false);
          }}
        >
          <div className="bg-white rounded-2xl shadow-2xl w-full max-w-lg max-h-[92dvh] flex flex-col overflow-hidden border border-slate-200">
            <div className="px-5 py-4 border-b border-slate-100 flex items-center justify-between shrink-0">
              <div>
                <h3 className="text-base font-bold text-slate-900">
                  {isAr ? "تسجيل حركة مالية للشريك" : "Record Partner Transaction"}
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">{txPartner.name}</p>
              </div>
              <button
                type="button"
                onClick={() => setTxModalOpen(false)}
                className="min-w-[40px] min-h-[40px] rounded-xl hover:bg-slate-100 flex items-center justify-center text-slate-500"
              >
                <X size={20} />
              </button>
            </div>

            <form onSubmit={handleSaveTx} className="overflow-y-auto p-5 space-y-4">
              <div className="space-y-1.5">
                <label className="text-xs font-semibold text-slate-700">
                  {isAr ? "نوع الحركة" : "Transaction Type"}
                </label>
                <select
                  value={txType}
                  onChange={(e) => setTxType(e.target.value as PartnerTxType)}
                  className="w-full min-h-[42px] px-3 py-2 rounded-xl border border-slate-200 bg-slate-50 text-sm font-medium outline-none"
                >
                  {(Object.keys(TX_TYPE_META) as PartnerTxType[]).map((key) => (
                    <option key={key} value={key}>
                      {isAr ? TX_TYPE_META[key].ar : TX_TYPE_META[key].en} (
                      {TX_TYPE_META[key].accountSign > 0
                        ? isAr
                          ? "له / إضافة للحساب"
                          : "+ Credit"
                        : isAr
                          ? "عليه / خصم من الحساب"
                          : "- Debit"}
                      )
                    </option>
                  ))}
                </select>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div className="space-y-1.5">
                  <label className="text-xs font-semibold text-slate-700">
                    {isAr ? `المبلغ (${curr}) *` : `Amount (${curr}) *`}
                  </label>
                  <input
                    type="number"
                    step="0.01"
                    min="0.01"
                    required
                    value={txAmount}
                    onChange={(e) => setTxAmount(e.target.value)}
                    placeholder="0.00"
                    className="w-full min-h-[42px] px-3.5 py-2 rounded-xl border border-slate-200 bg-slate-50 focus:bg-white outline-none text-sm font-mono font-bold"
                  />
                </div>
                <div className="space-y-1.5">
                  <label className="text-xs font-semibold text-slate-700">
                    {isAr ? "التاريخ *" : "Date *"}
                  </label>
                  <input
                    type="date"
                    required
                    value={txDate}
                    onChange={(e) => setTxDate(e.target.value)}
                    className="w-full min-h-[42px] px-3.5 py-2 rounded-xl border border-slate-200 bg-slate-50 focus:bg-white outline-none text-sm font-mono"
                  />
                </div>
              </div>

              <div className="space-y-1.5">
                <label className="text-xs font-semibold text-slate-700">
                  {isAr ? "الخزنة المرتبطة بالحركة" : "Safe"}
                </label>
                <select
                  value={txSafeId}
                  onChange={(e) => setTxSafeId(e.target.value)}
                  className="w-full min-h-[42px] px-3 py-2 rounded-xl border border-slate-200 bg-slate-50 text-xs font-medium outline-none"
                >
                  <option value="">{isAr ? "بدون خزنة" : "No safe"}</option>
                  {safes.map((s) => (
                    <option key={s.id} value={s.id}>
                      {s.name} ({fmtNum(s.balance || 0)} {s.currency || curr})
                    </option>
                  ))}
                </select>
                {txSafeId && (
                  <label className="flex items-center gap-2 text-xs text-slate-600 pt-1 cursor-pointer select-none">
                    <input
                      type="checkbox"
                      checked={txSyncSafe}
                      onChange={(e) => setTxSyncSafe(e.target.checked)}
                      className="rounded border-slate-300"
                    />
                    <span>
                      {isAr
                        ? `تحديث رصيد الخزنة تلقائياً (${TX_TYPE_META[txType].safeSign > 0 ? "إيداع +" : "سحب -"})`
                        : `Auto-update safe balance (${TX_TYPE_META[txType].safeSign > 0 ? "Deposit +" : "Withdraw -"})`}
                    </span>
                  </label>
                )}
              </div>

              <div className="space-y-1.5">
                <label className="text-xs font-semibold text-slate-700">
                  {isAr ? "ملاحظات" : "Note"}
                </label>
                <input
                  maxLength={500}
                  value={txNote}
                  onChange={(e) => setTxNote(e.target.value)}
                  placeholder={isAr ? "بيان الحركة أو رقم الإيصال..." : "Description or reference..."}
                  className="w-full min-h-[42px] px-3.5 py-2 rounded-xl border border-slate-200 bg-slate-50 focus:bg-white outline-none text-xs"
                />
              </div>

              <div className="flex items-center justify-end gap-2 pt-3 border-t border-slate-100">
                <button
                  type="button"
                  onClick={() => setTxModalOpen(false)}
                  className="min-h-[42px] px-4 py-2 rounded-xl border border-slate-200 text-xs font-bold text-slate-700 hover:bg-slate-50"
                >
                  {isAr ? "إلغاء" : "Cancel"}
                </button>
                <button
                  type="submit"
                  disabled={savingTx}
                  className="min-h-[42px] px-5 py-2 rounded-xl bg-slate-900 hover:bg-slate-800 text-white text-xs font-bold disabled:opacity-50"
                >
                  {savingTx
                    ? isAr
                      ? "جاري التسجيل..."
                      : "Saving..."
                    : isAr
                      ? "حفظ الحركة"
                      : "Save Transaction"}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* ==================== Partner Detail / Statement Modal ==================== */}
      {selectedStat && (
        <div
          className="fixed inset-0 z-[105] bg-slate-950/65 backdrop-blur-sm flex items-center justify-center p-2 sm:p-4"
          dir={isAr ? "rtl" : "ltr"}
          onClick={(e) => {
            if (e.target === e.currentTarget) setSelectedPartnerId(null);
          }}
        >
          <div className="bg-white rounded-2xl shadow-2xl w-full max-w-5xl max-h-[93dvh] flex flex-col overflow-hidden border border-slate-200">
            {/* Modal Header */}
            <div className="px-4 sm:px-6 py-4 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3 shrink-0">
              <div className="min-w-0">
                <div className="flex items-center gap-2">
                  <h3 className="text-lg sm:text-xl font-bold text-slate-900 truncate">
                    {selectedStat.partner.name}
                  </h3>
                  <span className="text-sm font-mono font-bold text-indigo-700">
                    {selectedStat.partner.percentage}%
                  </span>
                </div>
                <p className="text-xs text-slate-500 mt-0.5 flex flex-wrap items-center gap-x-2">
                  <span>{periodLabel}</span>
                  {selectedStat.safe && (
                    <>
                      <span aria-hidden="true">·</span>
                      <span>
                        {isAr ? "خزنة:" : "Safe:"} {selectedStat.safe.name}
                      </span>
                    </>
                  )}
                  {selectedStat.warehouse && (
                    <>
                      <span aria-hidden="true">·</span>
                      <span>
                        {isAr ? "مخزن:" : "Warehouse:"} {selectedStat.warehouse.name}
                      </span>
                    </>
                  )}
                </p>
              </div>

              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => openTxModal(selectedStat.partner, "capital_deposit")}
                  className="min-h-[38px] px-3 py-1.5 rounded-xl bg-slate-900 hover:bg-slate-800 text-white text-xs font-bold flex items-center gap-1.5 whitespace-nowrap"
                >
                  <Plus size={14} />
                  {isAr ? "إضافة حركة" : "Add Movement"}
                </button>
                <button
                  type="button"
                  onClick={() =>
                    detailTab === "ledger"
                      ? openPartnerStatementReport(selectedStat, false)
                      : openPartnerAssetsReport(selectedStat, false)
                  }
                  className="min-h-[38px] px-3 py-1.5 rounded-xl border border-slate-200 hover:bg-slate-50 text-slate-800 text-xs font-bold flex items-center gap-1.5 whitespace-nowrap"
                >
                  <Printer size={14} />
                  {isAr ? "طباعة / PDF" : "Print / PDF"}
                </button>
                <button
                  type="button"
                  onClick={() =>
                    detailTab === "ledger"
                      ? openPartnerStatementReport(selectedStat, true)
                      : openPartnerAssetsReport(selectedStat, true)
                  }
                  className="min-h-[38px] px-3 py-1.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold flex items-center gap-1.5 whitespace-nowrap"
                >
                  <Send size={14} />
                  {isAr ? "إرسال للشريك" : "Send to Partner"}
                </button>
                <button
                  type="button"
                  onClick={() => handleExportExcel(selectedStat)}
                  className="min-h-[38px] px-3 py-1.5 rounded-xl border border-slate-200 hover:bg-slate-50 text-emerald-700 text-xs font-bold flex items-center gap-1.5 whitespace-nowrap"
                >
                  <FileSpreadsheet size={14} />
                  Excel
                </button>
                <button
                  type="button"
                  onClick={() => setSelectedPartnerId(null)}
                  className="min-w-[38px] min-h-[38px] rounded-xl hover:bg-slate-100 flex items-center justify-center text-slate-500"
                  aria-label={isAr ? "إغلاق" : "Close"}
                >
                  <X size={20} />
                </button>
              </div>
            </div>

            {/* Sub-tabs */}
            <div className="px-4 sm:px-6 py-2.5 bg-slate-50 border-b border-slate-200 flex items-center gap-2 shrink-0">
              <div className="flex items-center p-1 bg-slate-200/70 rounded-xl">
                <button
                  type="button"
                  onClick={() => setDetailTab("ledger")}
                  className={`px-3.5 py-1.5 rounded-lg text-xs font-semibold whitespace-nowrap transition-colors ${
                    detailTab === "ledger"
                      ? "bg-white text-slate-900 shadow-sm"
                      : "text-slate-600 hover:text-slate-900"
                  }`}
                >
                  {isAr ? "كشف الحساب والحركات" : "Account & Ledger"}
                </button>
                <button
                  type="button"
                  onClick={() => setDetailTab("assets")}
                  className={`px-3.5 py-1.5 rounded-lg text-xs font-semibold whitespace-nowrap transition-colors ${
                    detailTab === "assets"
                      ? "bg-white text-slate-900 shadow-sm"
                      : "text-slate-600 hover:text-slate-900"
                  }`}
                >
                  {isAr ? "خزنة ومخزن الشريك" : "Safe & Warehouse"}
                </button>
              </div>
            </div>

            {/* Scrollable Body */}
            <div className="overflow-y-auto flex-1 p-4 sm:p-6 space-y-5">
              {detailTab === "ledger" ? (
                <>
                  {/* Breakdown Strip */}
                  <div className="grid grid-cols-2 md:grid-cols-4 gap-3">
                    <div className="p-3.5 rounded-xl bg-slate-50 border border-slate-200">
                      <p className="text-[11px] text-slate-500">
                        {isAr ? "رأس المال + الإيداعات" : "Capital + Deposits"}
                      </p>
                      <p className="text-sm sm:text-base font-bold font-mono tabular-nums text-slate-900 mt-1">
                        {fmtMoney(selectedStat.partner.capitalAmount + selectedStat.deposits)}
                      </p>
                    </div>
                    <div className="p-3.5 rounded-xl bg-slate-50 border border-slate-200">
                      <p className="text-[11px] text-slate-500 flex items-center gap-1">
                        <TrendingUp size={12} />
                        {isAr ? "حصة الشريك من الربح" : "Profit Share"}
                      </p>
                      <p
                        className={`text-sm sm:text-base font-bold font-mono tabular-nums mt-1 ${
                          selectedStat.profitShare >= 0 ? "text-emerald-700" : "text-rose-700"
                        }`}
                      >
                        {fmtMoney(selectedStat.profitShare)}
                      </p>
                    </div>
                    <div className="p-3.5 rounded-xl bg-slate-50 border border-slate-200">
                      <p className="text-[11px] text-slate-500">
                        {isAr ? "إجمالي المسحوبات والصرف" : "Withdrawals & Payouts"}
                      </p>
                      <p className="text-sm sm:text-base font-bold font-mono tabular-nums text-rose-700 mt-1">
                        {fmtMoney(
                          selectedStat.withdrawals +
                            selectedStat.profitPayouts +
                            selectedStat.loanRepayments +
                            selectedStat.partnerExpenses
                        )}
                      </p>
                    </div>
                    <div className="p-3.5 rounded-xl bg-indigo-50 border border-indigo-200">
                      <p className="text-[11px] text-indigo-700 font-semibold">
                        {isAr ? "صافي الرصيد المستحق" : "Net Partner Balance"}
                      </p>
                      <p className="text-sm sm:text-base font-bold font-mono tabular-nums text-indigo-900 mt-1">
                        {fmtMoney(selectedStat.netBalance)}
                      </p>
                    </div>
                  </div>

                  {/* Movements Ledger Table */}
                  <div className="border border-slate-200 rounded-xl overflow-hidden">
                    <div className="px-4 py-3 bg-slate-50 border-b border-slate-200 flex items-center justify-between">
                      <h4 className="text-xs font-bold text-slate-800">
                        {isAr ? `سجل الحركات المالية (${selectedStat.txs.length})` : `Financial Movements (${selectedStat.txs.length})`}
                      </h4>
                      <span className="text-[11px] text-slate-500">{periodLabel}</span>
                    </div>
                    <div className="overflow-x-auto">
                      <table className="w-full text-xs sm:text-sm min-w-[600px]">
                        <thead>
                          <tr className="border-b border-slate-200 text-slate-500 text-xs">
                            <th className="py-2.5 px-4 text-start font-semibold">{isAr ? "التاريخ" : "Date"}</th>
                            <th className="py-2.5 px-3 text-start font-semibold">{isAr ? "نوع الحركة" : "Type"}</th>
                            <th className="py-2.5 px-3 text-start font-semibold">{isAr ? "الخزنة" : "Safe"}</th>
                            <th className="py-2.5 px-3 text-end font-semibold">{isAr ? "المبلغ" : "Amount"}</th>
                            <th className="py-2.5 px-3 text-start font-semibold">{isAr ? "ملاحظات" : "Note"}</th>
                            <th className="py-2.5 px-3 text-center w-12"></th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                          {selectedStat.txs.length === 0 ? (
                            <tr>
                              <td colSpan={6} className="py-8 text-center text-slate-400 text-xs">
                                {isAr
                                  ? "لا توجد حركات مسجلة لهذا الشريك في هذه الفترة"
                                  : "No movements recorded in this period"}
                              </td>
                            </tr>
                          ) : (
                            selectedStat.txs.map((tx) => {
                              const meta = TX_TYPE_META[tx.type];
                              const isCredit = meta.accountSign > 0;
                              return (
                                <tr key={tx.id} className="hover:bg-slate-50">
                                  <td className="py-2.5 px-4 font-mono tabular-nums text-slate-600">
                                    {tx.date}
                                  </td>
                                  <td className={`py-2.5 px-3 font-semibold ${meta.color}`}>
                                    <span className="inline-flex items-center gap-1">
                                      {isCredit ? <ArrowDownLeft size={13} /> : <ArrowUpRight size={13} />}
                                      {isAr ? meta.ar : meta.en}
                                    </span>
                                  </td>
                                  <td className="py-2.5 px-3 text-slate-600">
                                    {tx.safeName || (tx.safeId ? safesById[tx.safeId]?.name : "—") || "—"}
                                  </td>
                                  <td
                                    className={`py-2.5 px-3 text-end font-mono tabular-nums font-bold ${
                                      isCredit ? "text-emerald-700" : "text-rose-700"
                                    }`}
                                  >
                                    {isCredit ? "+" : "-"}
                                    {fmtMoney(tx.amount)}
                                  </td>
                                  <td className="py-2.5 px-3 text-slate-500 text-xs">
                                    {tx.note || "—"}
                                  </td>
                                  <td className="py-2.5 px-3 text-center">
                                    <button
                                      type="button"
                                      onClick={() => setConfirmDelete({ kind: "tx", tx })}
                                      className="min-w-[34px] min-h-[34px] rounded-lg hover:bg-rose-50 text-rose-600 inline-flex items-center justify-center"
                                      aria-label={isAr ? "حذف الحركة" : "Delete"}
                                    >
                                      <Trash2 size={14} />
                                    </button>
                                  </td>
                                </tr>
                              );
                            })
                          )}
                        </tbody>
                      </table>
                    </div>
                  </div>
                </>
              ) : (
                <div className="space-y-5">
                  {/* Dedicated Safe & Warehouse Overview */}
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                    <div className="p-4 rounded-xl border border-slate-200 bg-slate-50 space-y-2">
                      <div className="flex items-center justify-between">
                        <span className="text-xs font-semibold text-slate-600 flex items-center gap-1.5">
                          <Wallet size={15} />
                          {isAr ? "خزنة الشريك" : "Partner Safe"}
                        </span>
                        <button
                          type="button"
                          onClick={() => openEditPartnerModal(selectedStat.partner)}
                          className="text-xs font-semibold text-indigo-600 hover:underline"
                        >
                          {isAr ? "تغيير / ربط" : "Change"}
                        </button>
                      </div>
                      <p className="text-base font-bold text-slate-900">
                        {selectedStat.safe?.name ||
                          selectedStat.partner.safeName ||
                          (isAr ? "لم يتم ربط خزنة بعد" : "No safe linked yet")}
                      </p>
                      <p className="text-xl font-bold font-mono tabular-nums text-emerald-700">
                        {selectedStat.safe ? fmtMoney(selectedStat.safeBalance) : "—"}
                      </p>
                    </div>

                    <div className="p-4 rounded-xl border border-slate-200 bg-slate-50 space-y-2">
                      <div className="flex items-center justify-between">
                        <span className="text-xs font-semibold text-slate-600 flex items-center gap-1.5">
                          <Warehouse size={15} />
                          {isAr ? "مخزن الشريك" : "Partner Warehouse"}
                        </span>
                        <button
                          type="button"
                          onClick={() => openEditPartnerModal(selectedStat.partner)}
                          className="text-xs font-semibold text-indigo-600 hover:underline"
                        >
                          {isAr ? "تغيير / ربط" : "Change"}
                        </button>
                      </div>
                      <p className="text-base font-bold text-slate-900">
                        {selectedStat.warehouse?.name ||
                          selectedStat.partner.warehouseName ||
                          (isAr ? "لم يتم ربط مخزن بعد" : "No warehouse linked yet")}
                      </p>
                      <p className="text-xs text-slate-600 tabular-nums">
                        {isAr
                          ? `${selectedStat.whProducts.length} صنف · إجمالي كميات: ${selectedStat.whQty} · تكلفة: ${fmtMoney(selectedStat.whCostValue)}`
                          : `${selectedStat.whProducts.length} items · Qty: ${selectedStat.whQty} · Cost: ${fmtMoney(selectedStat.whCostValue)}`}
                      </p>
                    </div>
                  </div>

                  {/* Warehouse Products Table */}
                  <div className="border border-slate-200 rounded-xl overflow-hidden">
                    <div className="px-4 py-3 bg-slate-50 border-b border-slate-200 flex items-center justify-between">
                      <h4 className="text-xs font-bold text-slate-800 flex items-center gap-1.5">
                        <Package size={14} />
                        {isAr ? "الأصناف الموجودة في مخزن الشريك" : "Products in Partner Warehouse"}
                      </h4>
                      <span className="text-xs font-mono tabular-nums font-semibold text-slate-700">
                        {isAr ? "قيمة البيع:" : "Retail:"} {fmtMoney(selectedStat.whRetailValue)}
                      </span>
                    </div>
                    <div className="overflow-x-auto">
                      <table className="w-full text-xs sm:text-sm min-w-[560px]">
                        <thead>
                          <tr className="border-b border-slate-200 text-slate-500 text-xs">
                            <th className="py-2.5 px-4 text-start font-semibold">{isAr ? "الصنف" : "Product"}</th>
                            <th className="py-2.5 px-3 text-center font-semibold">{isAr ? "الكمية" : "Qty"}</th>
                            <th className="py-2.5 px-3 text-end font-semibold">{isAr ? "سعر الشراء" : "Cost"}</th>
                            <th className="py-2.5 px-3 text-end font-semibold">{isAr ? "سعر البيع" : "Price"}</th>
                            <th className="py-2.5 px-4 text-end font-semibold">{isAr ? "إجمالي التكلفة" : "Total Cost"}</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                          {selectedStat.whProducts.length === 0 ? (
                            <tr>
                              <td colSpan={5} className="py-8 text-center text-slate-400 text-xs">
                                {selectedStat.warehouse
                                  ? isAr
                                    ? "لا توجد أصناف مضافة داخل هذا المخزن حالياً"
                                    : "No products currently in this warehouse"
                                  : isAr
                                    ? "قم بربط أو إنشاء مخزن للشريك لعرض جرد الأصناف"
                                    : "Link or create a warehouse for this partner to view inventory"}
                              </td>
                            </tr>
                          ) : (
                            selectedStat.whProducts.map((prod) => (
                              <tr key={prod.id} className="hover:bg-slate-50">
                                <td className="py-2.5 px-4 font-semibold text-slate-900">
                                  {prod.name}
                                </td>
                                <td className="py-2.5 px-3 text-center font-mono tabular-nums">
                                  {Number(prod.quantity || 0)}
                                </td>
                                <td className="py-2.5 px-3 text-end font-mono tabular-nums text-slate-600">
                                  {fmtNum(prod.purchasePrice || 0)}
                                </td>
                                <td className="py-2.5 px-3 text-end font-mono tabular-nums text-slate-600">
                                  {fmtNum(prod.sellingPrice || 0)}
                                </td>
                                <td className="py-2.5 px-4 text-end font-mono tabular-nums font-bold text-slate-900">
                                  {fmtMoney(
                                    Number(prod.quantity || 0) * Number(prod.purchasePrice || 0)
                                  )}
                                </td>
                              </tr>
                            ))
                          )}
                        </tbody>
                      </table>
                    </div>
                  </div>
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* ==================== Confirm Delete Modal ==================== */}
      {confirmDelete && (
        <div
          className="fixed inset-0 z-[130] bg-slate-950/60 backdrop-blur-sm flex items-center justify-center p-4"
          dir={isAr ? "rtl" : "ltr"}
        >
          <div className="bg-white rounded-2xl shadow-2xl max-w-md w-full p-6 space-y-4 border border-slate-200">
            <div className="flex items-start gap-3">
              <div className="w-10 h-10 rounded-xl bg-rose-50 text-rose-600 flex items-center justify-center shrink-0">
                <AlertTriangle size={20} />
              </div>
              <div>
                <h3 className="text-base font-bold text-slate-900">
                  {confirmDelete.kind === "partner"
                    ? isAr
                      ? "تأكيد حذف الشريك"
                      : "Confirm Delete Partner"
                    : isAr
                      ? "تأكيد حذف الحركة المالية"
                      : "Confirm Delete Transaction"}
                </h3>
                <p className="text-xs text-slate-600 mt-1">
                  {confirmDelete.kind === "partner"
                    ? isAr
                      ? `سيتم حذف الشريك "${confirmDelete.partner.name}" من قائمة الشركاء. لن يتم حذف الخزنة أو المخزن المرتبطين به.`
                      : `Partner "${confirmDelete.partner.name}" will be removed. The linked safe and warehouse will remain intact.`
                    : isAr
                      ? `سيتم حذف الحركة بقيمة ${fmtMoney(confirmDelete.tx.amount)}${confirmDelete.tx.syncWithSafe ? " وعكس تأثيرها على رصيد الخزنة." : "."}`
                      : `Transaction of ${fmtMoney(confirmDelete.tx.amount)} will be deleted${confirmDelete.tx.syncWithSafe ? " and reversed from the safe." : "."}`}
                </p>
              </div>
            </div>

            <div className="flex items-center justify-end gap-2 pt-2">
              <button
                type="button"
                disabled={deleting}
                onClick={() => setConfirmDelete(null)}
                className="min-h-[40px] px-4 py-2 rounded-xl border border-slate-200 text-xs font-bold text-slate-700 hover:bg-slate-50"
              >
                {isAr ? "إلغاء" : "Cancel"}
              </button>
              <button
                type="button"
                disabled={deleting}
                onClick={handleConfirmDeleteAction}
                className="min-h-[40px] px-4 py-2 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-xs font-bold disabled:opacity-50"
              >
                {deleting
                  ? isAr
                    ? "جاري الحذف..."
                    : "Deleting..."
                  : isAr
                    ? "تأكيد الحذف"
                    : "Delete"}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ==================== Unified PDF / Print / Send Modal ==================== */}
      <DocumentPreviewModal
        isOpen={previewOpen}
        onClose={() => setPreviewOpen(false)}
        lang={lang}
        currency={curr}
        company={company}
        mode="report"
        report={previewReport}
        initialFormat="a4"
        initialShowSend={previewInitialSend}
        sendButtonLabel={isAr ? "إرسال للشريك" : "Send to Partner"}
        recipientLabel={isAr ? "الشريك" : "Partner"}
        recipientPhone={previewRecipient.phone}
        recipientEmail={previewRecipient.email}
        recipientPlaceholderEmail="partner@example.com"
        shareHint={
          isAr
            ? "تم تحميل ملف PDF ونسخ ملخص تقرير الشريك — يمكنك إرفاقه وإرساله للشريك مباشرة"
            : "PDF downloaded & partner report summary copied — ready to attach and send to partner"
        }
      />
    </div>
  );
};
