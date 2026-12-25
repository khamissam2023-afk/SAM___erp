import React, { useEffect, useMemo, useRef, useState } from "react";
import {
  addDoc,
  collection,
  deleteDoc,
  doc,
  increment,
  onSnapshot,
  orderBy,
  query,
  serverTimestamp,
  updateDoc,
  writeBatch,
} from "firebase/firestore";
import {
  BookOpen,
  Building2,
  Wallet,
  CreditCard,
  Plus,
  ArrowDown,
  ArrowUp,
  ArrowLeftRight,
  Edit2,
  Trash2,
  Printer,
  CheckCircle2,
  AlertTriangle,
  Sparkles,
  TrendingUp,
  TrendingDown,
  X,
  RefreshCw,
} from "lucide-react";
import { Card } from "@/components/ui/card";
import { db } from "../lib/firebase";
import { ErpExcelSheet, type ExcelColumn, type ExcelSheetTab } from "./ErpExcelSheet";

interface FinancialAccountsSectionProps {
  lang: "ar" | "en";
  currency?: string;
  companyName?: string;
  onError?: (err: unknown, path: string) => void;
}

interface FinAccount {
  id: string;
  name: string;
  type: "cash" | "bank" | "other";
  balance: number;
  initialBalance?: number;
  currency?: string;
  createdAt?: any;
  updatedAt?: any;
}

interface FinTransaction {
  id: string;
  type: "receipt" | "payment" | "transfer";
  amount: number;
  accountId: string;
  toAccountId?: string | null;
  description?: string;
  date?: string;
  createdAt?: any;
}

interface UnifiedCashflowRow {
  id: string;
  date: string;
  sortTs: number;
  source: "voucher" | "sale" | "purchase" | "expense" | "customer_payment" | "supplier_payment";
  direction: "in" | "out" | "transfer";
  reference: string;
  accountLabel: string;
  party: string;
  description: string;
  inAmount: number;
  outAmount: number;
}

function getTodayStr(): string {
  return new Date().toISOString().split("T")[0];
}

function toDateString(val: any): string {
  if (!val) return getTodayStr();
  if (typeof val === "string") return val.slice(0, 10);
  if (val?.toDate) return val.toDate().toISOString().slice(0, 10);
  return getTodayStr();
}

function toTimestamp(val: any, fallbackDate?: string): number {
  if (val?.toDate) return val.toDate().getTime();
  if (fallbackDate) {
    const parsed = Date.parse(fallbackDate);
    if (!Number.isNaN(parsed)) return parsed;
  }
  return 0;
}

export const FinancialAccountsSection: React.FC<FinancialAccountsSectionProps> = ({
  lang,
  currency,
  companyName,
  onError,
}) => {
  const isAr = lang === "ar";
  const curr = currency || "EGP";

  const [accounts, setAccounts] = useState<FinAccount[]>([]);
  const [transactions, setTransactions] = useState<FinTransaction[]>([]);
  const [safes, setSafes] = useState<any[]>([]);
  const [sales, setSales] = useState<any[]>([]);
  const [purchases, setPurchases] = useState<any[]>([]);
  const [expenses, setExpenses] = useState<any[]>([]);
  const [customerPayments, setCustomerPayments] = useState<any[]>([]);
  const [supplierPayments, setSupplierPayments] = useState<any[]>([]);

  const [activeTab, setActiveTab] = useState<
    "overview" | "accounts_excel" | "vouchers_excel" | "cashflow_excel"
  >("overview");

  const [feedback, setFeedback] = useState<{ type: "success" | "error"; text: string } | null>(
    null
  );
  const [initializing, setInitializing] = useState(false);

  // Account Create / Edit Modal
  const [showAccModal, setShowAccModal] = useState(false);
  const [editingAccId, setEditingAccId] = useState<string | null>(null);
  const [accName, setAccName] = useState("");
  const [accType, setAccType] = useState<"cash" | "bank" | "other">("cash");
  const [accBalance, setAccBalance] = useState("0");
  const [savingAcc, setSavingAcc] = useState(false);

  // Voucher Modal
  const [showVoucherModal, setShowVoucherModal] = useState(false);
  const [voucherType, setVoucherType] = useState<"receipt" | "payment" | "transfer">("receipt");
  const [voucherAccountId, setVoucherAccountId] = useState("");
  const [voucherToAccountId, setVoucherToAccountId] = useState("");
  const [voucherAmount, setVoucherAmount] = useState("");
  const [voucherDate, setVoucherDate] = useState(getTodayStr());
  const [voucherDesc, setVoucherDesc] = useState("");
  const [savingVoucher, setSavingVoucher] = useState(false);

  // Delete Confirmations
  const [confirmDeleteAcc, setConfirmDeleteAcc] = useState<FinAccount | null>(null);
  const [confirmDeleteTx, setConfirmDeleteTx] = useState<FinTransaction | null>(null);
  const [deleting, setDeleting] = useState(false);

  const printFrameRef = useRef<HTMLIFrameElement>(null);

  useEffect(() => {
    const unsubAcc = onSnapshot(
      collection(db, "fin_accounts"),
      (snap) => {
        const list = snap.docs.map((d) => ({ id: d.id, ...(d.data() as any) })) as FinAccount[];
        setAccounts(list);
      },
      (err) => onError?.(err, "fin_accounts")
    );

    const unsubTx = onSnapshot(
      query(collection(db, "fin_transactions"), orderBy("createdAt", "desc")),
      (snap) => {
        setTransactions(
          snap.docs.map((d) => ({ id: d.id, ...(d.data() as any) })) as FinTransaction[]
        );
      },
      (err) => onError?.(err, "fin_transactions")
    );

    const unsubSafes = onSnapshot(collection(db, "safes"), (snap) => {
      setSafes(snap.docs.map((d) => ({ id: d.id, ...d.data() })));
    });

    const unsubSales = onSnapshot(collection(db, "sales"), (snap) => {
      setSales(snap.docs.map((d) => ({ id: d.id, ...d.data() })));
    });

    const unsubPurchases = onSnapshot(collection(db, "purchases"), (snap) => {
      setPurchases(snap.docs.map((d) => ({ id: d.id, ...d.data() })));
    });

    const unsubExpenses = onSnapshot(collection(db, "expenses"), (snap) => {
      setExpenses(snap.docs.map((d) => ({ id: d.id, ...d.data() })));
    });

    const unsubCustPay = onSnapshot(collection(db, "customerPayments"), (snap) => {
      setCustomerPayments(snap.docs.map((d) => ({ id: d.id, ...d.data() })));
    });

    const unsubSuppPay = onSnapshot(collection(db, "supplierPayments"), (snap) => {
      setSupplierPayments(snap.docs.map((d) => ({ id: d.id, ...d.data() })));
    });

    return () => {
      unsubAcc();
      unsubTx();
      unsubSafes();
      unsubSales();
      unsubPurchases();
      unsubExpenses();
      unsubCustPay();
      unsubSuppPay();
    };
  }, []);

  const accountMap = useMemo(() => {
    const map = new Map<string, FinAccount>();
    for (const acc of accounts) map.set(acc.id, acc);
    return map;
  }, [accounts]);

  // Metrics
  const totalLiquidity = useMemo(
    () => accounts.reduce((s, a) => s + Number(a.balance || 0), 0),
    [accounts]
  );
  const cashLiquidity = useMemo(
    () => accounts.filter((a) => a.type === "cash").reduce((s, a) => s + Number(a.balance || 0), 0),
    [accounts]
  );
  const bankLiquidity = useMemo(
    () =>
      accounts
        .filter((a) => a.type === "bank" || a.type === "other")
        .reduce((s, a) => s + Number(a.balance || 0), 0),
    [accounts]
  );

  const operationalSummary = useMemo(() => {
    const salesIn = sales
      .filter((s) => s.status !== "returned")
      .reduce((sum, s) => sum + Number(s.paidAmount ?? s.total ?? 0), 0);
    const custIn = customerPayments.reduce((sum, p) => sum + Number(p.amount || 0), 0);
    const voucherIn = transactions
      .filter((t) => t.type === "receipt")
      .reduce((sum, t) => sum + Number(t.amount || 0), 0);

    const purchasesOut = purchases
      .filter((p) => p.status !== "returned")
      .reduce((sum, p) => sum + Number(p.paidAmount ?? p.total ?? p.amount ?? 0), 0);
    const suppOut = supplierPayments.reduce((sum, p) => sum + Number(p.amount || 0), 0);
    const expensesOut = expenses.reduce((sum, e) => sum + Number(e.amount || 0), 0);
    const voucherOut = transactions
      .filter((t) => t.type === "payment")
      .reduce((sum, t) => sum + Number(t.amount || 0), 0);

    const totalIn = salesIn + custIn + voucherIn;
    const totalOut = purchasesOut + suppOut + expensesOut + voucherOut;
    return {
      salesIn,
      custIn,
      voucherIn,
      purchasesOut,
      suppOut,
      expensesOut,
      voucherOut,
      totalIn,
      totalOut,
      netFlow: totalIn - totalOut,
    };
  }, [sales, purchases, expenses, customerPayments, supplierPayments, transactions]);

  // Unified Cashflow Ledger Rows
  const unifiedCashflow = useMemo<UnifiedCashflowRow[]>(() => {
    const rows: UnifiedCashflowRow[] = [];

    for (const tx of transactions) {
      const fromName = accountMap.get(tx.accountId)?.name || "---";
      const toName = tx.toAccountId ? accountMap.get(tx.toAccountId)?.name || "---" : "";
      const amt = Number(tx.amount || 0);
      rows.push({
        id: `tx-${tx.id}`,
        date: toDateString(tx.date || tx.createdAt),
        sortTs: toTimestamp(tx.createdAt, tx.date),
        source: "voucher",
        direction: tx.type === "receipt" ? "in" : tx.type === "payment" ? "out" : "transfer",
        reference:
          tx.type === "receipt"
            ? isAr
              ? "سند قبض"
              : "Receipt"
            : tx.type === "payment"
              ? isAr
                ? "سند صرف"
                : "Payment"
              : isAr
                ? "تحويل داخلي"
                : "Transfer",
        accountLabel: tx.type === "transfer" ? `${fromName} ← ${toName}` : fromName,
        party: isAr ? "حركة مالية مباشرة" : "Direct Voucher",
        description: tx.description || "---",
        inAmount: tx.type === "receipt" ? amt : 0,
        outAmount: tx.type === "payment" ? amt : 0,
      });
    }

    for (const s of sales) {
      if (s.status === "returned") continue;
      const paid = Number(s.paidAmount ?? s.total ?? 0);
      if (paid <= 0) continue;
      rows.push({
        id: `sale-${s.id}`,
        date: toDateString(s.createdAt),
        sortTs: toTimestamp(s.createdAt),
        source: "sale",
        direction: "in",
        reference: s.invoiceNo || `INV-${s.id.slice(0, 5)}`,
        accountLabel: s.safeId || s.paymentMethod || (isAr ? "نقدي" : "Cash"),
        party: s.customerName || (isAr ? "عميل نقدي" : "Walk-in"),
        description: isAr ? "تحصيل فاتورة مبيعات" : "Sales Invoice Collection",
        inAmount: paid,
        outAmount: 0,
      });
    }

    for (const p of purchases) {
      if (p.status === "returned") continue;
      const paid = Number(p.paidAmount ?? p.total ?? p.amount ?? 0);
      if (paid <= 0) continue;
      rows.push({
        id: `pur-${p.id}`,
        date: toDateString(p.createdAt),
        sortTs: toTimestamp(p.createdAt),
        source: "purchase",
        direction: "out",
        reference: p.orderNo || `PUR-${p.id.slice(0, 5)}`,
        accountLabel: p.safeId || (isAr ? "الخزينة" : "Safe"),
        party: p.supplierName || (isAr ? "مورد" : "Supplier"),
        description: isAr ? "سداد فاتورة مشتريات" : "Purchase Invoice Payment",
        inAmount: 0,
        outAmount: paid,
      });
    }

    for (const e of expenses) {
      const amt = Number(e.amount || 0);
      if (amt <= 0) continue;
      rows.push({
        id: `exp-${e.id}`,
        date: toDateString(e.date || e.createdAt),
        sortTs: toTimestamp(e.createdAt, e.date),
        source: "expense",
        direction: "out",
        reference: e.category || (isAr ? "مصروف" : "Expense"),
        accountLabel: isAr ? "المصروفات" : "Expenses",
        party: e.category || "---",
        description: e.description || e.category || "---",
        inAmount: 0,
        outAmount: amt,
      });
    }

    for (const cp of customerPayments) {
      const amt = Number(cp.amount || 0);
      if (amt <= 0) continue;
      rows.push({
        id: `cp-${cp.id}`,
        date: toDateString(cp.date || cp.createdAt),
        sortTs: toTimestamp(cp.createdAt, cp.date),
        source: "customer_payment",
        direction: "in",
        reference: isAr ? "تحصيل عميل" : "Customer Pay",
        accountLabel: cp.paymentMethod || (isAr ? "نقدي" : "Cash"),
        party: cp.customerName || cp.customerId || "---",
        description: cp.note || (isAr ? "دفعة سداد من عميل" : "Customer payment"),
        inAmount: amt,
        outAmount: 0,
      });
    }

    for (const sp of supplierPayments) {
      const amt = Number(sp.amount || 0);
      if (amt <= 0) continue;
      rows.push({
        id: `sp-${sp.id}`,
        date: toDateString(sp.date || sp.createdAt),
        sortTs: toTimestamp(sp.createdAt, sp.date),
        source: "supplier_payment",
        direction: "out",
        reference: isAr ? "سداد مورد" : "Supplier Pay",
        accountLabel: sp.paymentMethod || (isAr ? "نقدي" : "Cash"),
        party: sp.supplierName || sp.supplierId || "---",
        description: sp.note || (isAr ? "دفعة سداد لمورد" : "Supplier payment"),
        inAmount: 0,
        outAmount: amt,
      });
    }

    return rows.sort((a, b) => b.sortTs - a.sortTs);
  }, [transactions, sales, purchases, expenses, customerPayments, supplierPayments, accountMap, isAr]);

  // Initialize Default Accounts (or import Safes)
  const handleActivateDefaultAccounts = async () => {
    setInitializing(true);
    setFeedback(null);
    try {
      const existingNames = new Set(accounts.map((a) => a.name.trim().toLowerCase()));
      const defaults: Array<{ name: string; type: "cash" | "bank" | "other"; balance: number }> = [
        { name: isAr ? "الخزينة الرئيسية" : "Main Cash Register", type: "cash", balance: 0 },
        { name: isAr ? "الحساب البنكي الرئيسي" : "Main Bank Account", type: "bank", balance: 0 },
        {
          name: isAr ? "فودافون كاش / انستا باي" : "Vodafone Cash / InstaPay",
          type: "other",
          balance: 0,
        },
      ];

      // Also include any existing safes not yet in fin_accounts
      for (const sf of safes) {
        if (sf.name && !defaults.some((d) => d.name === sf.name)) {
          defaults.push({
            name: String(sf.name),
            type: "cash",
            balance: Number(sf.balance || 0),
          });
        }
      }

      let addedCount = 0;
      for (const item of defaults) {
        if (existingNames.has(item.name.trim().toLowerCase())) continue;
        await addDoc(collection(db, "fin_accounts"), {
          name: item.name,
          type: item.type,
          balance: item.balance,
          initialBalance: item.balance,
          currency: curr,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
        addedCount++;
      }

      setFeedback({
        type: "success",
        text:
          addedCount > 0
            ? isAr
              ? `تم تفعيل وإنشاء ${addedCount} حساب مالي افتراضي بنجاح`
              : `Activated ${addedCount} default financial accounts`
            : isAr
              ? "الحسابات الافتراضية مفعّلة وموجودة بالفعل"
              : "Default financial accounts are already active",
      });
    } catch (err: any) {
      setFeedback({
        type: "error",
        text: err?.message || (isAr ? "تعذر تفعيل الحسابات" : "Failed to activate accounts"),
      });
      onError?.(err, "fin_accounts");
    } finally {
      setInitializing(false);
    }
  };

  // Open Create / Edit Account Modal
  const openCreateAccount = () => {
    setEditingAccId(null);
    setAccName("");
    setAccType("cash");
    setAccBalance("0");
    setShowAccModal(true);
  };

  const openEditAccount = (acc: FinAccount) => {
    setEditingAccId(acc.id);
    setAccName(acc.name || "");
    setAccType(acc.type || "cash");
    setAccBalance(String(acc.balance ?? 0));
    setShowAccModal(true);
  };

  const handleSaveAccount = async (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = accName.trim();
    if (!trimmed) {
      setFeedback({
        type: "error",
        text: isAr ? "يرجى إدخال اسم الحساب المالي" : "Please enter an account name",
      });
      return;
    }
    const bal = parseFloat(accBalance) || 0;
    setSavingAcc(true);
    setFeedback(null);
    try {
      if (editingAccId) {
        await updateDoc(doc(db, "fin_accounts", editingAccId), {
          name: trimmed,
          type: accType,
          balance: bal,
          currency: curr,
          updatedAt: serverTimestamp(),
        });
        setFeedback({
          type: "success",
          text: isAr ? `تم تحديث الحساب "${trimmed}" بنجاح` : `Updated account "${trimmed}"`,
        });
      } else {
        await addDoc(collection(db, "fin_accounts"), {
          name: trimmed,
          type: accType,
          balance: bal,
          initialBalance: bal,
          currency: curr,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
        setFeedback({
          type: "success",
          text: isAr ? `تم إضافة الحساب "${trimmed}" بنجاح` : `Added account "${trimmed}"`,
        });
      }
      setShowAccModal(false);
    } catch (err: any) {
      setFeedback({
        type: "error",
        text: err?.message || (isAr ? "تعذر حفظ الحساب المالي" : "Failed to save account"),
      });
      onError?.(err, "fin_accounts");
    } finally {
      setSavingAcc(false);
    }
  };

  // Delete Account
  const handleDeleteAccount = async () => {
    if (!confirmDeleteAcc) return;
    setDeleting(true);
    setFeedback(null);
    try {
      await deleteDoc(doc(db, "fin_accounts", confirmDeleteAcc.id));
      setFeedback({
        type: "success",
        text: isAr
          ? `تم حذف الحساب "${confirmDeleteAcc.name}" بنجاح`
          : `Account "${confirmDeleteAcc.name}" deleted`,
      });
      setConfirmDeleteAcc(null);
    } catch (err: any) {
      setFeedback({
        type: "error",
        text: err?.message || (isAr ? "تعذر حذف الحساب" : "Failed to delete account"),
      });
      onError?.(err, `fin_accounts/${confirmDeleteAcc.id}`);
    } finally {
      setDeleting(false);
    }
  };

  // Open Voucher Modal
  const openVoucher = (type: "receipt" | "payment" | "transfer", defaultAccId?: string) => {
    setVoucherType(type);
    const firstId = defaultAccId || accounts[0]?.id || "";
    const secondId = accounts.find((a) => a.id !== firstId)?.id || "";
    setVoucherAccountId(firstId);
    setVoucherToAccountId(type === "transfer" ? secondId : "");
    setVoucherAmount("");
    setVoucherDate(getTodayStr());
    setVoucherDesc("");
    setShowVoucherModal(true);
  };

  // Execute Voucher (Receipt / Payment / Transfer)
  const handleExecuteVoucher = async (e: React.FormEvent) => {
    e.preventDefault();
    const amt = parseFloat(voucherAmount);
    if (!voucherAccountId || !amt || amt <= 0) {
      setFeedback({
        type: "error",
        text: isAr ? "يرجى اختيار الحساب وإدخال مبلغ صحيح أكبر من صفر" : "Select an account and enter amount > 0",
      });
      return;
    }
    if (voucherType === "transfer") {
      if (!voucherToAccountId) {
        setFeedback({
          type: "error",
          text: isAr ? "يرجى اختيار الحساب المحوّل إليه" : "Please select destination account",
        });
        return;
      }
      if (voucherToAccountId === voucherAccountId) {
        setFeedback({
          type: "error",
          text: isAr ? "لا يمكن التحويل لنفس الحساب" : "Source and destination cannot be the same",
        });
        return;
      }
    }

    setSavingVoucher(true);
    setFeedback(null);
    try {
      const batch = writeBatch(db);
      const txRef = doc(collection(db, "fin_transactions"));
      batch.set(txRef, {
        type: voucherType,
        amount: amt,
        accountId: voucherAccountId,
        toAccountId: voucherType === "transfer" ? voucherToAccountId : null,
        description:
          voucherDesc.trim() ||
          (voucherType === "receipt"
            ? isAr
              ? "سند قبض نقدي"
              : "Cash Receipt"
            : voucherType === "payment"
              ? isAr
                ? "سند صرف نقدي"
                : "Cash Payment"
              : isAr
                ? "تحويل بين الحسابات"
                : "Internal Transfer"),
        date: voucherDate || getTodayStr(),
        createdAt: serverTimestamp(),
      });

      const fromRef = doc(db, "fin_accounts", voucherAccountId);
      if (voucherType === "receipt") {
        batch.update(fromRef, { balance: increment(amt), updatedAt: serverTimestamp() });
      } else if (voucherType === "payment") {
        batch.update(fromRef, { balance: increment(-amt), updatedAt: serverTimestamp() });
      } else if (voucherType === "transfer") {
        const toRef = doc(db, "fin_accounts", voucherToAccountId);
        batch.update(fromRef, { balance: increment(-amt), updatedAt: serverTimestamp() });
        batch.update(toRef, { balance: increment(amt), updatedAt: serverTimestamp() });
      }

      await batch.commit();
      setShowVoucherModal(false);
      setFeedback({
        type: "success",
        text: isAr
          ? "تم تنفيذ السند وتحديث أرصدة الحسابات تلقائياً"
          : "Voucher recorded and account balances updated",
      });
    } catch (err: any) {
      setFeedback({
        type: "error",
        text: err?.message || (isAr ? "تعذر تسجيل السند المالي" : "Failed to save voucher"),
      });
      onError?.(err, "fin_transactions");
    } finally {
      setSavingVoucher(false);
    }
  };

  // Delete & Reverse Voucher
  const handleReverseDeleteTx = async () => {
    if (!confirmDeleteTx) return;
    setDeleting(true);
    setFeedback(null);
    try {
      const batch = writeBatch(db);
      const tx = confirmDeleteTx;
      const amt = Number(tx.amount || 0);

      batch.delete(doc(db, "fin_transactions", tx.id));

      // Reverse account balance impact if accounts still exist
      if (tx.accountId && accountMap.has(tx.accountId)) {
        const fromRef = doc(db, "fin_accounts", tx.accountId);
        if (tx.type === "receipt") {
          batch.update(fromRef, { balance: increment(-amt), updatedAt: serverTimestamp() });
        } else if (tx.type === "payment") {
          batch.update(fromRef, { balance: increment(amt), updatedAt: serverTimestamp() });
        } else if (tx.type === "transfer") {
          batch.update(fromRef, { balance: increment(amt), updatedAt: serverTimestamp() });
        }
      }
      if (tx.type === "transfer" && tx.toAccountId && accountMap.has(tx.toAccountId)) {
        const toRef = doc(db, "fin_accounts", tx.toAccountId);
        batch.update(toRef, { balance: increment(-amt), updatedAt: serverTimestamp() });
      }

      await batch.commit();
      setConfirmDeleteTx(null);
      setFeedback({
        type: "success",
        text: isAr
          ? "تم إلغاء السند وعكس أثره على رصيد الحساب بنجاح"
          : "Voucher deleted and balance impact reversed",
      });
    } catch (err: any) {
      setFeedback({
        type: "error",
        text: err?.message || (isAr ? "تعذر حذف السند" : "Failed to delete voucher"),
      });
      onError?.(err, `fin_transactions/${confirmDeleteTx.id}`);
    } finally {
      setDeleting(false);
    }
  };

  // Print Single Voucher Receipt via Hidden Iframe
  const printVoucher = (tx: FinTransaction) => {
    const frame = printFrameRef.current;
    if (!frame) return;
    const fromName = accountMap.get(tx.accountId)?.name || "---";
    const toName = tx.toAccountId ? accountMap.get(tx.toAccountId)?.name || "---" : "";
    const title =
      tx.type === "receipt"
        ? isAr
          ? "سند قبض مالي"
          : "Receipt Voucher"
        : tx.type === "payment"
          ? isAr
            ? "سند صرف مالي"
            : "Payment Voucher"
          : isAr
            ? "إشعار تحويل داخلي"
            : "Internal Transfer";

    const html = `<!DOCTYPE html>
<html dir="${isAr ? "rtl" : "ltr"}" lang="${lang}">
<head>
  <meta charset="utf-8" />
  <title>${title}</title>
  <style>
    @page { size: A5 landscape; margin: 12mm; }
    body { font-family: Tahoma, Arial, sans-serif; color: #0f172a; margin: 0; }
    .box { border: 2px solid #107c41; border-radius: 12px; padding: 20px; }
    .top { display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid #e2e8f0; padding-bottom: 12px; margin-bottom: 16px; }
    .top h1 { margin: 0; font-size: 20px; color: #107c41; }
    .amt { font-size: 26px; font-weight: 900; background: #ecfdf5; border: 1px solid #a7f3d0; padding: 10px 18px; border-radius: 10px; color: #065f46; }
    .grid { display: grid; grid-template-columns: 1fr 1fr; gap: 12px; font-size: 13px; margin-bottom: 18px; }
    .row { background: #f8fafc; padding: 10px 12px; border-radius: 8px; border: 1px solid #e2e8f0; }
    .lbl { font-size: 11px; color: #64748b; display: block; margin-bottom: 4px; }
    .val { font-weight: 700; }
    .sigs { display: flex; justify-content: space-between; margin-top: 32px; padding-top: 12px; border-top: 1px dashed #cbd5e1; font-size: 12px; color: #475569; }
  </style>
</head>
<body>
  <div class="box">
    <div class="top">
      <div>
        <div style="font-size:12px;color:#64748b;font-weight:700;">${companyName || "SAM ERP"}</div>
        <h1>${title}</h1>
      </div>
      <div class="amt">${Number(tx.amount || 0).toLocaleString()} ${curr}</div>
    </div>
    <div class="grid">
      <div class="row"><span class="lbl">${isAr ? "التاريخ" : "Date"}</span><span class="val">${toDateString(tx.date || tx.createdAt)}</span></div>
      <div class="row"><span class="lbl">${isAr ? "رقم السند" : "Voucher #"}</span><span class="val">${tx.id.slice(0, 8).toUpperCase()}</span></div>
      <div class="row"><span class="lbl">${tx.type === "transfer" ? (isAr ? "من حساب" : "From Account") : isAr ? "الحساب" : "Account"}</span><span class="val">${fromName}</span></div>
      ${
        tx.type === "transfer"
          ? `<div class="row"><span class="lbl">${isAr ? "إلى حساب" : "To Account"}</span><span class="val">${toName}</span></div>`
          : `<div class="row"><span class="lbl">${isAr ? "البيان / الوصف" : "Description"}</span><span class="val">${tx.description || "---"}</span></div>`
      }
    </div>
    ${
      tx.type === "transfer"
        ? `<div class="row" style="margin-bottom:14px;"><span class="lbl">${isAr ? "البيان" : "Description"}</span><span class="val">${tx.description || "---"}</span></div>`
        : ""
    }
    <div class="sigs">
      <span>${isAr ? "توقيع المحاسب: _______________" : "Accountant: _______________"}</span>
      <span>${isAr ? "توقيع المستلم: _______________" : "Receiver: _______________"}</span>
    </div>
  </div>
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
    }, 300);
  };

  // Excel Columns: Financial Accounts
  const accountTypeLabel = (t: string) => {
    if (t === "cash") return isAr ? "خزينة / نقدي" : "Cash";
    if (t === "bank") return isAr ? "حساب بنكي" : "Bank";
    return isAr ? "محفظة / أخرى" : "Wallet / Other";
  };

  const accountColumns: ExcelColumn<FinAccount>[] = [
    {
      id: "name",
      headerAr: "اسم الحساب",
      headerEn: "Account Name",
      width: "min-w-[180px]",
      editable: true,
      editType: "text",
      exportValue: (r) => r.name || "",
      render: (r) => <span className="font-black text-slate-900">{r.name}</span>,
    },
    {
      id: "type",
      headerAr: "نوع الحساب",
      headerEn: "Type",
      width: "min-w-[130px]",
      editable: true,
      editType: "select",
      editOptions: [
        { value: "cash", label: isAr ? "خزينة / نقدي" : "Cash" },
        { value: "bank", label: isAr ? "حساب بنكي" : "Bank" },
        { value: "other", label: isAr ? "محفظة / أخرى" : "Wallet / Other" },
      ],
      getEditValue: (r) => r.type || "cash",
      exportValue: (r) => accountTypeLabel(r.type),
      render: (r) => (
        <span
          className={`px-2 py-0.5 rounded-md text-[11px] font-black ${
            r.type === "cash"
              ? "bg-emerald-50 text-emerald-700"
              : r.type === "bank"
                ? "bg-indigo-50 text-indigo-700"
                : "bg-amber-50 text-amber-700"
          }`}
        >
          {accountTypeLabel(r.type)}
        </span>
      ),
    },
    {
      id: "initialBalance",
      headerAr: "الرصيد الافتتاحي",
      headerEn: "Opening Balance",
      align: "center",
      exportValue: (r) => Number(r.initialBalance || 0),
      sortValue: (r) => Number(r.initialBalance || 0),
      render: (r) => (
        <span className="font-mono font-bold text-slate-600">
          {Number(r.initialBalance || 0).toLocaleString()} {r.currency || curr}
        </span>
      ),
      footerSummary: (list) => (
        <span className="font-mono">
          {list.reduce((s, r) => s + Number(r.initialBalance || 0), 0).toLocaleString()} {curr}
        </span>
      ),
    },
    {
      id: "balance",
      headerAr: "الرصيد الحالي",
      headerEn: "Current Balance",
      align: "center",
      editable: true,
      editType: "number",
      getEditValue: (r) => Number(r.balance || 0),
      exportValue: (r) => Number(r.balance || 0),
      sortValue: (r) => Number(r.balance || 0),
      render: (r) => (
        <span
          className={`font-mono font-black text-sm ${
            Number(r.balance || 0) < 0 ? "text-rose-600" : "text-emerald-700"
          }`}
        >
          {Number(r.balance || 0).toLocaleString()} {r.currency || curr}
        </span>
      ),
      footerSummary: (list) => (
        <span className="font-mono text-[#107c41]">
          {list.reduce((s, r) => s + Number(r.balance || 0), 0).toLocaleString()} {curr}
        </span>
      ),
    },
    {
      id: "currency",
      headerAr: "العملة",
      headerEn: "Currency",
      align: "center",
      width: "min-w-[85px]",
      exportValue: (r) => r.currency || curr,
      render: (r) => <span className="font-mono font-bold text-slate-500">{r.currency || curr}</span>,
    },
  ];

  const accountSheets: ExcelSheetTab<FinAccount>[] = [
    { id: "all", labelAr: "جميع الحسابات", labelEn: "All Accounts", filter: () => true },
    { id: "cash", labelAr: "خزائن ونقدية", labelEn: "Cash", filter: (a) => a.type === "cash" },
    { id: "bank", labelAr: "بنوك", labelEn: "Banks", filter: (a) => a.type === "bank" },
    { id: "other", labelAr: "محافظ وأخرى", labelEn: "Wallets", filter: (a) => a.type === "other" },
  ];

  const handleAccountCellSave = async (row: FinAccount, colId: string, val: string) => {
    const update: Record<string, any> = { updatedAt: serverTimestamp() };
    if (colId === "name") {
      if (!val.trim()) throw new Error(isAr ? "اسم الحساب مطلوب" : "Account name required");
      update.name = val.trim();
    } else if (colId === "type") {
      update.type = val as "cash" | "bank" | "other";
    } else if (colId === "balance") {
      update.balance = parseFloat(val) || 0;
    }
    await updateDoc(doc(db, "fin_accounts", row.id), update);
  };

  // Excel Columns: Vouchers
  const txTypeLabel = (t: string) =>
    t === "receipt"
      ? isAr
        ? "سند قبض"
        : "Receipt"
      : t === "payment"
        ? isAr
          ? "سند صرف"
          : "Payment"
        : isAr
          ? "تحويل داخلي"
          : "Transfer";

  const voucherColumns: ExcelColumn<FinTransaction>[] = [
    {
      id: "date",
      headerAr: "التاريخ",
      headerEn: "Date",
      width: "min-w-[110px]",
      exportValue: (r) => toDateString(r.date || r.createdAt),
      render: (r) => <span className="font-mono font-bold text-slate-600">{toDateString(r.date || r.createdAt)}</span>,
    },
    {
      id: "type",
      headerAr: "نوع السند",
      headerEn: "Type",
      align: "center",
      width: "min-w-[115px]",
      exportValue: (r) => txTypeLabel(r.type),
      render: (r) => (
        <span
          className={`px-2 py-0.5 rounded-md text-[11px] font-black ${
            r.type === "receipt"
              ? "bg-emerald-50 text-emerald-700"
              : r.type === "payment"
                ? "bg-rose-50 text-rose-700"
                : "bg-indigo-50 text-indigo-700"
          }`}
        >
          {txTypeLabel(r.type)}
        </span>
      ),
    },
    {
      id: "account",
      headerAr: "الحساب",
      headerEn: "Account",
      width: "min-w-[160px]",
      exportValue: (r) => {
        const from = accountMap.get(r.accountId)?.name || "---";
        if (r.type === "transfer" && r.toAccountId) {
          const to = accountMap.get(r.toAccountId)?.name || "---";
          return `${from} -> ${to}`;
        }
        return from;
      },
      render: (r) => {
        const from = accountMap.get(r.accountId)?.name || "---";
        if (r.type === "transfer" && r.toAccountId) {
          const to = accountMap.get(r.toAccountId)?.name || "---";
          return (
            <span className="font-bold text-slate-800">
              {from} <span className="text-indigo-500">←</span> {to}
            </span>
          );
        }
        return <span className="font-bold text-slate-800">{from}</span>;
      },
    },
    {
      id: "description",
      headerAr: "البيان / الوصف",
      headerEn: "Description",
      width: "min-w-[200px]",
      exportValue: (r) => r.description || "",
      render: (r) => <span className="text-slate-700 font-medium">{r.description || "---"}</span>,
    },
    {
      id: "amount",
      headerAr: "المبلغ",
      headerEn: "Amount",
      align: "center",
      exportValue: (r) => Number(r.amount || 0),
      sortValue: (r) => Number(r.amount || 0),
      render: (r) => (
        <span
          className={`font-mono font-black ${
            r.type === "receipt"
              ? "text-emerald-700"
              : r.type === "payment"
                ? "text-rose-600"
                : "text-indigo-700"
          }`}
        >
          {r.type === "receipt" ? "+" : r.type === "payment" ? "-" : "⇄"}{" "}
          {Number(r.amount || 0).toLocaleString()} {curr}
        </span>
      ),
      footerSummary: (list) => (
        <span className="font-mono text-[#107c41]">
          {list.reduce((s, r) => s + Number(r.amount || 0), 0).toLocaleString()} {curr}
        </span>
      ),
    },
  ];

  const voucherSheets: ExcelSheetTab<FinTransaction>[] = [
    { id: "all", labelAr: "جميع السندات", labelEn: "All Vouchers", filter: () => true },
    { id: "receipt", labelAr: "سندات قبض", labelEn: "Receipts", filter: (t) => t.type === "receipt" },
    { id: "payment", labelAr: "سندات صرف", labelEn: "Payments", filter: (t) => t.type === "payment" },
    { id: "transfer", labelAr: "تحويلات داخلية", labelEn: "Transfers", filter: (t) => t.type === "transfer" },
  ];

  // Excel Columns: Unified Cash Flow
  const cashflowColumns: ExcelColumn<UnifiedCashflowRow>[] = [
    {
      id: "date",
      headerAr: "التاريخ",
      headerEn: "Date",
      width: "min-w-[105px]",
      exportValue: (r) => r.date,
      render: (r) => <span className="font-mono font-bold text-slate-600">{r.date}</span>,
    },
    {
      id: "reference",
      headerAr: "المرجع / النوع",
      headerEn: "Reference",
      width: "min-w-[130px]",
      exportValue: (r) => r.reference,
      render: (r) => (
        <span className="font-mono text-[11px] font-black px-2 py-0.5 rounded bg-slate-100 text-slate-700">
          {r.reference}
        </span>
      ),
    },
    {
      id: "party",
      headerAr: "الجهة / العميل / المورد",
      headerEn: "Party",
      width: "min-w-[150px]",
      exportValue: (r) => r.party,
      render: (r) => <span className="font-bold text-slate-800">{r.party}</span>,
    },
    {
      id: "account",
      headerAr: "الحساب / الطريقة",
      headerEn: "Account / Method",
      width: "min-w-[130px]",
      exportValue: (r) => r.accountLabel,
      render: (r) => <span className="text-slate-600 font-semibold">{r.accountLabel}</span>,
    },
    {
      id: "description",
      headerAr: "البيان",
      headerEn: "Description",
      width: "min-w-[180px]",
      exportValue: (r) => r.description,
      render: (r) => <span className="text-slate-600">{r.description}</span>,
    },
    {
      id: "inAmount",
      headerAr: "الوارد (+)",
      headerEn: "Inflow (+)",
      align: "center",
      exportValue: (r) => r.inAmount,
      sortValue: (r) => r.inAmount,
      render: (r) =>
        r.inAmount > 0 ? (
          <span className="font-mono font-black text-emerald-700">
            +{r.inAmount.toLocaleString()}
          </span>
        ) : (
          <span className="text-slate-300">-</span>
        ),
      footerSummary: (list) => (
        <span className="font-mono text-emerald-700">
          +{list.reduce((s, r) => s + r.inAmount, 0).toLocaleString()} {curr}
        </span>
      ),
    },
    {
      id: "outAmount",
      headerAr: "المنصرف (-)",
      headerEn: "Outflow (-)",
      align: "center",
      exportValue: (r) => r.outAmount,
      sortValue: (r) => r.outAmount,
      render: (r) =>
        r.outAmount > 0 ? (
          <span className="font-mono font-black text-rose-600">
            -{r.outAmount.toLocaleString()}
          </span>
        ) : (
          <span className="text-slate-300">-</span>
        ),
      footerSummary: (list) => (
        <span className="font-mono text-rose-600">
          -{list.reduce((s, r) => s + r.outAmount, 0).toLocaleString()} {curr}
        </span>
      ),
    },
  ];

  const cashflowSheets: ExcelSheetTab<UnifiedCashflowRow>[] = [
    { id: "all", labelAr: "جميع التدفقات", labelEn: "All Cash Flow", filter: () => true },
    { id: "in", labelAr: "المقبوضات (الوارد)", labelEn: "Inflows", filter: (r) => r.inAmount > 0 },
    { id: "out", labelAr: "المدفوعات (المنصرف)", labelEn: "Outflows", filter: (r) => r.outAmount > 0 },
    { id: "vouchers", labelAr: "السندات المباشرة", labelEn: "Vouchers", filter: (r) => r.source === "voucher" },
  ];

  return (
    <div className="space-y-5" dir={isAr ? "rtl" : "ltr"}>
      <iframe ref={printFrameRef} title="voucher-print-frame" className="hidden" aria-hidden="true" />

      {/* Top Header & Quick Actions */}
      <Card className="p-4 sm:p-6 rounded-3xl border border-slate-200 bg-white shadow-sm">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4">
          <div className="flex items-center gap-3.5">
            <div className="w-12 h-12 rounded-2xl bg-[#107c41] text-white flex items-center justify-center shadow-md shrink-0">
              <BookOpen size={24} />
            </div>
            <div>
              <h2 className="text-xl sm:text-2xl font-black text-slate-900">
                {isAr ? "الإدارة المالية والحسابات" : "Financial Accounts & Treasury"}
              </h2>
              <p className="text-xs sm:text-sm text-slate-500 font-medium">
                {isAr
                  ? "متابعة الخزائن والبنوك، إصدار سندات القبض والصرف والتحويلات، وتقارير التدفقات النقدية بنظام إكسل"
                  : "Manage safes & banks, issue receipts, payments & transfers, and track cash flows in Excel"}
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={openCreateAccount}
              className="min-h-[40px] px-3.5 py-2 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-black flex items-center gap-1.5 shadow-sm transition-colors"
            >
              <Plus size={15} />
              {isAr ? "حساب جديد" : "New Account"}
            </button>
            <button
              type="button"
              disabled={accounts.length === 0}
              onClick={() => openVoucher("receipt")}
              className="min-h-[40px] px-3.5 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-black flex items-center gap-1.5 shadow-sm transition-colors disabled:opacity-40"
            >
              <ArrowDown size={15} />
              {isAr ? "سند قبض" : "Receipt"}
            </button>
            <button
              type="button"
              disabled={accounts.length === 0}
              onClick={() => openVoucher("payment")}
              className="min-h-[40px] px-3.5 py-2 rounded-xl bg-rose-600 hover:bg-rose-700 text-white text-xs font-black flex items-center gap-1.5 shadow-sm transition-colors disabled:opacity-40"
            >
              <ArrowUp size={15} />
              {isAr ? "سند صرف" : "Payment"}
            </button>
            <button
              type="button"
              disabled={accounts.length < 2}
              onClick={() => openVoucher("transfer")}
              className="min-h-[40px] px-3.5 py-2 rounded-xl bg-slate-800 hover:bg-slate-900 text-white text-xs font-black flex items-center gap-1.5 shadow-sm transition-colors disabled:opacity-40"
            >
              <ArrowLeftRight size={15} />
              {isAr ? "تحويل داخلي" : "Transfer"}
            </button>
          </div>
        </div>

        {/* KPI Cards */}
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3 mt-5">
          <div className="p-4 rounded-2xl bg-gradient-to-br from-[#107c41] to-emerald-800 text-white shadow-sm">
            <p className="text-[11px] font-bold text-emerald-100">
              {isAr ? "إجمالي السيولة بالحسابات" : "Total Accounts Liquidity"}
            </p>
            <p className="text-2xl font-black font-mono mt-1">
              {totalLiquidity.toLocaleString()} <span className="text-xs font-bold">{curr}</span>
            </p>
            <p className="text-[10px] text-emerald-100/80 mt-1">
              {accounts.length} {isAr ? "حساب مالي نشط" : "active accounts"}
            </p>
          </div>

          <div className="p-4 rounded-2xl bg-emerald-50/70 border border-emerald-200">
            <div className="flex items-center justify-between text-emerald-700">
              <span className="text-[11px] font-black">{isAr ? "النقدية بالخزائن" : "Cash Safes"}</span>
              <Wallet size={16} />
            </div>
            <p className="text-xl font-black font-mono text-slate-900 mt-1">
              {cashLiquidity.toLocaleString()} <span className="text-xs">{curr}</span>
            </p>
            <p className="text-[10px] text-slate-500 mt-1">
              {accounts.filter((a) => a.type === "cash").length} {isAr ? "خزينة نقدية" : "cash accounts"}
            </p>
          </div>

          <div className="p-4 rounded-2xl bg-indigo-50/70 border border-indigo-200">
            <div className="flex items-center justify-between text-indigo-700">
              <span className="text-[11px] font-black">{isAr ? "البنوك والمحافظ" : "Banks & Wallets"}</span>
              <Building2 size={16} />
            </div>
            <p className="text-xl font-black font-mono text-slate-900 mt-1">
              {bankLiquidity.toLocaleString()} <span className="text-xs">{curr}</span>
            </p>
            <p className="text-[10px] text-slate-500 mt-1">
              {accounts.filter((a) => a.type !== "cash").length} {isAr ? "حساب بنكي / محفظة" : "bank/wallet"}
            </p>
          </div>

          <div className="p-4 rounded-2xl bg-slate-50 border border-slate-200">
            <div className="flex items-center justify-between text-slate-700">
              <span className="text-[11px] font-black">
                {isAr ? "صافي التدفق التشغيلي" : "Net Operational Flow"}
              </span>
              {operationalSummary.netFlow >= 0 ? (
                <TrendingUp size={16} className="text-emerald-600" />
              ) : (
                <TrendingDown size={16} className="text-rose-600" />
              )}
            </div>
            <p
              className={`text-xl font-black font-mono mt-1 ${
                operationalSummary.netFlow >= 0 ? "text-emerald-700" : "text-rose-600"
              }`}
            >
              {operationalSummary.netFlow >= 0 ? "+" : ""}
              {operationalSummary.netFlow.toLocaleString()} <span className="text-xs">{curr}</span>
            </p>
            <p className="text-[10px] text-slate-500 mt-1">
              {isAr ? "مبيعات وتحصيلات - مشتريات ومصروفات" : "Inflows minus outflows"}
            </p>
          </div>
        </div>

        {/* Empty Accounts Quick Activation Banner */}
        {accounts.length === 0 && (
          <div className="mt-4 p-4 rounded-2xl bg-amber-50 border border-amber-200 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
            <div className="flex items-center gap-3">
              <Sparkles className="text-amber-600 shrink-0" size={22} />
              <div>
                <p className="font-black text-sm text-amber-950">
                  {isAr
                    ? "لم يتم إعداد الحسابات المالية بعد — فعّلها بضغطة واحدة!"
                    : "Financial accounts are not initialized yet — activate in one click!"}
                </p>
                <p className="text-xs text-amber-800">
                  {isAr
                    ? "سيتم إنشاء (الخزينة الرئيسية، الحساب البنكي الرئيسي، فودافون كاش / انستا باي) تلقائياً وربط الخزائن الموجودة."
                    : "Creates Main Cash Register, Main Bank Account, and Mobile Wallet automatically."}
                </p>
              </div>
            </div>
            <button
              type="button"
              disabled={initializing}
              onClick={handleActivateDefaultAccounts}
              className="min-h-[42px] px-4 py-2 rounded-xl bg-amber-600 hover:bg-amber-700 text-white text-xs font-black flex items-center justify-center gap-2 shrink-0 shadow-sm disabled:opacity-60"
            >
              {initializing ? <RefreshCw size={14} className="animate-spin" /> : <Sparkles size={14} />}
              {isAr ? "تفعيل الحسابات الافتراضية الآن" : "Activate Default Accounts"}
            </button>
          </div>
        )}

        {/* Sub-Tabs */}
        <div className="flex items-center gap-2 mt-5 overflow-x-auto scrollbar-hide pb-1">
          {[
            { id: "overview", ar: "نظرة عامة والحسابات", en: "Overview & Cards" },
            { id: "accounts_excel", ar: `الحسابات والبنوك (إكسل · ${accounts.length})`, en: `Accounts Excel (${accounts.length})` },
            { id: "vouchers_excel", ar: `سجل السندات (إكسل · ${transactions.length})`, en: `Vouchers Excel (${transactions.length})` },
            { id: "cashflow_excel", ar: `التدفقات النقدية الشاملة (إكسل · ${unifiedCashflow.length})`, en: `Full Cashflow (${unifiedCashflow.length})` },
          ].map((tab) => (
            <button
              key={tab.id}
              type="button"
              onClick={() => setActiveTab(tab.id as any)}
              className={`min-h-[38px] px-4 py-2 rounded-xl text-xs font-black whitespace-nowrap transition-colors ${
                activeTab === tab.id
                  ? "bg-[#107c41] text-white shadow-sm"
                  : "bg-slate-100 text-slate-600 hover:bg-slate-200"
              }`}
            >
              {isAr ? tab.ar : tab.en}
            </button>
          ))}
        </div>
      </Card>

      {/* Feedback Banner */}
      {feedback && (
        <div
          className={`p-3.5 rounded-2xl text-xs font-bold flex items-center justify-between gap-2 border ${
            feedback.type === "success"
              ? "bg-emerald-50 text-emerald-800 border-emerald-200"
              : "bg-rose-50 text-rose-700 border-rose-200"
          }`}
        >
          <span className="flex items-center gap-2">
            {feedback.type === "success" ? <CheckCircle2 size={16} /> : <AlertTriangle size={16} />}
            {feedback.text}
          </span>
          <button type="button" onClick={() => setFeedback(null)} className="p-1">
            <X size={14} />
          </button>
        </div>
      )}

      {/* TAB 1: Overview & Cards */}
      {activeTab === "overview" && (
        <div className="space-y-5">
          {/* Accounts Cards Grid */}
          <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-4">
            {accounts.map((acc) => (
              <Card
                key={acc.id}
                className="p-5 rounded-3xl border border-slate-200 bg-white hover:border-[#107c41]/50 hover:shadow-md transition-all flex flex-col justify-between gap-4"
              >
                <div className="flex items-start justify-between gap-2">
                  <div className="flex items-center gap-3">
                    <div
                      className={`w-11 h-11 rounded-2xl flex items-center justify-center shrink-0 ${
                        acc.type === "cash"
                          ? "bg-emerald-100 text-emerald-700"
                          : acc.type === "bank"
                            ? "bg-indigo-100 text-indigo-700"
                            : "bg-amber-100 text-amber-700"
                      }`}
                    >
                      {acc.type === "cash" ? (
                        <Wallet size={20} />
                      ) : acc.type === "bank" ? (
                        <Building2 size={20} />
                      ) : (
                        <CreditCard size={20} />
                      )}
                    </div>
                    <div>
                      <h4 className="font-black text-slate-900 text-base leading-tight">
                        {acc.name}
                      </h4>
                      <span className="text-[11px] font-bold text-slate-400">
                        {accountTypeLabel(acc.type)}
                      </span>
                    </div>
                  </div>
                  <div className="flex items-center gap-1">
                    <button
                      type="button"
                      onClick={() => openEditAccount(acc)}
                      className="p-2 rounded-lg text-slate-400 hover:text-indigo-600 hover:bg-indigo-50"
                      title={isAr ? "تعديل الحساب" : "Edit Account"}
                    >
                      <Edit2 size={15} />
                    </button>
                    <button
                      type="button"
                      onClick={() => setConfirmDeleteAcc(acc)}
                      className="p-2 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50"
                      title={isAr ? "حذف الحساب" : "Delete Account"}
                    >
                      <Trash2 size={15} />
                    </button>
                  </div>
                </div>

                <div>
                  <p className="text-[11px] font-bold text-slate-400">
                    {isAr ? "الرصيد المتاح" : "Available Balance"}
                  </p>
                  <p
                    className={`text-2xl font-black font-mono mt-0.5 ${
                      Number(acc.balance || 0) < 0 ? "text-rose-600" : "text-slate-900"
                    }`}
                  >
                    {Number(acc.balance || 0).toLocaleString()}{" "}
                    <span className="text-xs font-bold text-slate-400">{acc.currency || curr}</span>
                  </p>
                </div>

                <div className="grid grid-cols-2 gap-2 pt-2 border-t border-slate-100">
                  <button
                    type="button"
                    onClick={() => openVoucher("receipt", acc.id)}
                    className="min-h-[38px] py-1.5 rounded-xl bg-emerald-50 hover:bg-emerald-100 text-emerald-700 text-xs font-black flex items-center justify-center gap-1.5 transition-colors"
                  >
                    <ArrowDown size={14} />
                    {isAr ? "إيداع / قبض" : "Deposit"}
                  </button>
                  <button
                    type="button"
                    onClick={() => openVoucher("payment", acc.id)}
                    className="min-h-[38px] py-1.5 rounded-xl bg-rose-50 hover:bg-rose-100 text-rose-700 text-xs font-black flex items-center justify-center gap-1.5 transition-colors"
                  >
                    <ArrowUp size={14} />
                    {isAr ? "سحب / صرف" : "Withdraw"}
                  </button>
                </div>
              </Card>
            ))}
          </div>

          {/* Operational Breakdown */}
          <Card className="p-5 rounded-3xl border border-slate-200 bg-white">
            <h3 className="font-black text-base text-slate-900 mb-4">
              {isAr ? "ملخص الحركة المالية الشاملة للنظام" : "System-Wide Financial Flow Breakdown"}
            </h3>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
              <div className="p-4 rounded-2xl bg-emerald-50/60 border border-emerald-200 space-y-2">
                <p className="text-xs font-black text-emerald-800">
                  {isAr ? "إجمالي المقبوضات والوارد (+)" : "Total Cash Inflows (+)"}
                </p>
                <div className="flex justify-between text-xs font-bold text-slate-700">
                  <span>{isAr ? "تحصيلات فواتير المبيعات:" : "Sales Paid:"}</span>
                  <span className="font-mono">{operationalSummary.salesIn.toLocaleString()} {curr}</span>
                </div>
                <div className="flex justify-between text-xs font-bold text-slate-700">
                  <span>{isAr ? "دفعات وسدادات العملاء:" : "Customer Payments:"}</span>
                  <span className="font-mono">{operationalSummary.custIn.toLocaleString()} {curr}</span>
                </div>
                <div className="flex justify-between text-xs font-bold text-slate-700">
                  <span>{isAr ? "سندات القبض المباشرة:" : "Direct Receipts:"}</span>
                  <span className="font-mono">{operationalSummary.voucherIn.toLocaleString()} {curr}</span>
                </div>
                <div className="flex justify-between text-sm font-black text-emerald-800 pt-2 border-t border-emerald-200">
                  <span>{isAr ? "الإجمالي الوارد:" : "Total Inflow:"}</span>
                  <span className="font-mono">+{operationalSummary.totalIn.toLocaleString()} {curr}</span>
                </div>
              </div>

              <div className="p-4 rounded-2xl bg-rose-50/60 border border-rose-200 space-y-2">
                <p className="text-xs font-black text-rose-800">
                  {isAr ? "إجمالي المدفوعات والمنصرف (-)" : "Total Cash Outflows (-)"}
                </p>
                <div className="flex justify-between text-xs font-bold text-slate-700">
                  <span>{isAr ? "مدفوعات فواتير المشتريات:" : "Purchases Paid:"}</span>
                  <span className="font-mono">{operationalSummary.purchasesOut.toLocaleString()} {curr}</span>
                </div>
                <div className="flex justify-between text-xs font-bold text-slate-700">
                  <span>{isAr ? "سدادات الموردين:" : "Supplier Payments:"}</span>
                  <span className="font-mono">{operationalSummary.suppOut.toLocaleString()} {curr}</span>
                </div>
                <div className="flex justify-between text-xs font-bold text-slate-700">
                  <span>{isAr ? "المصروفات اليومية:" : "Operating Expenses:"}</span>
                  <span className="font-mono">{operationalSummary.expensesOut.toLocaleString()} {curr}</span>
                </div>
                <div className="flex justify-between text-xs font-bold text-slate-700">
                  <span>{isAr ? "سندات الصرف المباشرة:" : "Direct Payments:"}</span>
                  <span className="font-mono">{operationalSummary.voucherOut.toLocaleString()} {curr}</span>
                </div>
                <div className="flex justify-between text-sm font-black text-rose-800 pt-2 border-t border-rose-200">
                  <span>{isAr ? "الإجمالي المنصرف:" : "Total Outflow:"}</span>
                  <span className="font-mono">-{operationalSummary.totalOut.toLocaleString()} {curr}</span>
                </div>
              </div>
            </div>
          </Card>
        </div>
      )}

      {/* TAB 2: Accounts Excel Sheet */}
      {activeTab === "accounts_excel" && (
        <ErpExcelSheet
          lang={lang}
          titleAr="دفتر الحسابات المالية والبنوك (إكسل)"
          titleEn="Financial Accounts & Banks Workbook"
          subtitleAr="اضغط مرتين على الاسم أو النوع أو الرصيد للتعديل المباشر، وصدّر التقرير إلى إكسل"
          subtitleEn="Double-click name, type, or balance for inline editing"
          fileNamePrefix="financial_accounts"
          rows={accounts}
          columns={accountColumns}
          sheets={accountSheets}
          onCellSave={handleAccountCellSave}
          toolbarExtra={
            <button
              type="button"
              onClick={openCreateAccount}
              className="min-h-[36px] px-3 py-1.5 rounded-lg bg-white/15 hover:bg-white/25 border border-white/25 text-white text-xs font-black flex items-center gap-1.5"
            >
              <Plus size={14} />
              {isAr ? "إضافة حساب" : "Add Account"}
            </button>
          }
          renderActions={(acc) => (
            <div className="flex items-center justify-center gap-1">
              <button
                type="button"
                onClick={() => openVoucher("receipt", acc.id)}
                className="px-2 py-1 rounded-md bg-emerald-50 hover:bg-emerald-100 text-emerald-700 text-[11px] font-black"
              >
                {isAr ? "قبض" : "In"}
              </button>
              <button
                type="button"
                onClick={() => openVoucher("payment", acc.id)}
                className="px-2 py-1 rounded-md bg-rose-50 hover:bg-rose-100 text-rose-700 text-[11px] font-black"
              >
                {isAr ? "صرف" : "Out"}
              </button>
              <button
                type="button"
                onClick={() => openEditAccount(acc)}
                className="p-1.5 rounded-md bg-blue-50 hover:bg-blue-100 text-blue-700"
                title={isAr ? "تعديل" : "Edit"}
              >
                <Edit2 size={13} />
              </button>
              <button
                type="button"
                onClick={() => setConfirmDeleteAcc(acc)}
                className="p-1.5 rounded-md bg-rose-50 hover:bg-rose-100 text-rose-600"
                title={isAr ? "حذف" : "Delete"}
              >
                <Trash2 size={13} />
              </button>
            </div>
          )}
        />
      )}

      {/* TAB 3: Vouchers Excel Sheet */}
      {activeTab === "vouchers_excel" && (
        <ErpExcelSheet
          lang={lang}
          titleAr="سجل سندات القبض والصرف والتحويلات (إكسل)"
          titleEn="Financial Vouchers Ledger (Excel)"
          subtitleAr="جميع الحركات المالية المسجلة مع إمكانية طباعة السند أو إلغائه وعكس رصيده تلقائياً"
          subtitleEn="All recorded vouchers with instant printing and atomic balance reversal"
          fileNamePrefix="financial_vouchers"
          rows={transactions}
          columns={voucherColumns}
          sheets={voucherSheets}
          renderActions={(tx) => (
            <div className="flex items-center justify-center gap-1">
              <button
                type="button"
                onClick={() => printVoucher(tx)}
                className="px-2 py-1 rounded-md bg-emerald-50 hover:bg-emerald-100 text-emerald-700 text-[11px] font-black flex items-center gap-1"
                title={isAr ? "طباعة السند" : "Print Voucher"}
              >
                <Printer size={12} />
                {isAr ? "طباعة" : "Print"}
              </button>
              <button
                type="button"
                onClick={() => setConfirmDeleteTx(tx)}
                className="p-1.5 rounded-md bg-rose-50 hover:bg-rose-100 text-rose-600"
                title={isAr ? "حذف وعكس الرصيد" : "Reverse & Delete"}
              >
                <Trash2 size={13} />
              </button>
            </div>
          )}
        />
      )}

      {/* TAB 4: Comprehensive Cashflow Excel Sheet */}
      {activeTab === "cashflow_excel" && (
        <ErpExcelSheet
          lang={lang}
          titleAr="دفتر التدفقات النقدية الشامل (إكسل)"
          titleEn="Comprehensive Cash Flow Ledger (Excel)"
          subtitleAr="يدمج تلقائياً المبيعات، المشتريات، المصروفات، تحصيلات العملاء، سدادات الموردين، والسندات المالية"
          subtitleEn="Combines sales, purchases, expenses, payments, and financial vouchers live"
          fileNamePrefix="cashflow_ledger"
          rows={unifiedCashflow}
          columns={cashflowColumns}
          sheets={cashflowSheets}
          statusSummaryText={(list) => {
            const totalIn = list.reduce((s, r) => s + r.inAmount, 0);
            const totalOut = list.reduce((s, r) => s + r.outAmount, 0);
            const net = totalIn - totalOut;
            return isAr
              ? `الصافي: ${net >= 0 ? "+" : ""}${net.toLocaleString()} ${curr}`
              : `Net: ${net >= 0 ? "+" : ""}${net.toLocaleString()} ${curr}`;
          }}
        />
      )}

      {/* Modal: Create / Edit Financial Account */}
      {showAccModal && (
        <div className="fixed inset-0 z-[130] bg-slate-950/60 backdrop-blur-xs flex items-center justify-center p-3 sm:p-4">
          <div className="bg-white rounded-3xl shadow-2xl border border-slate-200 w-full max-w-md max-h-[92dvh] overflow-y-auto">
            <div className="bg-[#107c41] text-white px-5 py-4 flex items-center justify-between">
              <h3 className="font-black text-base">
                {editingAccId
                  ? isAr
                    ? "تعديل الحساب المالي"
                    : "Edit Financial Account"
                  : isAr
                    ? "إضافة حساب مالي / خزينة جديدة"
                    : "Add Financial Account"}
              </h3>
              <button type="button" onClick={() => setShowAccModal(false)} className="p-1 rounded-lg hover:bg-white/15">
                <X size={18} />
              </button>
            </div>
            <form onSubmit={handleSaveAccount} className="p-5 space-y-4">
              <div className="space-y-1">
                <label className="text-xs font-black text-slate-600">
                  {isAr ? "اسم الحساب / الخزينة / البنك" : "Account Name"}
                </label>
                <input
                  required
                  value={accName}
                  onChange={(e) => setAccName(e.target.value)}
                  placeholder={isAr ? "مثال: الخزينة الرئيسية، البنك الأهلي، انستا باي" : "e.g. Main Safe, Bank"}
                  className="w-full p-3 rounded-xl border border-slate-300 focus:border-[#107c41] outline-none text-sm font-bold"
                />
              </div>

              <div className="space-y-1">
                <label className="text-xs font-black text-slate-600">
                  {isAr ? "نوع الحساب" : "Account Type"}
                </label>
                <select
                  value={accType}
                  onChange={(e) => setAccType(e.target.value as any)}
                  className="w-full p-3 rounded-xl border border-slate-300 focus:border-[#107c41] outline-none text-sm font-bold bg-white"
                >
                  <option value="cash">{isAr ? "خزينة / نقدية (كاش)" : "Cash Register / Safe"}</option>
                  <option value="bank">{isAr ? "حساب بنكي" : "Bank Account"}</option>
                  <option value="other">{isAr ? "محفظة إلكترونية / أخرى" : "E-Wallet / Other"}</option>
                </select>
              </div>

              <div className="space-y-1">
                <label className="text-xs font-black text-slate-600">
                  {editingAccId
                    ? isAr
                      ? `الرصيد الحالي (${curr})`
                      : `Current Balance (${curr})`
                    : isAr
                      ? `الرصيد الافتتاحي (${curr})`
                      : `Opening Balance (${curr})`}
                </label>
                <input
                  type="number"
                  step="any"
                  value={accBalance}
                  onChange={(e) => setAccBalance(e.target.value)}
                  className="w-full p-3 rounded-xl border border-slate-300 focus:border-[#107c41] outline-none text-base font-black font-mono"
                />
              </div>

              <div className="flex gap-2 pt-2">
                <button
                  type="button"
                  onClick={() => setShowAccModal(false)}
                  className="flex-1 py-3 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 font-black text-xs"
                >
                  {isAr ? "إلغاء" : "Cancel"}
                </button>
                <button
                  type="submit"
                  disabled={savingAcc}
                  className="flex-[2] py-3 rounded-xl bg-[#107c41] hover:bg-emerald-800 text-white font-black text-xs shadow-md disabled:opacity-60"
                >
                  {savingAcc
                    ? isAr
                      ? "جاري الحفظ..."
                      : "Saving..."
                    : editingAccId
                      ? isAr
                        ? "حفظ التعديلات"
                        : "Save Changes"
                      : isAr
                        ? "إنشاء الحساب"
                        : "Create Account"}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Modal: Record Financial Voucher */}
      {showVoucherModal && (
        <div className="fixed inset-0 z-[130] bg-slate-950/60 backdrop-blur-xs flex items-center justify-center p-3 sm:p-4">
          <div className="bg-white rounded-3xl shadow-2xl border border-slate-200 w-full max-w-md max-h-[92dvh] overflow-y-auto">
            <div
              className={`px-5 py-4 text-white flex items-center justify-between ${
                voucherType === "receipt"
                  ? "bg-emerald-600"
                  : voucherType === "payment"
                    ? "bg-rose-600"
                    : "bg-indigo-600"
              }`}
            >
              <h3 className="font-black text-base">
                {voucherType === "receipt"
                  ? isAr
                    ? "إصدار سند قبض (إيداع)"
                    : "New Receipt Voucher"
                  : voucherType === "payment"
                    ? isAr
                      ? "إصدار سند صرف (سحب)"
                      : "New Payment Voucher"
                    : isAr
                      ? "تحويل مالي بين الحسابات"
                      : "Internal Account Transfer"}
              </h3>
              <button
                type="button"
                onClick={() => setShowVoucherModal(false)}
                className="p-1 rounded-lg hover:bg-white/15"
              >
                <X size={18} />
              </button>
            </div>
            <form onSubmit={handleExecuteVoucher} className="p-5 space-y-4">
              <div className="space-y-1">
                <label className="text-xs font-black text-slate-600">
                  {voucherType === "transfer"
                    ? isAr
                      ? "من حساب (المصدر)"
                      : "From Account"
                    : isAr
                      ? "الحساب المالي"
                      : "Account"}
                </label>
                <select
                  required
                  value={voucherAccountId}
                  onChange={(e) => setVoucherAccountId(e.target.value)}
                  className="w-full p-3 rounded-xl border border-slate-300 outline-none text-sm font-bold bg-white"
                >
                  <option value="">{isAr ? "-- اختر الحساب --" : "-- Select Account --"}</option>
                  {accounts.map((a) => (
                    <option key={a.id} value={a.id}>
                      {a.name} ({Number(a.balance || 0).toLocaleString()} {curr})
                    </option>
                  ))}
                </select>
              </div>

              {voucherType === "transfer" && (
                <div className="space-y-1">
                  <label className="text-xs font-black text-slate-600">
                    {isAr ? "إلى حساب (المستلم)" : "To Account"}
                  </label>
                  <select
                    required
                    value={voucherToAccountId}
                    onChange={(e) => setVoucherToAccountId(e.target.value)}
                    className="w-full p-3 rounded-xl border border-slate-300 outline-none text-sm font-bold bg-white"
                  >
                    <option value="">{isAr ? "-- اختر الحساب المستلم --" : "-- Select Destination --"}</option>
                    {accounts
                      .filter((a) => a.id !== voucherAccountId)
                      .map((a) => (
                        <option key={a.id} value={a.id}>
                          {a.name} ({Number(a.balance || 0).toLocaleString()} {curr})
                        </option>
                      ))}
                  </select>
                </div>
              )}

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div className="space-y-1">
                  <label className="text-xs font-black text-slate-600">
                    {isAr ? `المبلغ (${curr})` : `Amount (${curr})`}
                  </label>
                  <input
                    required
                    type="number"
                    step="any"
                    min="0.01"
                    value={voucherAmount}
                    onChange={(e) => setVoucherAmount(e.target.value)}
                    placeholder="0.00"
                    className="w-full p-3 rounded-xl border border-slate-300 outline-none text-base font-black font-mono"
                  />
                </div>
                <div className="space-y-1">
                  <label className="text-xs font-black text-slate-600">
                    {isAr ? "التاريخ" : "Date"}
                  </label>
                  <input
                    required
                    type="date"
                    value={voucherDate}
                    onChange={(e) => setVoucherDate(e.target.value)}
                    className="w-full p-3 rounded-xl border border-slate-300 outline-none text-xs font-bold"
                  />
                </div>
              </div>

              <div className="space-y-1">
                <label className="text-xs font-black text-slate-600">
                  {isAr ? "البيان / سبب الحركة" : "Description / Notes"}
                </label>
                <textarea
                  rows={2}
                  value={voucherDesc}
                  onChange={(e) => setVoucherDesc(e.target.value)}
                  placeholder={isAr ? "اكتب تفاصيل السند أو الجهة..." : "Enter voucher details..."}
                  className="w-full p-3 rounded-xl border border-slate-300 outline-none text-xs font-bold"
                />
              </div>

              <div className="flex gap-2 pt-2">
                <button
                  type="button"
                  onClick={() => setShowVoucherModal(false)}
                  className="flex-1 py-3 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 font-black text-xs"
                >
                  {isAr ? "إلغاء" : "Cancel"}
                </button>
                <button
                  type="submit"
                  disabled={savingVoucher}
                  className={`flex-[2] py-3 rounded-xl text-white font-black text-xs shadow-md disabled:opacity-60 ${
                    voucherType === "receipt"
                      ? "bg-emerald-600 hover:bg-emerald-700"
                      : voucherType === "payment"
                        ? "bg-rose-600 hover:bg-rose-700"
                        : "bg-indigo-600 hover:bg-indigo-700"
                  }`}
                >
                  {savingVoucher
                    ? isAr
                      ? "جاري التنفيذ..."
                      : "Processing..."
                    : isAr
                      ? "تأكيد وحفظ السند"
                      : "Confirm Voucher"}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Confirm Delete Account Modal */}
      {confirmDeleteAcc && (
        <div className="fixed inset-0 z-[140] bg-slate-950/60 flex items-center justify-center p-3 sm:p-4">
          <div className="bg-white rounded-3xl p-5 sm:p-6 max-w-sm w-full max-h-[92dvh] overflow-y-auto shadow-2xl space-y-4">
            <div className="flex items-center gap-3 text-rose-600">
              <AlertTriangle size={24} />
              <h4 className="font-black text-base">
                {isAr ? "تأكيد حذف الحساب المالي" : "Confirm Account Deletion"}
              </h4>
            </div>
            <p className="text-xs font-bold text-slate-600">
              {isAr
                ? `هل تريد حذف الحساب "${confirmDeleteAcc.name}" نهائياً؟`
                : `Permanently delete account "${confirmDeleteAcc.name}"?`}
            </p>
            <div className="flex gap-2">
              <button
                type="button"
                onClick={() => setConfirmDeleteAcc(null)}
                className="flex-1 py-2.5 rounded-xl bg-slate-100 text-slate-700 font-black text-xs"
              >
                {isAr ? "تراجع" : "Cancel"}
              </button>
              <button
                type="button"
                disabled={deleting}
                onClick={handleDeleteAccount}
                className="flex-1 py-2.5 rounded-xl bg-rose-600 text-white font-black text-xs disabled:opacity-50"
              >
                {deleting ? "..." : isAr ? "حذف نهائي" : "Delete"}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Confirm Delete & Reverse Voucher Modal */}
      {confirmDeleteTx && (
        <div className="fixed inset-0 z-[140] bg-slate-950/60 flex items-center justify-center p-3 sm:p-4">
          <div className="bg-white rounded-3xl p-5 sm:p-6 max-w-sm w-full max-h-[92dvh] overflow-y-auto shadow-2xl space-y-4">
            <div className="flex items-center gap-3 text-rose-600">
              <AlertTriangle size={24} />
              <h4 className="font-black text-base">
                {isAr ? "إلغاء السند وعكس الرصيد" : "Delete & Reverse Voucher"}
              </h4>
            </div>
            <p className="text-xs font-bold text-slate-600">
              {isAr
                ? `سيتم حذف السند بقيمة ${Number(confirmDeleteTx.amount || 0).toLocaleString()} ${curr} وعكس أثره المالي تلقائياً على رصيد الحساب.`
                : `This will delete the voucher (${Number(confirmDeleteTx.amount || 0).toLocaleString()} ${curr}) and reverse its balance effect.`}
            </p>
            <div className="flex gap-2">
              <button
                type="button"
                onClick={() => setConfirmDeleteTx(null)}
                className="flex-1 py-2.5 rounded-xl bg-slate-100 text-slate-700 font-black text-xs"
              >
                {isAr ? "تراجع" : "Cancel"}
              </button>
              <button
                type="button"
                disabled={deleting}
                onClick={handleReverseDeleteTx}
                className="flex-1 py-2.5 rounded-xl bg-rose-600 text-white font-black text-xs disabled:opacity-50"
              >
                {deleting ? "..." : isAr ? "تأكيد الإلغاء" : "Confirm Reverse"}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
