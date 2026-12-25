import {
  collection,
  doc,
  getDoc,
  increment,
  serverTimestamp,
  writeBatch,
  addDoc,
} from "firebase/firestore";
import { db, auth } from "./firebase";
import type { PreviewInvoiceData } from "../components/DocumentPreviewModal";

export interface DeleteSaleResult {
  restoredItemsCount: number;
  restoredUnitsCount: number;
  alreadyReturned: boolean;
}

/**
 * Deletes a sales invoice from Firestore and automatically restores all sold item quantities
 * back to inventory (products), records stock_movements, reverses safe cash if applicable,
 * and logs the audit event in system_logs.
 */
export async function deleteSaleAndRestoreStock(
  sale: any,
  currentUser?: { id?: string; username?: string; fullName?: string } | null
): Promise<DeleteSaleResult> {
  if (!sale?.id) {
    throw new Error("Invalid invoice reference");
  }

  const batch = writeBatch(db);
  const alreadyReturned = sale.status === "returned";
  let restoredItemsCount = 0;
  let restoredUnitsCount = 0;

  if (!alreadyReturned && Array.isArray(sale.items)) {
    for (const item of sale.items) {
      const productId = item?.productId || item?.id;
      const qty = Number(item?.quantity || 0);
      if (!productId || qty <= 0) continue;

      try {
        const prodRef = doc(db, "products", String(productId));
        const prodSnap = await getDoc(prodRef);
        if (prodSnap.exists()) {
          const prodData = prodSnap.data() || {};
          batch.update(prodRef, {
            quantity: increment(qty),
            updatedAt: serverTimestamp(),
          });
          restoredItemsCount += 1;
          restoredUnitsCount += qty;

          const moveRef = doc(collection(db, "stock_movements"));
          batch.set(moveRef, {
            productId: String(productId),
            productName: String(item.name || prodData.name || "Product").slice(0, 200),
            quantity: qty,
            type: "sale_delete_restore",
            toWarehouseId: String(prodData.warehouseId || sale.warehouseId || ""),
            toWarehouseName: String(prodData.warehouseName || ""),
            reason: `حذف فاتورة ${String(sale.invoiceNo || sale.id)} واسترجاع للمخزون`,
            createdAt: serverTimestamp(),
          });
        }
      } catch (e) {
        console.warn("Skipping stock restore for missing product:", productId, e);
      }
    }

    // Reverse paid amount from safe if safeId was recorded and still exists
    const paidToReverse = Number(sale.paidAmount ?? sale.total ?? sale.amount ?? 0);
    if (sale.safeId && paidToReverse > 0) {
      try {
        const safeRef = doc(db, "safes", sale.safeId);
        const safeSnap = await getDoc(safeRef);
        if (safeSnap.exists()) {
          batch.update(safeRef, {
            balance: increment(-paidToReverse),
          });
        }
      } catch (e) {
        console.warn("Skipping safe balance reversal:", e);
      }
    }
  }

  // Delete the sale document itself
  batch.delete(doc(db, "sales", sale.id));
  await batch.commit();

  // Audit log (non-blocking)
  try {
    await addDoc(collection(db, "system_logs"), {
      action: "SALE_DELETED_STOCK_RESTORED",
      userId: currentUser?.id || auth.currentUser?.uid || "system",
      username:
        currentUser?.fullName ||
        currentUser?.username ||
        auth.currentUser?.email ||
        "Staff",
      details: `Deleted invoice ${sale.invoiceNo || sale.id} (${sale.customerName || "Walk-in"}) — restored ${restoredItemsCount} items (${restoredUnitsCount} units) to inventory`,
      entity: "sales",
      timestamp: serverTimestamp(),
    });
  } catch {
    // non-blocking
  }

  return { restoredItemsCount, restoredUnitsCount, alreadyReturned };
}

/**
 * Converts a Firestore `sales` document into structured data for DocumentPreviewModal.
 */
export function buildPreviewInvoiceFromSale(
  sale: any,
  customers: any[],
  lang: "ar" | "en"
): PreviewInvoiceData {
  const isAr = lang === "ar";
  const matchedCustomer = customers.find(
    (c) => c.name?.toLowerCase() === String(sale.customerName || "").toLowerCase()
  );

  const items = Array.isArray(sale.items) && sale.items.length > 0
    ? sale.items.map((it: any) => ({
        name: it.name || it.productName || (isAr ? "صنف" : "Item"),
        quantity: Number(it.quantity || 1),
        price: Number(it.price || 0),
        total: Number(it.price || 0) * Number(it.quantity || 1),
      }))
    : [
        {
          name: isAr ? "أصناف الفاتورة" : "Invoice Items",
          quantity: 1,
          price: Number(sale.total || sale.amount || 0),
          total: Number(sale.total || sale.amount || 0),
        },
      ];

  const subtotal = Number(
    sale.subtotal ?? items.reduce((sum: number, it: any) => sum + it.price * it.quantity, 0)
  );
  const discount = Number(sale.discount || 0);
  const taxRate = Number(sale.taxRate || 0);
  const taxAmount = Math.max(0, ((subtotal - discount) * taxRate) / 100);
  const total = Number(sale.total ?? sale.amount ?? Math.max(0, subtotal - discount + taxAmount));
  const paidAmount = Number(sale.paidAmount ?? (sale.status === "paid" ? total : 0));
  const remainingAmount = Number(sale.remainingAmount ?? Math.max(0, total - paidAmount));

  const dateObj =
    typeof sale.createdAt?.toDate === "function"
      ? sale.createdAt.toDate()
      : typeof sale.createdAt?.seconds === "number"
        ? new Date(sale.createdAt.seconds * 1000)
        : new Date();

  return {
    invoiceNo: sale.invoiceNo || sale.id?.slice(0, 8) || "INV",
    date: dateObj.toLocaleString(isAr ? "ar-EG" : "en-US"),
    customerName: sale.customerName || (isAr ? "عميل نقدي" : "Walk-in Customer"),
    customerPhone: sale.customerPhone || matchedCustomer?.phone || "",
    customerEmail: sale.customerEmail || matchedCustomer?.email || "",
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
    note: sale.note || "",
    cashierName: sale.createdBy || "",
  };
}
