export interface LoadPlanSyncInput {
  factory_po_number?: string | null;
  quantity_prs?: number | null;
  invoice_number?: string | null;
}

export interface ShippingSummaryRowLike {
  factoryPoNumber?: string | null;
  factory_po_number?: string | null;
  quantityPrs?: number | null;
  quantity_prs?: number | null;
  qty?: number | null;
  invoiceNumber?: string | null;
  invoice_number?: string | null;
  invoice?: string | null;
  [key: string]: unknown;
}

export interface SyncResult<T extends ShippingSummaryRowLike> {
  updatedRows: T[];
  matchedCount: number;
  updatedInvoicesCount: number;
  unmatchedCount: number;
}

export const LOAD_PLAN_STORAGE_KEY = 'wsv_load_plan_state_v1';
export const SHIPPING_SUMMARY_SYNC_MAP_KEY = 'wsv_shipping_summary_invoice_map_v1';

export function makeCompositeKey(factoryPo: unknown, qty: unknown): string {
  const po = String(factoryPo ?? '').trim().toUpperCase();
  const n = Number(String(qty ?? '').replace(/,/g, '').trim());
  const qtyKey = Number.isFinite(n) ? String(Math.round(n)) : '';
  return `${po}__${qtyKey}`;
}

export function buildInvoiceLookupMap(loadPlanRows: LoadPlanSyncInput[]): Record<string, string> {
  const map: Record<string, string> = {};
  for (const r of loadPlanRows) {
    const inv = String(r.invoice_number ?? '').trim();
    const key = makeCompositeKey(r.factory_po_number, r.quantity_prs);
    if (inv && !key.startsWith('__') && !key.endsWith('__')) {
      map[key] = inv;
    }
  }
  return map;
}

export function syncInvoicesToShippingSummary<T extends ShippingSummaryRowLike>(
  loadPlanRows: LoadPlanSyncInput[],
  summaryRows: T[]
): SyncResult<T> {
  const invoiceMap = buildInvoiceLookupMap(loadPlanRows);

  if (typeof window !== 'undefined') {
    try {
      window.localStorage.setItem(SHIPPING_SUMMARY_SYNC_MAP_KEY, JSON.stringify(invoiceMap));
    } catch {
      // ignore storage quota errors
    }
  }

  let matchedCount = 0;
  let updatedInvoicesCount = 0;
  let unmatchedCount = 0;

  const updatedRows = summaryRows.map((row) => {
    const po = row.factory_po_number ?? row.factoryPoNumber ?? row['Factory PO Number'];
    const qty = row.quantity_prs ?? row.quantityPrs ?? row.qty ?? row['Quantity (prs)'];
    const key = makeCompositeKey(po, qty);
    const matchedInv = invoiceMap[key];

    if (matchedInv) {
      matchedCount += 1;
      const oldInv = String(row.invoice_number ?? row.invoiceNumber ?? row.invoice ?? '').trim();
      if (oldInv !== matchedInv) updatedInvoicesCount += 1;
      return {
        ...row,
        invoice_number: matchedInv,
        invoiceNumber: matchedInv,
      };
    }

    unmatchedCount += 1;
    return row;
  });

  return { updatedRows, matchedCount, updatedInvoicesCount, unmatchedCount };
}

/**
 * Dùng cho nút "Load Invoice" trên trang Shipping Summary (src/app/page.tsx).
 * Tự đọc dữ liệu từ localStorage của Load Plan và trả về bảng đã gắn số Invoice.
 */
export function loadInvoicesFromLoadPlanStorage<T extends ShippingSummaryRowLike>(
  summaryRows: T[]
): SyncResult<T> {
  let loadPlanRows: LoadPlanSyncInput[] = [];
  if (typeof window !== 'undefined') {
    try {
      const raw = window.localStorage.getItem(LOAD_PLAN_STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (Array.isArray(parsed?.rows)) {
          loadPlanRows = parsed.rows;
        }
      }
    } catch {
      loadPlanRows = [];
    }
  }
  return syncInvoicesToShippingSummary(loadPlanRows, summaryRows);
}